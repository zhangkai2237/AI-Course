"""只生成P01自然语音试听，不替换正式材料。依赖edge-tts与macOS afconvert。"""
import asyncio
import array
import hashlib
import html
import json
import math
import subprocess
import sys
import wave
from pathlib import Path
import edge_tts

ROOT=Path(__file__).resolve().parent
OUT=ROOT/'P01_自然对话试听.wav'
VOICES={'客服':'zh-CN-XiaoxiaoNeural','客户':'zh-CN-YunxiNeural'}
# 每轮停顿、语速略有差异。保持P01原始订单、商品、数量和业务结论。
TURNS=[
('客服','您好，简木生活客服。有什么可以帮您？','+1%',260),
('客户','喂，你好。我今天收到你们那个玻璃杯，刚拆开，杯口这儿就缺了一块。我想退了。','+4%',180),
('客服','啊，杯口有缺口，是吗？您先别用。我帮您登记一下，订单号方便看一下吗？','+0%',350),
('客户','等一下啊，我找找。嗯，是练习单一零零一。透明的那个，两只装。','-2%',210),
('客服','好的。那是两只都有问题，还是其中一只？','+2%',170),
('客户','就一只，另一只看着没事。我都还没用呢，刚打开就这样。','+5%',230),
('客服','明白了。麻烦您拍一下杯口那个缺口，再拍一下外包装，可以吗？','+1%',220),
('客户','我还没拍，纸箱倒是留着。那我把照片发了，就能直接退款吧？','+2%',370),
('客服','照片发来以后，我可以帮您提交售后申请。能不能退、具体怎么退，还得等售后核实，我这边现在不能直接确认。','-1%',240),
('客户','哦，行。不过我就是想退款，别给我换一个啊。我不想再买这个了。','+2%',180),
('客服','嗯，给您记退款，不换货。金额您现在方便看一下吗？','+2%',250),
('客户','现在看不到了，我刚退出去了。晚上拍照片的时候，我一起看吧，先别填金额。','+1%',210),
('客服','好，金额先记待确认。您晚上把破损和外包装的照片补上，我们收到以后再提交售后。','+0%',240),
('客户','那我现在就是先补照片，然后等你们核实、回复，是这个意思吧？','+0%',220),
('客服','对，目前还没有批准退款。等售后看完资料，再跟您确认退款金额和要不要寄回。','+1%',200),
('客户','行，那我知道了。我先去拍照。','+2%',180),
('客服','好的，给您添麻烦了，再见。','+0%',300),
]

def write_wav(path,data):
    with wave.open(str(path),'wb') as w:
        w.setnchannels(1);w.setsampwidth(2);w.setframerate(24000);w.writeframes(data)

def trim(data):
    samples=array.array('h',data)
    if sys.byteorder!='little':samples.byteswap()
    # 只去掉较长的片头片尾空白，保留60ms缓冲，不处理句内停顿。
    indices=[i for i in range(len(samples)) if abs(samples[i])>110]
    if not indices:raise RuntimeError('Empty speech')
    start=max(0,indices[0]-1440);end=min(len(samples),indices[-1]+1441)
    result=samples[start:end]
    if sys.byteorder!='little':result.byteswap()
    return result.tobytes()

async def main():
    segdir=ROOT/'合成片段';segdir.mkdir(parents=True,exist_ok=True)
    semaphore=asyncio.Semaphore(2)
    async def synth(i,turn):
        role,text,rate,gap=turn
        path=segdir/('%02d.mp3'%i)
        async with semaphore:
            if not path.exists() or path.stat().st_size<1000:
                for attempt in range(2):
                    try:
                        await edge_tts.Communicate(text,VOICES[role],rate=rate).save(str(path))
                        break
                    except Exception:
                        if attempt:raise
                        await asyncio.sleep(1)
            wav=path.with_suffix('.wav')
            subprocess.run(['afconvert','-f','WAVE','-d','LEI16@24000',str(path),str(wav)],check=True,capture_output=True)
            with wave.open(str(wav),'rb') as w:
                assert (w.getnchannels(),w.getsampwidth(),w.getframerate())==(1,2,24000)
                data=w.readframes(w.getnframes())
            print('完成 %02d/%02d'%(i,len(TURNS)),flush=True)
            return trim(data)
    clips=await asyncio.gather(*(synth(i,t) for i,t in enumerate(TURNS,1)))
    data=bytearray(b'\0\0'*6000);alignment=[]
    for i,(turn,clip) in enumerate(zip(TURNS,clips),1):
        role,text,rate,gap=turn;start=len(data)/48000
        data.extend(clip);end=len(data)/48000
        alignment.append(dict(turn=i,speaker=role,text=text,start=round(start,3),end=round(end,3),voice=VOICES[role]))
        data.extend(b'\0\0'*int(24000*gap/1000))
    write_wav(OUT,bytes(data))
    samples=array.array('h',data)
    if sys.byteorder!='little':samples.byteswap()
    rms=math.sqrt(sum(x*x for x in samples)/len(samples));peak=max(map(abs,samples));clip=sum(abs(x)>=32760 for x in samples)/len(samples)
    assert len(data)/48000>45 and rms>100 and clip<.001
    metadata=dict(title='P01杯体破损与退款申请｜自然对话试听',synthetic=True,engine='Microsoft Edge neural TTS via edge-tts',voices=VOICES,seconds=round(len(data)/48000,3),sample_rate=24000,channels=1,rms=round(rms,2),peak=peak,clipped_ratio=clip,sha256=hashlib.sha256(data).hexdigest(),reference_type='合成文本对应轮次时间，非独立ASR结果',segments=alignment,notes=['仅此一段试听，未替换原12段正式材料','重新口语化改写，保留P01核心业务事实','不是人工录制或真人音色克隆','音色自然度由用户试听确认；未做独立ASR验收'])
    (ROOT/'P01_样片与参考转写.json').write_text(json.dumps(metadata,ensure_ascii=False,indent=2),encoding='utf-8')
    transcript='\n'.join('%02d %s：%s'%(i,t[0],t[1]) for i,t in enumerate(TURNS,1))
    (ROOT/'P01_试听脚本.txt').write_text('P01口语化试听脚本；AI合成，非人工录制。\n\n'+transcript,encoding='utf-8')
    body='''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>P01自然对话试听</title><style>body{font:17px/1.85 -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif;color:#26394a;background:#f1f5f8}main{max-width:850px;margin:32px auto;padding:32px;background:white;border-radius:12px}audio{width:100%}.note{background:#fff4d8;padding:14px}table{width:100%;border-collapse:collapse;font-size:15px}td,th{border:1px solid #dbe4ed;padding:10px;text-align:left;vertical-align:top}</style><main><h1>P01｜杯体破损与退款申请</h1><p>自然对话试听版 · '''+str(round(metadata['seconds']))+'''秒 · 女声客服 / 男声顾客</p><audio controls preload="metadata" src="P01_自然对话试听.wav"></audio><p class="note">仍为AI合成，非人工录音。使用神经语音，重新改写口语表达和轮次停顿。本次只生成一段供试听，未替换原材料。</p><details><summary>查看本次脚本</summary><table><tr><th>角色</th><th>台词</th></tr>'''+''.join('<tr><td>'+html.escape(t[0])+'</td><td>'+html.escape(t[1])+'</td></tr>' for t in TURNS)+'''</table></details></main></html>'''
    (ROOT/'打开试听.html').write_text(body,encoding='utf-8')
    print('SAMPLE_READY '+str(OUT)+' '+str(metadata['seconds'])+'s',flush=True)

if __name__=='__main__':asyncio.run(main())
