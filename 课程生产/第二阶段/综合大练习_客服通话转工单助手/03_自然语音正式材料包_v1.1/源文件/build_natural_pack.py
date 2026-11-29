"""沿用确认样片的双角色音色、口语节奏，生成v1.1材料。"""
import argparse, asyncio, array, hashlib, importlib.util, json, math, random
import shutil, subprocess, sys, wave, zipfile
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import unquote,urlsplit
import edge_tts
from cases_natural import CASES,RULES,PRODUCTS,PROJECT,BASE

ROOT=Path(__file__).resolve().parent.parent
STUDENT=ROOT/'学员公开包'
TEACHER=ROOT/'教师专用_勿发学员'
RATE=24000
VOICES={'客服':'zh-CN-XiaoxiaoNeural','客户':'zh-CN-YunxiNeural'}
spec=importlib.util.spec_from_file_location('base_pack',BASE/'build_pack.py')
sys.path.insert(0,str(BASE))
base=importlib.util.module_from_spec(spec);spec.loader.exec_module(base)
base.ROOT=ROOT;base.STUDENT=STUDENT;base.TEACHER=TEACHER;base.RATE=RATE
base.CASES=CASES;base.RULES=RULES;base.PRODUCTS=PRODUCTS

def trim(data):
    values=array.array('h',data)
    if sys.byteorder!='little':values.byteswap()
    start=next((i for i,x in enumerate(values) if abs(x)>110),None)
    if start is None:raise RuntimeError('No speech samples')
    end=len(values)-next(i for i,x in enumerate(reversed(values)) if abs(x)>110)
    cut=values[max(0,start-1440):min(len(values),end+1440)]
    if sys.byteorder!='little':cut.byteswap()
    return cut.tobytes()

def sha(path):return hashlib.sha256(path.read_bytes()).hexdigest()

async def synth_all():
    base.material_docs()
    semaphore=asyncio.Semaphore(2)
    cache=ROOT/'源文件/音频片段缓存';cache.mkdir(parents=True,exist_ok=True)
    async def case_audio(c):
        cid=c['id'];dest=(STUDENT/'录音' if c['split']=='public' else TEACHER/'隐藏录音')/(cid+'.wav')
        alignpath=TEACHER/'参考转写'/(cid+'_alignment.json')
        if dest.exists() and alignpath.exists():
            align=json.loads(alignpath.read_text(encoding='utf-8'))
            if [s['text'] for s in align['segments']]==[s['text'] for s in c['turns']]:
                print(cid+' 已存在，复用',flush=True);return
            raise RuntimeError('Existing output differs from source; use a new version directory: '+cid)
        if cid=='P01':
            sample=PROJECT/'02_自然语音试听样片_v0.1'
            shutil.copy2(sample/'P01_自然对话试听.wav',dest)
            meta=json.loads((sample/'P01_样片与参考转写.json').read_text(encoding='utf-8'))
            segments=[dict(turn=s['turn'],speaker=s['speaker'],text=s['text'],start=s['start'],end=s['end'],reference_type='synthesis_script_turn_alignment') for s in meta['segments']]
            assert sha(dest)==sha(sample/'P01_自然对话试听.wav')
        else:
            folder=cache/cid;folder.mkdir(exist_ok=True)
            async def utterance(index,turn):
                if turn.get('effect')=='dropout':
                    rng=random.Random(1707)
                    noise=array.array('h',[int(rng.uniform(-800,800)) for _ in range(int(1.5*RATE))])
                    if sys.byteorder!='little':noise.byteswap()
                    return noise.tobytes()
                rate=([1,0,2,1,-1,2,0,1][index%8] if turn['speaker']=='客服' else [4,-2,5,2,2,1,0,2][index%8])
                key=hashlib.sha256((turn['text']+VOICES[turn['speaker']]+str(rate)).encode()).hexdigest()[:12]
                mp3=folder/('%02d_%s.mp3'%(index+1,key));wav=mp3.with_suffix('.wav')
                async with semaphore:
                    if not mp3.exists() or mp3.stat().st_size<1000:
                        for attempt in range(3):
                            try:
                                await edge_tts.Communicate(turn['text'],VOICES[turn['speaker']],rate='%+d%%'%rate).save(str(mp3))
                                break
                            except Exception:
                                if attempt==2:raise
                                await asyncio.sleep(1+attempt)
                    if not wav.exists():
                        subprocess.run(['afconvert','-f','WAVE','-d','LEI16@24000',str(mp3),str(wav)],check=True,capture_output=True)
                    with wave.open(str(wav),'rb') as w:
                        assert (w.getnchannels(),w.getsampwidth(),w.getframerate())==(1,2,RATE)
                        audio=w.readframes(w.getnframes())
                    return trim(audio)
            clips=await asyncio.gather(*(utterance(i,t) for i,t in enumerate(c['turns'])))
            frames=bytearray(b'\0\0'*6000);segments=[]
            gaps=[260,180,350,210,170,230,220,370,240,180,250,210,240,220,200,180,300]
            for i,(t,data) in enumerate(zip(c['turns'],clips),1):
                start=len(frames)/(2*RATE);frames.extend(data);end=len(frames)/(2*RATE)
                segments.append(dict(turn=i,speaker=t['speaker'],text=t['text'],start=round(start,3),end=round(end,3),reference_type='synthesis_script_turn_alignment'))
                frames.extend(b'\0\0'*int(RATE*gaps[(i-1)%len(gaps)]/1000))
            base.wav_write(dest,bytes(frames))
        base.save_json(alignpath,dict(case_id=cid,audio=str(dest.relative_to(ROOT)),reference_type='神经语音合成脚本参考，非独立ASR转写；时间为轮次区间',engine='Microsoft Edge neural TTS via edge-tts',voices=VOICES,segments=segments))
        with wave.open(str(dest),'rb') as w:seconds=w.getnframes()/w.getframerate()
        print(cid+' 完成 '+str(round(seconds,1))+'秒',flush=True)
    # 每次只合成一个案例，案例内部最多两个并发请求，限制服务请求压力。
    for c in CASES:await case_audio(c)

def finalize():
    base.exports_and_qa()
    # 基础模板复用v1.0文档生成器；录音版本为v1.1，业务规则仍冻结v1.0。
    for p in ROOT.rglob('*'):
        if p.is_file() and p.suffix in ('.html','.txt') and '源文件' not in p.parts:
            text=p.read_text(encoding='utf-8')
            text=text.replace('本机系统语音引擎双角色合成','神经语音引擎双角色合成（女声客服、男声顾客，口语化脚本）')
            text=text.replace('16kHz','24kHz')
            if p.name=='00_材料包入口.html':
                text=text.replace('录音与规则材料包 v1.0','自然语音录音与规则材料包 v1.1')
            p.write_text(text,encoding='utf-8')
    # 给规则与项目说明增加TXT导出；解压后可直接打开，不依赖HTML渲染。
    class Text(HTMLParser):
        def __init__(self):super().__init__();self.values=[];self.skip=False
        def handle_starttag(self,tag,attrs):
            if tag=='style':self.skip=True
            if tag in ('h1','h2','h3','p','li','tr','br'):self.values.append('\n')
        def handle_endtag(self,tag):
            if tag=='style':self.skip=False
        def handle_data(self,data):
            if not self.skip:self.values.append(data)
    for name in ['00_项目委托与材料说明','01_模拟售后业务处理规则','02_工单字段与人工确认要求']:
        parser=Text();parser.feed((STUDENT/'业务资料'/(name+'.html')).read_text(encoding='utf-8'))
        (STUDENT/'业务资料'/(name+'.txt')).write_text(''.join(parser.values).strip()+'\n',encoding='utf-8')
    report=json.loads((ROOT/'质量检查报告.json').read_text(encoding='utf-8'))
    report.update(material_version='1.1',rule_version='1.0',engine='Microsoft Edge neural TTS via edge-tts',voices=VOICES,p01_identical_to_approved_sample=sha(STUDENT/'录音/P01.wav')==sha(PROJECT/'02_自然语音试听样片_v0.1/P01_自然对话试听.wav'))
    assert report['p01_identical_to_approved_sample']
    base.save_json(ROOT/'质量检查报告.json',report)
    (ROOT/'版本说明.txt').write_text('自然语音正式材料包 v1.1\n\n12段录音采用用户确认的女声客服/男声顾客神经语音，P01直接复用确认样片；其余11段口语化改写。业务规则仍为v1.0，参考转写、时间区间和证据随新版脚本更新。录音统一24kHz、16位、单声道WAV。\n\n只分发学员公开包.zip；教师完整材料包.zip及源文件含隐藏答案，不可发学员。解压后可直接播放WAV、阅读TXT。\n\n全部为AI合成教学模拟，非真人录制。未独立试听全部录音，尚未接第三方ASR/扣子验证。原v1.0及试听样片保留。\n',encoding='utf-8')
    for filename,folders in [('学员公开包.zip',[STUDENT]),('教师完整材料包.zip',[STUDENT,TEACHER])]:
        with zipfile.ZipFile(ROOT/filename,'w',zipfile.ZIP_DEFLATED) as z:
            for folder in folders:
                for p in sorted(folder.rglob('*')):
                    if p.is_file():z.write(p,str(p.relative_to(ROOT)))
            z.write(ROOT/'版本说明.txt','版本说明.txt')
            if len(folders)>1:z.write(ROOT/'质量检查报告.json','质量检查报告.json')
    validate()

def validate():
    class Links(HTMLParser):
        def __init__(self):super().__init__();self.links=[]
        def handle_starttag(self,tag,attrs):
            self.links.extend(v for k,v in attrs if k in ('href','src') and v)
    links=0
    for f in ROOT.rglob('*.html'):
        parser=Links();parser.feed(f.read_text(encoding='utf-8'))
        for value in parser.links:
            url=urlsplit(value)
            if url.scheme or not url.path:continue
            assert (f.parent/unquote(url.path)).exists(),(str(f),value)
            links+=1
    for c in CASES:
        a=json.loads((TEACHER/'参考转写'/(c['id']+'_alignment.json')).read_text(encoding='utf-8'))
        assert [x['text'] for x in a['segments']]==[x['text'] for x in c['turns']]
        for seg in a['segments']:assert seg['end']>seg['start']
        for n,quote in c['evidence']:assert quote in a['segments'][n-1]['text']
    with zipfile.ZipFile(ROOT/'学员公开包.zip') as z:
        assert z.testzip() is None
        assert sum(x.endswith('.wav') for x in z.namelist())==8
        assert not any('教师专用' in x or '/H0' in x or '源文件' in x for x in z.namelist())
        for name in z.namelist():
            if name.endswith(('.html','.txt','.json','.csv')):
                text=z.read(name).decode('utf-8-sig')
                assert '练习单200' not in text and '练习单二零零' not in text
    with zipfile.ZipFile(ROOT/'教师完整材料包.zip') as z:assert z.testzip() is None
    print('最终验证通过：12段自然语音、'+str(links)+'处有效链接、参考转写一致、公开包无隐藏案例答案。',flush=True)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--finalize-only',action='store_true');args=p.parse_args()
    if not args.finalize_only:asyncio.run(synth_all())
    finalize()
