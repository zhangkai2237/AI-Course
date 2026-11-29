"""检查交付物的链接、音频、公开/隐藏隔离和可读性，不调用外部服务。"""
from pathlib import Path
from html.parser import HTMLParser
from urllib.parse import unquote, urlsplit
import json, wave, zipfile

ROOT=Path(__file__).resolve().parent.parent

class Links(HTMLParser):
    def __init__(self):
        super().__init__();self.links=[]
    def handle_starttag(self,tag,attrs):
        for k,v in attrs:
            if k in ('href','src') and v:self.links.append(v)

errors=[];link_count=0
for f in ROOT.rglob('*.html'):
    p=Links();p.feed(f.read_text(encoding='utf-8'))
    for link in p.links:
        url=urlsplit(link)
        if url.scheme or not url.path:continue
        link_count+=1
        target=(f.parent/unquote(url.path)).resolve()
        if not target.exists():errors.append(str(f.relative_to(ROOT))+': '+link)

for f in ROOT.rglob('*.json'):
    json.loads(f.read_text(encoding='utf-8'))

public=ROOT/'学员公开包'
for f in public.rglob('*'):
    if f.is_file() and f.suffix in ('.html','.json','.txt','.csv'):
        text=f.read_text(encoding='utf-8-sig')
        for marker in ('练习单200','练习单二零零','H01_alignment','H02_alignment','H03_alignment','H04_alignment'):
            if marker in text:errors.append('公开材料泄漏：'+str(f.relative_to(ROOT))+': '+marker)

public_wavs=list((public/'录音').glob('*.wav'))
hidden_wavs=list((ROOT/'教师专用_勿发学员/隐藏录音').glob('*.wav'))
assert len(public_wavs)==8 and len(hidden_wavs)==4
seconds=0
for f in public_wavs+hidden_wavs:
    with wave.open(str(f),'rb') as w:
        assert (w.getnchannels(),w.getsampwidth(),w.getframerate())==(1,2,16000)
        seconds+=w.getnframes()/w.getframerate()
for name in ('学员公开包.zip','教师完整材料包.zip'):
    with zipfile.ZipFile(ROOT/name) as z:assert z.testzip() is None
assert not errors,'\n'.join(errors)
print('交付检查通过：%d处本地链接，12段WAV，%.1f分钟，两个ZIP完整，公开材料未检出隐藏案例标识。'%(link_count,seconds/60))
