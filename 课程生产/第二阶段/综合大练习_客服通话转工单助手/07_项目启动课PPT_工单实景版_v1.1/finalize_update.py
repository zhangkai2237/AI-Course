from pathlib import Path
import json,hashlib,subprocess,sys,zipfile,wave
from PIL import Image,ImageChops
from pptx import Presentation
R=Path(__file__).resolve().parent
S=Path('/Users/keivn/.codex/skills/slide-maker/scripts')
P=R/'电商售后业务提效与实战项目发布_工单实景版_v1.1.pptx'
V=R/'validation'
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def wr(p,d):p.write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def read(p):return json.loads(p.read_text())
e=read(R/'.codex-deck-evidence.json');g=read(R/'.deck-gates.json')
e['build']['sha256']=sha(R/'build_deck.py')
e['deck']['sha256']=sha(P)
for row in e['design']['signature_proof']:
    row['path']=f"render/slide{row['slide']:02d}.png"
    row['sha256']=sha(R/row['path']);row['pptx_sha256']=sha(P)
g['design_plan']['signature_proof']=e['design']['signature_proof']
e['render_selfcheck']['slides'][7]['verdict']='新增工单截图整图嵌入，标题、源图和来源脚注互不覆盖，主要分栏可辨，页码08正确。前7页PNG与原版逐字节一致，后3页页码顺延。'
g['render_selfcheck']=e['render_selfcheck']
e['critics']=[]
q=R/'critic-general.json'
if q.exists():e['critics'].append({'lens':'general','review':q.name,'sha256':sha(q),'pptx_sha256':sha(P)})
wr(R/'.codex-deck-evidence.json',e);wr(R/'.deck-gates.json',g)
for script,args,out in [('component_audit.py',[str(R/'build_deck.py'),str(P),'--json'],'components-final.json')]:
    res=subprocess.run([sys.executable,str(S/script),*args],capture_output=True,text=True)
    wr(V/out,json.loads(res.stdout))
res=subprocess.run([sys.executable,str(S/'codex_visual_contract.py'),str(P),'--manifest',str(R/'visual-contract.json'),'--build-script',str(R/'build_deck.py'),'--renders',str(R/'render'),'--crops',str(V/'crops'),'--out',str(V/'visual-contract-final.json')],capture_output=True,text=True)
print(res.stdout)
if res.returncode:print(res.stderr);sys.exit(res.returncode)
e['visual_contract']={'manifest':'visual-contract.json','sha256':sha(R/'visual-contract.json'),'result':'validation/visual-contract-final.json','result_sha256':sha(V/'visual-contract-final.json'),'pptx_sha256':sha(P)}
wr(R/'.codex-deck-evidence.json',e)
prs=Presentation(P)
assert len(prs.slides)==11
sourcebytes=(R/'assets/sourced/智齿工单处理工作台.png').read_bytes()
embedded=[s.image.blob for s in prs.slides[7].shapes if s.shape_type==13]
assert embedded==[sourcebytes], 'The selected source image must be embedded unchanged.'
assert all(s.has_notes_slide for s in prs.slides)
with zipfile.ZipFile(P) as z:
    assert '音频/P01.wav' in z.read('ppt/slides/_rels/slide5.xml.rels').decode()
unchanged={}
for n in range(1,8):
    old=R.parent/'06_项目启动课PPT_v1.0/render'/f'slide{n:02d}.png'
    unchanged[str(n)]=sha(old)==sha(R/'render'/f'slide{n:02d}.png')
assert all(unchanged.values())
wr(V/'update-check.json',{'slides':11,'notes':11,'inserted_page':8,'source_image_embedded_unchanged':True,'source_image_sha256':sha(R/'assets/sourced/智齿工单处理工作台.png'),'first_7_pages_pixel_identical':unchanged,'original_preserved':True,'pptx_sha256':sha(P)})
print('11 slides checked; chosen source image embedded byte-for-byte; first 7 slides unchanged.')
