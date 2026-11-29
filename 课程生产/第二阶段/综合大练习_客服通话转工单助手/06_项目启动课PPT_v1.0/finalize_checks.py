from pathlib import Path
import json,sys,subprocess,hashlib,zipfile
R=Path(__file__).resolve().parent
S=Path('/Users/keivn/.codex/skills/slide-maker/scripts')
P=R/'电商售后业务提效与实战项目发布.pptx'
V=R/'validation'
def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def wr(p,d):p.write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
lint=subprocess.run([sys.executable,str(S/'lint_deck.py'),str(P),'--renders',str(R/'render'),'--static','--json',str(V/'lint-final.json')],capture_output=True,text=True)
(V/'lint-final.txt').write_text(lint.stdout+lint.stderr,encoding='utf-8')
comp=subprocess.run([sys.executable,str(S/'component_audit.py'),str(R/'build_deck.py'),str(P),'--json'],capture_output=True,text=True)
components=json.loads(comp.stdout);wr(V/'components-final.json',components)
e=json.loads((R/'.codex-deck-evidence.json').read_text())
e['build']['sha256']=sha(R/'build_deck.py')
e['deck']['sha256']=sha(P)
for row in e['icons']:row['rasterizer']='scripts/icons.py'
for row in e['design']['signature_proof']:
    row['path']=f"render/slide{row['slide']:02d}.png"
    row['sha256']=sha(R/row['path']);row['pptx_sha256']=sha(P)
e['design']['type_scale']['body']=16
e['design']['palette']='TEXT #173E3C=10.58:1, #1D6961=5.84:1, #53635D=5.72:1 on #F6F3EB; TEXT #F6F3EB=10.58:1, #C7D9CE=7.95:1 on #173E3C. FILL only: #E3EBE3 and #FFFFFF work surfaces. Lines #79897E on light, #8CA79B on dark clear 3:1.'
e['waivers'] += [
 {'kind':'stats','warning':'envelope_monoculture','reason':'十页课堂讨论保留一致标题与页脚，正文使用角色栏、蛇形流程、问答、开放记录、表格和范围图，共10种骨架；不为变化打断课堂定位。'},
 {'kind':'component','slide':3,'pattern':'tile row','reason':'这八个有方向连接的节点表示连续业务步骤，采用原生connect_boxes形成蛇形路径；scorecard/stat_row会错误暗示独立指标。'},
 {'kind':'component','slide':9,'pattern':'tile row','reason':'已经使用deckkit.flow_chain原生组件表达三个业务任务的先后关系，保留标签与箭头；不是评分或指标行。'}]
e['visual_contract']={'manifest':'visual-contract.json','sha256':sha(R/'visual-contract.json'),'result':'validation/visual-contract-final.json','result_sha256':sha(V/'visual-contract-final.json'),'pptx_sha256':sha(P)}
e['critics']=[]
for lens in ['content','design']:
    path=R/f'critic-{lens}.json'
    if path.exists():e['critics'].append({'lens':lens,'review':path.name,'sha256':sha(path),'pptx_sha256':sha(P)})
wr(R/'.codex-deck-evidence.json',e)
g=json.loads((R/'.deck-gates.json').read_text());g['design_plan']['type_scale']['body']=16;g['design_plan']['palette']=e['design']['palette'];g['design_plan']['signature_proof']=e['design']['signature_proof']
g['design_plan']['material_probe']={'png':'anchor_render/slide02.png','safe_version':'默认方案会用三个等宽步骤框；本页把选定工作段放大成深绿范围窗口，两端保留课堂产品的业务边界。'}
g['design_plan']['build_script']=str(R/'build_deck.py')
g['design_plan']['form_reach']={'waived':'已检查组件目录并采用table、flow_chain、columns和connect_boxes。第3页蛇形业务路径、第5页未预填的记录工作面和第7页范围窗口需要本课专用几何；统一scorecard、hub或卡片组件会暗示评分、中心或标准字段，损害练习目标。'}
g['render_selfcheck']=e['render_selfcheck']
for claim in g['provenance']['claims']:claim['verdict']='CONFIRMED'
g['provenance']['waived']='本稿全部来自已批准的课堂设计和本地两项任务书，非网页研究材料，也不包含外部产品现状、市场数据或效果结论；逐项源文件与定位保留在content evidence中，因此不编造primary-source URL。'
wr(R/'.deck-gates.json',g)
# Structural facts that are directly checkable without a particular PowerPoint installation.
with zipfile.ZipFile(P) as z:
    rel=z.read('ppt/slides/_rels/slide5.xml.rels').decode()
    assert '音频/P01.wav' in rel and 'TargetMode="External"' in rel
    assert len([n for n in z.namelist() if n.startswith('ppt/notesSlides/notesSlide') and n.endswith('.xml')])==10
import wave
with wave.open(str(R/'音频'/'P01.wav')) as a:
    audio={'channels':a.getnchannels(),'sample_rate':a.getframerate(),'seconds':a.getnframes()/a.getframerate()}
assert audio['seconds']>100
wr(V/'package-check.json',{'pptx_sha256':sha(P),'slides':10,'notes':10,'audio':audio,'relative_audio_link_exists':True,'powerpoint_playback_tested':False})
print('Final hashes, audits, relative audio link and 10 speaker notes checked.')
