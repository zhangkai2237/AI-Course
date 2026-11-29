from pathlib import Path
import json,hashlib
R=Path(__file__).resolve().parent
BASE=R.parent/'06_项目启动课PPT_v1.0'
P=R/'电商售后业务提效与实战项目发布_工单实景版_v1.1.pptx'
V=R/'validation';V.mkdir(exist_ok=True)
def read(p):return json.loads(p.read_text())
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def write(p,v):p.write_text(json.dumps(v,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def shift(n):return n+1 if n>=8 else n
g=read(BASE/'.deck-gates.json');e=read(BASE/'.codex-deck-evidence.json')
e['deck']={'pptx':P.name,'sha256':sha(P),'slide_count':11}
e['build']={'script':'build_deck.py','sha256':sha(R/'build_deck.py'),'strict_layout':True}
e['review_effort']='fast';e['fast_basis']='post-build default — narrow user-authorized update: add the selected official workbench screenshot after project scope; one independent generalist reviews the complete 11-slide final deck.'
e['interview']['length']='原10页获批；用户指定插入第三张截图，因此新增第8页，总计11页。'
e['interview']['record']+=' 本轮用户原话：把第三张放到PPT里的合适位置。'
e['content']['checkpoint']={'mode':'approved','record':'用户明确指定第三张工单处理截图插入既有PPT；位置选在项目范围之后，常规实施无需再次确认。'}
g['content']['checkpoint']=e['content']['checkpoint']
for d in [g['content'],e['content']]:
    for row in d['slides']:row['slide']=shift(row['slide'])
    d['slides'].insert(7,{'slide':8,'role':'evidence','takeaway':'工单形成后仍需持续跟进、更新状态和协同处理','evidence':['assets/sourced/credits.txt','https://help.zhichi.com/pages/c11783/'],'units':1})
for row in e['design']['slides']:row['slide']=shift(row['slide'])
e['design']['slides'].insert(7,{'slide':8,'function':'slide_workbench','form':'full source screenshot','runner_up':'screenshot with a bullet sidebar','reason':'用户选择的复杂界面需要尽可能放大完整展示，讲解放备注，不添加固定字段要求。','categorical':False,'components':['picture']})
e['design']['checkpoint']={'mode':'approved','record':'用户指定采用第三张图片，沿用已批准视觉风格；作为第8页独立全图展示，来源随页保留。'}
g['design_plan']['checkpoint']=e['design']['checkpoint']
g['design_plan']['build_script']=str(R/'build_deck.py')
g['design_plan']['form_ledger'].insert(7,'full source screenshot')
g['design_plan']['icon_family']='lucide outline, existing semantic category marks now on slides 2 and 9'
for row in e['icons']:row['slide']=shift(row['slide'])
for row in e['waivers']:
    if isinstance(row.get('slide'),int):row['slide']=shift(row['slide'])
for row in e['render_selfcheck']['slides']:row['n']=shift(row['n'])
e['render_selfcheck']['slides'].insert(7,{'n':8,'verdict':'Pending final screenshot visual check.'})
g['render_selfcheck']=e['render_selfcheck']
proof=[]
for role,n in [('signature',7),('complex',9),('data',3)]:
    png=R/'render'/f'slide{n:02d}.png'
    if png.exists():proof.append({'role':role,'slide':n,'path':str(png.relative_to(R)),'sha256':sha(png),'pptx_sha256':sha(P)})
if proof:e['design']['signature_proof']=proof;g['design_plan']['signature_proof']=proof
e['content']['sources'].extend([{'kind':'provided','path':'assets/sourced/智齿工单处理工作台.png','sha256':sha(R/'assets/sourced/智齿工单处理工作台.png')},{'kind':'web','locator':'https://help.zhichi.com/pages/c11783/'}])
e['content']['claim_ledger'].append({'id':'C11','claim':'所选截图来自智齿官方SLA使用指南，展示工单处理界面。','source':'https://help.zhichi.com/pages/c11783/','verified':True})
g['provenance']['claims'].append({'id':'C11','claim':'用户选定的第三张截图取自智齿官方帮助文档。','source':'https://help.zhichi.com/pages/c11783/','verdict':'CONFIRMED','primary_sources':['https://help.zhichi.com/pages/c11783/']})
g['critic']={'waived':'本轮小范围更新正在进行完整独立复核，旧10页审阅不得作为11页的终验。','waived_category':'already-reviewed-minor-edit'}
e['critics']=[]
q=R/'critic-general.json'
if q.exists():e['critics'].append({'lens':'general','review':q.name,'sha256':sha(q),'pptx_sha256':sha(P)})
manifest=read(BASE/'visual-contract.json')
for row in manifest['icons']:row['slide']=shift(row['slide'])
manifest['zones'].append({'id':'p08_screenshot_source','slide':8,'subject':{'rect':[.2,.78,9.6,4.22]},'clear_of':[{'text':'界面来源：智齿科技官方帮助中心 · SLA 使用指南（点击查看）'}],'min_gap':.12})
write(R/'visual-contract.json',manifest)
write(R/'.deck-gates.json',g);write(R/'.codex-deck-evidence.json',e)
card=read(BASE/'validation/contract-card.json');card['content']=g['content']['slides'];card['design']=g['design_plan'];card['motion']={str(i):'static — 讨论和外部界面观察需要完整呈现，无自动翻页。' for i in range(1,12)}
card['update']='用户指定新增工单实景页，放在原第7页后。范围和作业要求沿用原稿；图中字段与示例SLA值不构成课程标准。'
card['source_page']='https://help.zhichi.com/pages/c11783/'
write(V/'contract-card.json',card)
print('11-slide update evidence prepared.')
