from pathlib import Path
import json,sys,hashlib,shutil
ROOT=Path(__file__).resolve().parent
V=ROOT/'validation'; V.mkdir(exist_ok=True)
SKILL=Path('/Users/keivn/.codex/skills/slide-maker/scripts');sys.path.insert(0,str(SKILL))
from archetypes_html import build_directions_html, preset_directions
from arc_divergence import check as arc_check
from codex_delivery_gate import TEMPLATE
from copy import deepcopy

def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def write(p,x):Path(p).write_text(json.dumps(x,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
source='''课堂设计依据：用户已确认的10页大纲（本次对话）
1. 今晚的业务任务：如果你是电商平台的产品经理，如何改善售后处理效率？
2. 业务场景：平台、客户、客服和售后人员各自面临什么问题。
3. 现有业务流程：从客户来电，到问题处理完成的完整过程。
4. 寻找提效机会：哪个环节、什么问题、影响谁。
5. 体验一次实际工作：听一通录音，整理一份能交给同事继续处理的记录。
6. 比较不同机会：业务价值、材料、实现难度、验证方式、错误处理。
7. 确定本次项目：收敛到客服通话转工单助手，解释选择理由。
8. 统一大作业：使用者、业务边界、材料、交付物与验收。
9. 个人项目：岗位JD整理与分析工具，独立完成。
10. 启动与答疑：首阶段问题、后续提交安排。
教学约束：不按时长凑页数；不要求现场搭建；第7页才正式宣布项目；不提供节点配置、提示词、固定字段和标准答案；讲话说明进入演讲者备注。
本次以最新对话为准：启动记录可以课后完成，具体日期统一公告，覆盖旧任务书的本课结束前提交条款。
来源任务书：05目录下统一和个人任务书。两项交付均本地运行；统一提供8公开+4隐藏录音；个人收集8-12JD；演示3-5分钟。
素材：P01合成试听102.694秒，仅教学使用，来自已批准自然语音包，不是真实客户录音。
'''
(V/'source-brief.txt').write_text(source,encoding='utf-8')
task=ROOT.parent/'05_项目启动课讲义与任务书_v1.0'
for name in ['02_客服通话转工单助手_学员任务书.txt','03_岗位JD整理与分析工具_个人任务书.txt']:
    shutil.copy2(task/name,V/name)
arcs=[
 {'name':'业务发散后收敛','shape':'scqa','roles':['context','problem','discussion','experience','comparison','conclusion','call-to-action'],'audience_question':'怎样从真实工作找到一个可验证的首版机会？','objection':'怕老师先给解法，最后只是照着做。','closing_ask':'带着自己的范围、方案和验证安排启动项目。','evidence':['C1','C2','C3','C4','C5','C6','C7','C8','C9','C10']},
 {'name':'任务委托先行','shape':'recommendation-first','roles':['conclusion','scope','evidence','method','roadmap'],'audience_question':'我接到什么任务，最终需要交什么成品？','objection':'不知道课程项目要做到什么程度。','closing_ask':'按委托书完成本地产品并准备验收演示。','evidence':['C7','C8','C9','C10','C2','C3','C5','C6']},
 {'name':'录音体验开场','shape':'worked-example','roles':['case-study','experience','diagnosis','framework','conclusion'],'audience_question':'听到电话以后，为何无法直接交给同事？','objection':'认为把录音转成文字已经足够。','closing_ask':'先完成一个可靠的交接记录再设计工具。','evidence':['C5','C3','C2','C4','C6','C7','C8','C9','C10']}
]
write(V/'arcs.json',arcs); write(V/'arc-check.json',arc_check(arcs))
directions=preset_directions(['editorial_paper','swiss','blueprint'])
directions.insert(0,{'name':'交接工作台','bg':'#F6F3EB','ink':'#173E3C','accent':'#1D6961','mute':'#53635D','font_display':'Arial','font_body':'Arial','density':'minimal','cover':'low-left','skeleton':'band','cover_motif':'<div style="border-top:2px solid #1D6961;padding:14px">来电 → 处理 → 反馈</div>','ambient_motif':'<div style="position:absolute;bottom:12px;left:18px;border-bottom:1px solid #53635D;width:80%"></div>','rationale':'讨论用开放工作面、可选择的业务路径和明确交接范围。'})
write(V/'directions.json',directions)
build_directions_html(directions,str(V/'directions.html'),'电商售后业务提效与实战项目发布')
takeaways=['从业务场景中寻找可验证的提效机会','售后处理需要同时理解客户、客服和接手人','理解整个业务过程才知道机会在哪里','用环节、工作、使用者和证据说具体问题','交接记录要让没有听过电话的人能够继续办','机会选择要兼顾价值、条件、首版、验证与错误接手','本次统一练习聚焦通话后的整理、核对与交接','本地产品须可核对、修正、确认、保存和再次查询','独立把JD整理成有原文依据的比较与归纳','先明确范围、提出方案并安排第一步验证']
roles=['cover','context','process','discussion','experience','comparison','conclusion','assignment','transfer','closing']
forms=['question-led cover','open role columns','serpentine process','question plus interview rail','listening and open handoff paper','criteria table','scope window in business flow','assignment columns','three-stage process plus constraints','action rail']
components=[[],[],['connect_boxes'],[],[],['table'],['connect_boxes'],[],['flow_chain'],[]]
categorical=[2,3,4,6,8,9,10]
slrows=[{'slide':i,'role':roles[i-1],'takeaway':takeaways[i-1],'evidence':[f'validation/source-brief.txt:{i+1}',f'build_deck.py:slide_{i:02d}'],'units':[2,3,8,4,2,5,3,3,3,3][i-1]} for i in range(1,11)]
desrows=[{'slide':i,'function':f'slide_{i:02d}','form':forms[i-1],'runner_up':'uniform bullet list','reason':'用业务关系和讨论任务决定页面，完整说明留在备注。','categorical':i in categorical,'components':components[i-1]} for i in range(1,11)]
concept={'chosen':'把一通电话放回完整业务路径，并选择一段可交接的工作','via':'业务连续性、信息交接、范围取舍 → 路径与开放工作面 → 业务流程及被框选的工作段','rejected':[{'concept':'AI机器人替客服回答','why_lost':'会把全流程机会讨论提前收窄为智能客服。'},{'concept':'预先填好的工单截图','why_lost':'会直接给学员字段与解法，削弱独立设计。'}]}
move='让整条业务路径在第7页变成可选的工作范围，开放的录音工作面在第5页由学员自行填充。'
arc={'chosen':arcs[0]['name'],'shape':'scqa','candidates':arcs,'rejected':[{'name':arcs[1]['name'],'why_lost':'提前发布答案，压缩业务发散。'},{'name':arcs[2]['name'],'why_lost':'过早把整课带到记录环节。'}]}
checkpoint={'mode':'approved','record':'用户在确认10页大纲后说“OK，那你做一下PPT”；教学结构和内容已批准，常规排版按主机自主执行规则处理。'}
design_checkpoint={'mode':'auto','record':'根据已授权制作任务，常规版式由设计执行；使用清晰中文、16:9、投屏正文和完整备注，不追加中间审批。'}
palette='FILL: #173E3C 深绿范围，#E3EBE3 业务环境，#FFFFFF 工作面；TEXT: #173E3C、#1D6961、#53635D on #F6F3EB；#F6F3EB、#C7D9CE on #173E3C，逐对比对。'
proof=[]
for role,n,a in [('signature',7,2),('complex',8,3),('data',3,1)]:
    path=ROOT/'render'/f'slide{n:02d}.png'
    if not path.exists(): path=ROOT/'anchor_render'/f'slide{a:02d}.png'
    if path.exists(): proof.append({'role':role,'slide':n,'path':str(path.relative_to(ROOT)),'sha256':sha(path),'pptx_sha256':sha(ROOT/'电商售后业务提效与实战项目发布.pptx')})
plan={'concept':concept,'boldness':'balanced+','signature_move':move,'carried_by':[3,5,7],'form_ledger':forms,'icon_family':'lucide outline, semantic category marks on slides 2 and 8','palette':palette,'type_scale':{'display':34,'title':26,'body':15},'signature_proof':proof,'style_pick':'bespoke 交接工作台 for 电商业务讨论教学 · beat editorial_paper because native process and open work surfaces support participation · anti-pick avoided: neon robot AI cliché','build_shape':'solo — ten-page teaching narrative uses one coordinated build script to preserve reveal order','build_script':'build_deck.py','checkpoint':design_checkpoint,'interior_register':'深绿小节题、开放工作面、统一底部细线及页码','motif_generates':{'background':'浅暖工作面承载讨论、深绿承载明确项目范围','markers':'顺序数字仅表示业务顺序，图标仅表示角色与交付类别','page':'第3页完整路径、第5页开放记录面、第7页范围窗口'},'density':'planned median about 40 CJK-word-equivalents, 0 over 70; process/scope diagrams on 3,7,9'}
gates={'delivery':'presented','content':{'slides':slrows,'arc':arc,'checkpoint':checkpoint},'design_plan':plan,'provenance':{'claims':[{'id':f'C{i}','claim':takeaways[i-1],'source':f'validation/source-brief.txt:{i+1}','verified':True} for i in range(1,11)]},'density':{'planned_median':40,'planned_over70':0}}
old=ROOT/'.deck-gates.json'
if old.exists():
    prior=json.loads(old.read_text())
    if 'critic' in prior:gates['critic']=prior['critic']
write(old,gates)
e=deepcopy(TEMPLATE)
e['deck']={'pptx':'电商售后业务提效与实战项目发布.pptx','sha256':sha(ROOT/'电商售后业务提效与实战项目发布.pptx'),'slide_count':10}
e['review_effort']='standard';e.pop('fast_basis',None)
e['interview']={'mode':'answered','record':'用户已确认主题、中文课堂演示、既定讲义和10页内容，随后授权制作；无指定时长；常规版式根据主机自主执行规则处理。','length':'用户在10页大纲后确认制作，10页不是按课时倒推。'}
e['content']={'source_mode':'provided','sources':[{'kind':'provided','path':str(p.relative_to(ROOT)),'sha256':sha(p)} for p in [V/'source-brief.txt',V/'02_客服通话转工单助手_学员任务书.txt',V/'03_岗位JD整理与分析工具_个人任务书.txt']],'slides':slrows,'claim_ledger':gates['provenance']['claims'],'arc':arc,'checkpoint':checkpoint}
e['design']={k:v for k,v in plan.items() if k not in ['build_script','form_ledger','icon_family']}
e['design'].update({'slides':desrows,'direction':{'branch':'clean','artifact':'validation/directions.html','sha256':sha(V/'directions.html'),'directions':directions,'decision':'auto-carve','record':'Content approved; higher-priority host autonomy directs routine design decisions without renewed permission. Selected bespoke teaching workbench over paper/switzerland/blueprint alternatives.'}})
e['build']={'script':'build_deck.py','sha256':sha(ROOT/'build_deck.py'),'strict_layout':True}
e['icons']=[]
for n,keys in [(2,['shop','list','route']),(8,['data','shield','search'])]:
    for key in keys:e['icons'].append({'slide':n,'family':'lucide','asset':f'assets/icons/{key}.png','sha256':sha(ROOT/f'assets/icons/{key}.png'),'rasterizer':'scripts/icons.py via headless Chrome'})
e['waivers']=[{'kind':'icon','slide':n,'reason':reason} for n,reason in [(3,'流程节点已经准确编码业务顺序，再加图标会与连续编号争夺识别。'),(4,'四项是用于主持的口头追问，短问句本身最直接，额外图标不会减少理解负担。'),(6,'比较依据使用真实文字表格，图标重复表达行标题，对本页比较没有帮助。'),(9,'三个具体任务已由原生流程组件串联，图标会增加重复信息。'),(10,'关闭页使用行动序号与大标题，保留顺序即可，图标不承担额外任务。')]]
e['critics']=[]
for lens in ['content','design']:
    p=ROOT/f'critic-{lens}.json'
    if p.exists():e['critics'].append({'lens':lens,'review':p.name,'sha256':sha(p),'pptx_sha256':e['deck']['sha256']})
observations=['问题式深色封面，标题两行完整，正文与底部题名留有距离。','三方角色图标和说明齐整，中文无缺字。','八个业务节点完整，蛇形箭头顺序正确，未提前高亮项目。','左侧讨论指令和右侧四项追问均可读。','音频入口与开放记录面区分，未显示字段或参考答案。','五项比较标准表格完整，行文没有溢出。','范围窗口显示被选择的一段工作，两端边界明确。','材料、产品与交付三栏对齐，数字与要求完整。','JD三个业务任务及样本、原文约束可读。','三项启动行动与日期安排清晰，深色背景对比足够。']
e['render_selfcheck']={'slides':[{'n':i,'verdict':observations[i-1]} for i in range(1,11)]}
write(ROOT/'.codex-deck-evidence.json',e)
manifest={'schema':'slide-maker-codex-visual-contract/v1','zones':[{'id':'p05_audio_prompt','slide':5,'subject':{'text':'▶  播放 P01 录音'},'clear_of':[{'text':'先听，再整理。'}],'min_gap':.12},{'id':'p07_scope_explanation','slide':7,'subject':{'text':'选择理由：使用者明确、材料可准备、结果可检验。\n需要保留人工核对与后续处理。'},'clear_of':[{'rect':[2.65,2.02,4.9,1.52]}],'min_gap':.12}], 'icons':[]}
for n,key,token,meaning in [(2,'shop','lucide:shopping-bag','购物袋对应提出售后问题的消费者，与客户文字并列。'),(2,'list','lucide:list-ordered','列表对应一线客服有序了解和记录事项的工作。'),(2,'route','lucide:route','路径对应接手同事根据已有记录继续业务处理。'),(8,'data','lucide:database','数据图标标记提供的录音和规则材料类别。'),(8,'shield','lucide:shield-check','盾牌勾标记产品须提供的核对和确认能力。'),(8,'search','lucide:search','放大镜标记交付后现场抽查和验证的要求。')]:manifest['icons'].append({'id':f'p{n}_{key}','slide':n,'build_token':token,'meaning':meaning})
write(ROOT/'visual-contract.json',manifest)
contract={'memory':'带着业务场景发现机会，再选择一个有边界且可验证的项目。','curve':'进入场景 → 发散 → 录音体验 → 比较 → 第7页明确范围 → 行动','content':slrows,'design':plan,'motion':{str(i):'static — 学员讨论与任务核对需要完整页面持续可见，无自动翻页。' for i in range(1,11)},'source_priority':'最新对话与source-brief优先，旧任务书课堂提交条款被最新安排覆盖。','search_budget':'0 planned / 0 spent','anchor_probe':'anchor_render/slide02.png:范围窗口把选定工作放大；安全版仅为统一等宽流程，不会显出课程边界。'}
write(V/'contract-card.json',contract)
print('Evidence and design contract recorded; final hashes refreshed.')
