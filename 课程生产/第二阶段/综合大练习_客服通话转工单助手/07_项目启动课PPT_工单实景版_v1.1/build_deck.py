#!/usr/bin/env python3
"""Editable teaching deck, built with slide-maker DeckKit. All lengths in inches.
Static by design: discussion prompts remain on screen; no time target or automatic advance.
"""
from pathlib import Path
import sys, os, json, shutil
os.environ.setdefault('SLIDE_MAKER_NO_ENV_CHECK','1')
os.environ.setdefault('MPLCONFIGDIR','/private/tmp/ai-course-mpl')
SKILL=Path('/Users/keivn/.codex/skills/slide-maker')
sys.path.insert(0,str(SKILL/'scripts'))
import deckkit as dk
from icons import icon_png
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

ROOT=Path(__file__).resolve().parent
OUT=ROOT/'电商售后业务提效与实战项目发布_工单实景版_v1.1.pptx'
ASSET=ROOT/'assets'/'icons'
ASSET.mkdir(parents=True,exist_ok=True)
BG='#F6F3EB'; INK='#173E3C'; TEAL='#1D6961'; ORANGE='#A74024'
MUTE='#53635D'; PALE='#E3EBE3'; WARM='#F1DFD3'; WHITE='#FFFFFF'; LINE='#79897E'
dk.set_palette(deep=INK,blue=TEAL,magenta=ORANGE,mono=MUTE,accents=[TEAL,ORANGE,'#73603C'])
dk.set_ground(BG); dk.set_geometry(radius=0,rule_w=0.8)
dk.FONT='Arial'; dk.DISPLAY='Arial'; dk.MONO='Arial'
dk.EAFONT='Hiragino Sans GB'; dk.EADISPLAY='Hiragino Sans GB'
prs=dk.blank_deck()
ICON_TOKENS={'shop':'lucide:shopping-bag','list':'lucide:list-ordered','route':'lucide:route','clock':'lucide:clock-3','shield':'lucide:shield-check','data':'lucide:database','search':'lucide:search'}
ICONS={}
for key,token in ICON_TOKENS.items():
    target=ASSET/(key+'.png')
    if not target.exists():
        local=Path('/Users/keivn/Library/Caches/slide-maker/icons')/(token.replace(':','__')+'.svg')
        icon_png(str(local),str(target),color=TEAL,px=256)
    ICONS[key]=target

BG,INK,TEAL,ORANGE,MUTE,PALE,WARM,WHITE,LINE=[RGBColor.from_string(v.lstrip('#')) for v in (BG,INK,TEAL,ORANGE,MUTE,PALE,WARM,WHITE,LINE)]

def tx(s,x,y,w,h,txt,size=16,c=INK,bold=False,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP):
    if 9 <= size < 12: size=10
    elif 12 <= size < 19: size=16
    elif 19 <= size < 26: size=20
    color=RGBColor.from_string(c.lstrip('#')) if isinstance(c,str) else c
    paragraphs=[[(p,size,color,bold,False)] for p in txt.split('\n')]
    return dk.text(s,x,y,w,h,paragraphs,align=align,anchor=anchor,space_after=0)

def rect(s,x,y,w,h,fill,line=None):
    return dk.box(s,x,y,w,h,fill=fill,line=line)

def rule(s,x,y,w,c=LINE):
    c=RGBColor.from_string(c.lstrip('#')) if isinstance(c,str) else c
    return dk.connector(s,(x,y),(x+w,y),color=c,width=0.8,arrow=False)

def title(s,n,section,heading,sub=None,dark=False):
    if n >= 8: n += 1
    color=BG if dark else INK
    tx(s,.5,.77,9,.62,heading,26,c=color,bold=True)
    tx(s,.5,.3,8.9,.25,section,10,c=('#C7D9CE' if dark else TEAL),bold=True)
    if sub: tx(s,.5,1.46,9,.48,sub,14,c=('#C7D9CE' if dark else MUTE))
    rule(s,.5,5.15,9,c=('#8CA79B' if dark else LINE))
    tx(s,.5,5.27,8,.19,'AI 产品经理实战  /  项目启动',8,c=('#C7D9CE' if dark else MUTE))
    tx(s,9.05,5.23,.45,.25,f'{n:02d}',10,c=('#C7D9CE' if dark else TEAL),align=PP_ALIGN.RIGHT)

def note(s,txt): dk.speaker_notes(s,txt)
def ic(s,key,x,y,size=.36): return dk.icon(s,str(ICONS[key]),x,y,size,alt=ICON_TOKENS[key])

def slide_01():
    s=dk.add_slide(prs); dk.slide_background(s,INK)
    dk.design_intent(s,envelope='bleed',weight='left',reason='Question-led class opening with an open business question and restrained left aligned display type.')
    tx(s,.55,.55,8,.3,'综合实战 · 项目启动',12,c='#C7D9CE',bold=True)
    tx(s,.55,1.55,8.8,1.65,'一通售后电话，\n哪些工作值得提效？',34,c=BG,bold=True)
    tx(s,.6,3.65,8.8,.5,'进入业务现场  →  寻找机会  →  确定项目',16,c='#C7D9CE')
    rule(s,.6,4.63,8.8,c='#8CA79B')
    tx(s,.6,4.85,8.8,.3,'电商售后业务提效与实战项目发布',12,c=BG)
    note(s,'''【开场】今晚把大家放进一个电商平台产品团队的场景。先了解售后同事每天要完成什么，再讨论哪些环节值得改善。请先从业务动作和实际困难出发。
【课堂目标】大家能够指出一个具体机会，解释它影响谁、准备怎样验证；随后领取统一大作业和个人项目。今晚按内容推进，不设固定时长，不要求为了进度现场搭建。
【提问】假设你明天接到售后负责人委托，你首先会去了解哪几件事？可以追问使用者、现有流程、重复工作、信息流和接手人。
【过渡】先认识这家平台和参与售后工作的几类人。''')
    return s

def slide_02():
    s=dk.add_slide(prs); title(s,2,'进入业务现场','同一件售后问题，三方都要接得住','简木生活｜家居日用品电商平台（教学模拟）')
    cols=dk.columns(3,slide=s,top=2.15,bottom=.9,margin=.5,gap=.38)
    data=[('shop','客户','把问题说清楚','希望有人跟进\n知道下一步是什么'),('list','一线客服','了解情况并推进处理','核对信息与规则\n安排后续工作'),('route','接手同事','依据已有记录继续办','知道已做什么\n还需要处理什么')]
    for (x,y,w,h),(key,who,lead,body) in zip(cols,data):
        dk.icon(s,str(ICONS[key]),x,y,.42,alt=ICON_TOKENS[key])
        tx(s,x,y+.62,w,.45,who,21,bold=True)
        tx(s,x,y+1.24,w,.4,lead,16,bold=True)
        tx(s,x,y+1.86,w,1,body,15,c=MUTE)
    note(s,'''【业务设定】简木生活是教学模拟的家居日用品电商平台，可能接到破损、错发、物流、使用咨询和投诉等售后电话。企业、订单、人物和政策均为虚构。这里不设定未经测量的通话量、处理成本或提升比例。
【讲解】客户关心问题有没有人处理、下一步是什么。一线客服要了解情况、核对已有信息和规则，并安排继续处理。接手同事可能来自售后、物流或主管，他们需要知道已确认的事实、前面的沟通和未完成事项。请先把这些当作访谈和验证的起点。
【提问】如果只和客服聊，可能忽略谁的需求？记录看起来完整，但接手人仍然不能处理，可能缺少什么？接住回答，不在这里给工单字段模板。
【过渡】把视角从角色扩展到整个业务过程。''')
    return s

def slide_03():
    s=dk.add_slide(prs); title(s,3,'理解现有流程','从客户来电，到问题处理完成','先把业务走通，再寻找值得改变的环节。')
    labels=['客户提出问题','客服了解情况','补充资料','核对信息与规则','安排下一步','记录并交接','相关人员处理','反馈与更新结果']
    cells=[]
    for row in range(2):
        for col in range(4):
            logical=col if row==0 else 3-col
            cells.append((.5+logical*2.32,2.15+row*1.45,2.04,.83))
    for i in range(7):
        dk.connect_boxes(s,cells[i],cells[i+1],color=TEAL,width=1.2,gap=.04)
    for i,((x,y,w,h),label) in enumerate(zip(cells,labels)):
        rect(s,x,y,w,h,WHITE,line=TEAL)
        tx(s,x+.12,y+.08,w-.24,.18,f'{i+1:02d}',9,c=TEAL,bold=True)
        tx(s,x+.12,y+.34,w-.24,.35,label,14,bold=True)
    note(s,'''【讲解】这是一条便于课堂讨论的简化流程。客户先说明问题，客服追问必要情况；资料不齐时要补充。核对订单信息和业务规则以后，确定下一步由谁做什么，再留下记录、交给相关同事继续处理，最后反馈客户并更新结果。真实业务可能在多个环节来回补资料。
【边界提醒】这里介绍的是业务现状，不代表练习里会提供真实订单、物流和退款接口。产品能做什么，需要在选定范围后另行明确。
【提问】哪个环节是客服在做，哪个环节可能要等其他部门？哪里会发生重复输入、重复追问或重新听录音？请大家先指出环节，不急着选择技术。
【板书】可以在白板上标记大家指出的位置。暂不高亮“记录并交接”，避免把全班讨论导向预设结论。
【过渡】用同一套提问方式，尽量把提效机会说具体。''')
    return s

def slide_04():
    s=dk.add_slide(prs); title(s,4,'发散讨论','你会先改善哪个环节？','从重复、等待、遗漏、返工中寻找线索。')
    tx(s,.5,2.27,3.35,1.42,'选一个环节，\n把问题说具体。',26,bold=True)
    labels=[('哪里','发生在什么环节？'),('什么事','具体哪项工作费力？'),('谁受影响','客服、客户还是接手人？'),('怎么知道','需要什么证据来验证？')]
    rail_top,rail_bottom=2.08,4.76
    rail_pitch=(rail_bottom-rail_top)/len(labels)
    for i,(a,b) in enumerate(labels):
        y=rail_top+i*rail_pitch
        tx(s,4.35,y,1.05,.4,a,14,c=TEAL,bold=True)
        tx(s,5.55,y,3.9,.42,b,16)
        if i<3: rule(s,4.35,y+.53,5.1)
    note(s,'''【主持】请大家自由提出机会，先不要评判。既可以谈客户沟通，也可以谈资料收集、规则核对、交接、跟进和质量检查。前面的重复、等待、遗漏和返工只是观察提示，不是已证明的平台结论。
【追问】遇到“做个智能客服”“自动化所有售后”这样的回答，把它拉回一个动作：在哪个环节？谁在做？现在为什么费力？如果变好了，怎样看出来？遇到直接报工具名的回答，先请对方描述使用者要完成的任务。
【板书】按“环节—问题—使用者—待验证证据”记下候选，保留不同方向。不要把不适合本次练习的方向说成没有业务价值，也不要要求学员猜老师想选什么。
【收束】讨论出现几种不同机会即可继续，不为凑时长重复发问。接下来用一通电话，体验信息从沟通进入后续工作的过程。''')
    return s

def slide_05():
    s=dk.add_slide(prs); title(s,5,'体验一次实际工作','听完这通电话，让同事能接着处理','请独立整理一份交接记录，格式由你决定。')
    rect(s,.5,2.15,3.35,2.48,INK)
    tx(s,.74,2.45,2.9,.35,'P01 · 售后通话',19,c=BG,bold=True)
    tx(s,.74,3.02,2.9,.58,'先听，再整理。',20,c=BG)
    play=tx(s,.74,3.97,2.8,.35,'▶  播放 P01 录音',15,c='#FFFFFF',bold=True)
    play.click_action.hyperlink.address='音频/P01.wav'
    # Open paper deliberately has no suggested schema or sample answer.
    rect(s,4.25,2.15,5.25,2.48,WHITE,line=LINE)
    tx(s,4.57,2.42,4.6,.35,'如果交给另一位同事……',17,bold=True)
    tx(s,4.57,3.04,4.6,1.15,'他能理解情况吗？\n能继续处理吗？\n哪些地方还需要确认？',17,c=MUTE)
    note(s,'''【播放】点击本页“播放 P01 录音”。该入口打开同目录“音频/P01.wav”；若演示软件拦截链接，直接打开这个 WAV。课前检查扬声器和音量。音频为双角色 AI 合成的教学材料，不是真实客户电话。
【任务】请每个人独立听并整理记录，格式不限。先不给字段模板，不展示参考转写或参考工单。目标是让另一位没有听过电话的同事能够继续处理。可以按需要重听，不必规定固定练习时长。
【交流】请两位同学展示记录，比较能否支持交接。追问某条信息来自哪句话、哪些是原话、哪些是自己的理解、哪些仍然不确定。不要在投屏上逐条公布标准答案。
【业务追问】同一句“客户希望……”与“已经完成……”在接手人看来有何差别？录音没提到的事，你会怎样保留？这些问题用来检验记录，不给学生指定最终字段。
【过渡】记录和交接只是刚才机会清单中的一项。我们接下来把几个机会放在同样的条件下比较。''')
    return s

def slide_06():
    s=dk.add_slide(prs); title(s,6,'比较候选机会','有价值，还要能落地、能验证','把刚才提出的机会放在一起比较，结论需要理由。')
    rows=[['判断角度','需要回答的问题'],['业务价值','具体帮谁减轻哪项负担？'],['材料与条件','输入、规则和必要接口是否具备？'],['首版可行性','能否先完成一段完整工作？'],['效果验证','怎样检查正确性和实际用时？'],['错误处理','不确定或出错后，谁来接手？']]
    dk.table(s,.5,2.02,9,rows,col_w=[2,7],size=16,row_h=.46,head_c=INK,body_c=INK,rule_c=LINE,hi_fill=PALE,hi_c=TEAL)
    note(s,'''【比较】选取前面提出的两三个候选，按照这五个角度讨论，不凭感觉宣布谁最好，也不编造评分或 ROI。真实业务价值需要访谈和基线数据，本次可以先写出待验证假设。
【追问】如果一个方向需要订单、物流或退款后台，现有材料是否足够？如果只做出一段好看的生成文字，接手人能否完成工作？若模型偶尔编造，如何识别、修正和接手？如果声称提效，要把核对和修改的时间算进去。
【选择说明】本次练习的选择是课程范围取舍。业务中仍可能有其他更值得做的机会；我们只是要选择一个有明确使用者、输入可准备、能做出闭环且可以验收的项目。
【过渡】现在由老师宣布课程统一大作业，说明为什么选择这一段工作，而不是等待学员猜中答案。''')
    return s

def slide_07():
    s=dk.add_slide(prs); title(s,7,'确定本次项目','本次聚焦：通话后的整理与交接','统一大作业｜客服通话转工单助手')
    # Chosen segment takes most of the process width; labels state scope explicitly.
    rect(s,.5,2.15,1.65,1.25,PALE)
    tx(s,.65,2.42,1.35,.62,'通话结束\n已有录音',16,bold=True,align=PP_ALIGN.CENTER)
    rect(s,2.65,2.02,4.9,1.52,INK)
    tx(s,2.85,2.15,4.5,.25,'本次产品帮助完成',11,c='#C7D9CE',bold=True)
    tx(s,2.85,2.64,4.5,.55,'整理  →  核对  →  交接',23,c=BG,bold=True,align=PP_ALIGN.CENTER)
    rect(s,8.05,2.15,1.45,1.25,PALE)
    tx(s,8.17,2.42,1.21,.62,'人工继续\n业务处理',16,bold=True,align=PP_ALIGN.CENTER)
    dk.connect_boxes(s,(.5,2.15,1.65,1.25),(2.65,2.02,4.9,1.52),color=TEAL,width=1.5,gap=.05)
    dk.connect_boxes(s,(2.65,2.02,4.9,1.52),(8.05,2.15,1.45,1.25),color=TEAL,width=1.5,gap=.05)
    tx(s,.58,3.99,8.9,.8,'选择理由：使用者明确、材料可准备、结果可检验。\n需要保留人工核对与后续处理。',17,c=MUTE)
    note(s,'''【正式宣布】本次统一大作业是“客服通话转工单助手”。我们选择通话结束以后，把沟通中的信息整理成可核对、可交接的工作记录。选择这一段，是因为使用者较明确，可以提供录音和业务规则，错误可以对照原始材料检查，并能通过人工核对完成后续交接。
【保持开放】这不意味着其他机会没有价值。后续工作中仍要通过真实调研排序；本次统一范围有利于大家使用同一套材料和验收条件。
【说明边界】AI 先产生供人工核对的内容，生成完成不等于问题解决。学员需要考虑内容依据、不确定信息、修改与确认。这里的图是业务范围，不是指定的工作流节点，字段、页面、模型和提示词都由项目组提出并验证。
【技术安排】沿用课程已有工具：扣子承担 AI 能力编排，可用 Codex 辅助开发本地页面和后端，并在本地保存记录。课堂不演示标准节点和提示词。使用额度和实际运行情况由各组检查和记录。
【过渡】接下来说明共同的交付要求和验收方式。''')
    return s

def slide_workbench():
    s=dk.add_slide(prs)
    tx(s,.5,.23,9,.45,'工单生成后，还要持续跟进',20,bold=True)
    dk.picture(s,str(ROOT/'assets'/'sourced'/'智齿工单处理工作台.png'),.2,.78,9.6,4.22,fit='contain',alt='智齿官方文档的工单处理工作台，展示处理时限、回复记录、工单属性与客户资料。')
    rule(s,.5,5.15,9)
    source=tx(s,.5,5.3,8.5,.2,'界面来源：智齿科技官方帮助中心 · SLA 使用指南（点击查看）',8,c=MUTE)
    source.click_action.hyperlink.address='https://help.zhichi.com/pages/c11783/'
    tx(s,9.05,5.23,.45,.25,'08',10,c=TEAL,align=PP_ALIGN.RIGHT)
    note(s,'''【位置】在确定本次项目范围之后展示本页，再进入统一大作业要求。前面的发散讨论和录音练习已经完成，本页用于理解工作记录进入实际业务后的用途。
【讲解】这张图来自智齿科技官方帮助文档，是现有工单产品的公开示例界面。页面同时显示处理时限、回复与操作记录、工单属性和客户资料。它能说明：生成一份记录以后，还需要有人接手、跟进、补充信息和更新状态。
【引导】请看中间的状态和受理信息，再看左侧的回复记录。接手同事如果只拿到一段流畅总结，是否足以继续处理？可以请学员指出他需要从记录中确认的业务事实，但不给固定字段模板。
【边界】这是外部成熟产品的场景参考。本次作业继续以自己的用户任务和首版范围为准，不要求复刻截图的功能、字段或布局。图中的SLA数值是文档示例，不是本次模拟平台的规则或真实业务指标。不要据此新增作业要求，也不把截图里的示例内容作为P01答案。
【来源】https://help.zhichi.com/pages/c11783/ ，原图 https://help.zhichi.com/images/gongdan/gongdan_28/gongdan_28_10.png ，查阅于2026年11月29日。
【过渡】看过真实系统之后，回到本次练习：首版产品需要交付到什么程度，我们怎样验证它能用。''')
    return s

def slide_08():
    s=dk.add_slide(prs); title(s,8,'统一大作业','交付一个本地能实际使用的产品','现场用未见过的录音检查，并解释你的判断依据。')
    cols=dk.columns(3,slide=s,top=2.1,bottom=.83,margin=.5,gap=.35)
    blocks=[('data','材料','8 段公开录音\n模拟售后业务规则','另有 4 段验收录音'),('shield','产品','录音进入 → 整理核对\n人工修改、确认','保存后能够再次查询'),('search','交付','启动与配置说明\n测试、修改及项目说明','3–5 分钟演示＋现场抽查')]
    for (x,y,w,h),(key,head,body,foot) in zip(cols,blocks):
        dk.icon(s,str(ICONS[key]),x,y,.4,alt=ICON_TOKENS[key]); tx(s,x+.6,y+.02,w-.6,.42,head,19,bold=True)
        rule(s,x,y+.65,w)
        tx(s,x,y+.94,w,1.07,body,15)
        tx(s,x,y+2.18,w,.74,foot,14,c=TEAL,bold=True)
    note(s,'''【材料】发放 P01—P08 共八段公开练习录音、模拟业务处理规则和任务书。验收另有四段未公开录音，依据相同规则评价。首发材料应使用“学员首发材料包_无参考答案.zip”，不要发教师参考、隐藏录音、节点手册或带参考工单的旧公开包。
【产品】最终应能够接收录音，呈现整理结果和可核对依据，允许人工修正、确认、保存，重新进入后仍能查询。未提供、未听清和不能确认的信息保留待核实；客户诉求、客服承诺和实际处理结果要区分。没有真实订单、物流、图片核验或退款接口，不能声称完成过这些查询或操作；不执行真实退款、赔付、换货或联系客户。
【交付】提交可启动的本地产品、可复现的 AI 能力配置说明、必要的示例、实际测试与修改记录，以及一至两页范围和关键取舍说明。演示三至五分钟，包含正常处理和一个错误或不确定案例。分组时每个人都须能解释自己的贡献。
【验收】现场输入新录音，检查依据，发现问题后修改、确认并保存，再次查询。检查事实、最终诉求、承诺、缺失项和错误处理；提效时间须包含核对与修改。不同字段、页面和实现方案都可以获得同等评价。
【提醒】合成清晰普通话只能支持本次教学样本验证，不能据此宣称真实业务准确率或 ROI。完整评分以任务书为准。旧任务书第七节的“本次课结束前提交”按今晚统一公告调整，允许课后完成；发放时须明确说明这一条。''')
    return s

def slide_09():
    s=dk.add_slide(prs); title(s,9,'个人独立项目','把目标岗位的 JD 整理成可比较的依据','岗位 JD 整理与分析工具｜自主设计、自主实现')
    dk.flow_chain(s,.55,2.14,8.9,.83,['整理信息','比较岗位','归纳要求'],accent=TEAL,gap=.35)
    tx(s,.62,3.36,8.7,.55,'收集 8–12 条相关 JD 并保留原文、来源和日期。',18,bold=True)
    tx(s,.62,4.16,8.7,.65,'分析能追溯原文，结论限定于样本。\n先收集材料，统一项目首版评审后推进实现。',16,c=MUTE)
    note(s,'''【目的】个人项目用来检验大家能否把已有方法迁移到自己的学习和求职任务。岗位 JD 整理与分析工具不安排标准搭建讲解，用户任务、范围、信息结构、提示词和验证由个人独立决定。允许使用 AI、官方文档和已有的通用技术底座。
【材料】收集八至十二条与目标岗位方向有关的 JD，记录来源、收集日期并保留原文。手工粘贴或文件导入都可以，不要求自动抓取。样本应覆盖职位名相似但职责不同、信息不完整、重复或近似重复等情况。
【核心】能整理 JD，选择至少两个岗位进行对比，并归纳这批样本的能力要求。区分职责、必需条件与加分项；保留能力程度和条件，例如“了解原理”和“独立负责落地”不能直接合并。未说明的信息不补全，比较和统计能回到原文，说明去重口径。结论只适用于本批样本。
【交付与验收】本地产品、材料和来源、一页说明、测试修改记录、三至五分钟演示。现场加入一条新 JD，检查分析依据并完成必要修正、保存和再次查询。
【节奏】现在先确定方向和收集材料；统一大作业首版评审后正式推进个人工具，具体日期统一公告。简历匹配、自动投递、简历生成可作为后续扩展。''')
    return s

def slide_10():
    s=dk.add_slide(prs); dk.slide_background(s,INK); title(s,10,'启动项目','先把第一步，变成可验证的行动',dark=True)
    data=[('01','明确工作','帮谁完成什么？首版到哪里？'),('02','提出方案','为什么可行？最担心什么？'),('03','安排验证','先拿什么材料试？谁负责？')]
    action_top,action_bottom=1.92,4.41
    action_pitch=(action_bottom-action_top)/len(data)
    for i,(num,head,body) in enumerate(data):
        y=action_top+i*action_pitch
        tx(s,.6,y,.6,.45,num,19,c='#C7D9CE',bold=True)
        tx(s,1.45,y,2.05,.43,head,21,c=BG,bold=True)
        tx(s,3.9,y+.05,5.5,.49,body,17,c=BG)
        if i<2: rule(s,1.45,y+.63,7.9,c='#8CA79B')
    tx(s,.5,4.67,9,.27,'提交简短启动记录；具体日期以统一公告为准。',12,c='#C7D9CE')
    note(s,'''【启动记录】请每组形成简短记录，能回答：帮助谁完成什么工作；首版准备做到哪里；提出什么方案、为什么可行；哪些事实待确认、最担心哪一环；第一步如何验证；每个人负责什么。控制在两页以内即可，不要求套固定模板。
【课堂安排】收集业务理解与作业要求的问题即可结束。允许课后完成启动记录，不要求为了凑时长现场搭建，不把大家拖进节点配置讲解。如果同学询问具体实现，先请他们提出候选和取舍，再给予有针对性的反馈。
【下一检查点】展示核心流程或真实验证尝试，至少带来一组实际输入输出和错误记录。跑不通也要如实说明试过什么、观察到什么、阻塞在哪里及下一步。正式终验、个人项目和启动记录的具体日期由课程统一公告，不在这里临时虚构。
【规则答复】影响全班的业务规则澄清统一同步。技术配置问题先查官方文档；业务含义不清要记录并向业务负责人澄清。
【结束】请大家带着自己的方案开始，评价会看实际可用性、依据和验证，也会追问个人判断。''')
    return s

BUILDERS=[slide_01,slide_02,slide_03,slide_04,slide_05,slide_06,slide_07,slide_workbench,slide_08,slide_09,slide_10]
selected=os.environ.get('DECK_ANCHORS')
for i,fn in enumerate(BUILDERS,1):
    if selected and str(i) not in selected.split(','): continue
    fn()
prs.core_properties.title='电商售后业务提效与实战项目发布'
prs.core_properties.subject='先发散业务机会，再收敛至通话转工单项目'
prs.core_properties.author='AI 产品经理课程'
# A single type scale also governs native component labels and table runs.
for slide in prs.slides:
    for shape in slide.shapes:
        if not shape.has_text_frame: continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.size and 12 <= run.font.size.pt < 19:
                    run.font.size=Pt(16)
dk.lint_layout(prs,strict=True)
prs.save(str(OUT))
audio=ROOT/'音频'; audio.mkdir(exist_ok=True)
src=ROOT.parent/'03_自然语音正式材料包_v1.1'/'学员公开包'/'录音'/'P01.wav'
shutil.copy2(src,audio/'P01.wav')
(ROOT/'教师授课备注.txt').write_text('\n\n'.join(f'第{i}页\n{s.notes_slide.notes_text_frame.text}' for i,s in enumerate(prs.slides,1)),encoding='utf-8')
print(OUT)
