"""独立实战启动课讲义。使用工作区运行时的python-docx构建并渲染验收。"""
from pathlib import Path
import csv, hashlib, json, shutil, wave, zipfile
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parent.parent
PROJECT=ROOT.parent
DATE='2026年11月29日'

def p(text):return ('p',text)
def h(text):return ('h',text)
def s(text):return ('s',text)
def q(text):return ('q',text)
def t(headers,rows,widths):return ('t',headers,rows,widths)

TEACHER=[
[
h('一 课程定位与教学边界'),
p('本次课启动两个项目。统一大作业是客服通话转工单助手，允许分组完成；个人小项目是岗位JD整理与分析工具，由学员独立完成。今天发布业务委托与验收要求，安排需求澄清和独立开工，不展示标准工作流、提示词、JSON字段或页面方案。'),
p('按180分钟安排，其中包含两次各10分钟休息。教师主要扮演客服业务负责人和项目评审人。学员应带着自己提出的方案、待确认问题和下一步计划离开课堂。'),
s('本次课结束时收什么'),
p('每组交一份不超过两页的启动记录，说明业务问题、首版范围、不做事项、待确认问题、分工、下一步和如何检验。每人保留一份听P01后自行整理的工作记录；如已进行实现或测试，附实际结果，如尚未跑通，则如实记录尝试与阻塞。'),
s('教师可以提供什么'),
p('提供现有人工工作方式、录音、售后规则、资源约束和验收要求。说明接手人需要理解发生了什么、客户想要什么、客服已经做了或承诺了什么、还有什么待处理。学员自己决定怎样表达这些信息。'),
s('哪些资料暂时不发'),
p('只发本目录新生成的首发材料包。此前自然语音材料包含P01和P05参考工单，扣子手册含节点配置、提示词和代码，均留作教师备课或后续讲评；隐藏录音、参考转写、完整答案和构建源文件也不进入学员开发目录。'),
p('学员可以使用AI工具、官方文档和公开资料，但必须核对结果，保留实质性修改和验证记录。共同环境问题统一说明；具体业务方案由学员自己提出。')
],
[
h('二 180分钟课堂安排'),
t(['时间 分钟','安排','本环节产出'],[
('0至10','说明独立实战要求和两个项目的关系','知道任务与评价方式'),
('10至25','以业务负责人身份发布统一项目','记录目标与约束'),
('25至40','播放P01并独立整理工作记录','每人一份人工记录'),
('40至55','接受业务提问并公开澄清','形成问题及答复清单'),
('55至65','休息',''),
('65至110','小组独立分析并提出首版方案','范围与方案草稿'),
('110至120','休息',''),
('120至155','独立验证可行性或开始实现','实际尝试与问题记录'),
('155至165','发布个人JD项目任务书','明确个人选题和材料准备'),
('165至180','抽查启动记录并确认检查点','提交记录并确定下一步')
],[1.05,2.8,2.85]),
p('教师应把独立工作时间留给学员。问题较少时提前进入开工，不为凑满时间补讲技术方案。若业务答疑超时，把未答问题记录后统一补充；影响所有组的规则答复同步给全班。'),
s('开课前十分钟检查'),
p('准备可播放的P01录音和一段备用录音；核对首发ZIP只含P01至P08、任务书和业务规则。确认学员能打开音频、使用自己的扣子与AI编程工具。当前没有已在授课账号验证的完整应用，不把教师参考工单当作系统实跑结果。'),
p('本次课明确首版检查课与统一验收日期，并在课程群统一公告；个人项目在统一项目首版评审后正式推进。日期尚未确定时先公告确定时间的方式，不临时给不同组不同期限。')
],
[
h('三 项目发布话术'),
s('开场可以这样讲'),
q('“从今天开始，你们作为项目组接一项业务委托。我会提供业务材料、解释规则，并在最后验收。产品怎么设计、AI用在哪里、怎样验证，由你们自己决定。我们会看实际运行和修改记录，也会随机请每个人解释自己的判断。”'),
s('切换为客服业务负责人'),
q('“简木生活是一家教学模拟的家居日用品电商平台。客服接完售后电话，需要整理工作记录，再交给其他同事处理。现在容易漏掉客户最后的诉求，也会把客服说的申请、核查，写成已经同意退款。接手的人常常需要重新听录音、再问一遍。”'),
q('“我们希望你们做一个通话转工单助手。录音处理后，客服能核对和修正，再确认提交；接手的人能知道事实、诉求、已处理情况和下一步。效果要通过样本和实际操作证明，不能只展示一份写得很顺的摘要。”'),
s('讲清约束但不指定实现'),
p('音频、订单和售后规则均为教学模拟。先处理这批售后录音，支持一个核心流程即可；不要求接听实时电话。没有真实订单、物流、图片核验、退款或历史客服接口，不能声称已经完成这些核验或操作。录音保留可听，工单可人工纠错，并能保存、重新查到。'),
p('沿用课程已有的扣子和AI辅助编码工具，在本地完成可运行产品。具体模型、节点数量、提示词、字段结构和页面由各组自定，并说明理由。允许复用通用工程能力，但不能把标准答案或隐藏样本当开发输入。'),
s('让学员先提出问题'),
q('“先别急着搭。请列出你们最想向业务负责人确认的五个问题，区分哪些已有材料能回答，哪些确实需要我补充。不能确认的内容也要记录下来，不要悄悄做成产品里的事实。”'),
p('收到问题后，先追问它影响哪个业务决定或设计选择。对实现方法的问题，可以请学员给出候选方案与验证办法；不立即公布教师方案。')
],
[
h('四 人工体验与业务答疑'),
s('P01人工体验的组织方式'),
p('播放P01，时长约1分43秒，必要时允许重听。每人先独立整理一份“交给下一位同事能接着处理”的工作记录，格式自定。先不展示标准工单和字段清单，也不在播放前指出本例考点。'),
p('请两位学员读自己的记录，让其他人说：如果只拿到这份记录，能否继续处理；哪里需要回听或追问。讨论聚焦可核对的事实，不把“有没有写成老师的字段名”作为判断标准。'),
q('“请你指一下这句结论来自录音的哪一段。它是客户的要求、客服的计划，还是已经发生的结果？如果你不确定，准备怎样留给接手人判断？”'),
s('可以直接回答的业务问题'),
p('是否自动执行售后：本次只辅助整理、确认和跟进工单，不执行真实退款、赔偿或换货。是否一定要订单号：处理动作依赖订单时需要补充，已解决的纯使用咨询按规则处理。缺资料怎么办：保留未知与待补事项，不能自行猜测。多问题怎么办：接手人需要看到相关事项及责任，不强制学员使用某一种页面或字段拆法。'),
p('是否要求整批全自动：先把一通录音处理完整，再决定如何扩展；一通电话没有解决的问题不能因为系统生成完成就视为结案。规则中没有的条件：列为待确认，不引入自己知道的真实平台政策。'),
s('避免把答疑变成技术教学'),
t(['学员提问','教师回应'],[
('应该选哪个识别模型','先提出候选，说明你要核对哪些识别错误、时延和费用。'),
('需要几个模型节点','先说明每一步承担什么任务、失败怎样定位，再决定拆分。'),
('能给一份提示词吗','你先依据业务要求写一版，保留输入输出和错误，再讨论它哪里不满足要求。'),
('我们打不开工具或没有额度','可以协助排查环境；共同问题向全班同步，不替组内编写业务方案。')
],[2.05,4.65])
],
[
h('五 独立开工与个人项目发布'),
s('65至110分钟的观察重点'),
p('学员自己理解材料、提出范围与方案。教师巡视时问三个具体问题：首版给谁用、要完成哪一笔工作；哪些信息由AI产生、哪些必须核实；准备拿什么材料证明它可用。让他们先回答，必要时返回业务规则，不直接画出标准流程。'),
p('提醒学员记录不做事项和待确认事项。范围过大时，追问最先交付哪一段、这一段怎样独立验收；不要直接替他们删功能。分组建议沿用已有安排，尚未分组时可按3至4人组织，并保留每个人的决策和测试贡献。'),
s('120至155分钟的工作方式'),
p('各组选择验证最不确定的一环，可以试模型、处理一个样本、画关键操作界面或实现一个最小切片。记录真实尝试，不要求所有组同时走到同一技术步骤。教师帮助澄清业务和排除环境障碍，不现场代搭全链路。'),
q('“这次结果证明了什么，还没有证明什么？如果换一份录音，你最担心哪一项失效？请把这个判断和下一次验证写下来。”'),
s('个人JD项目的发布话术'),
q('“另一个任务由每个人独立完成：岗位JD整理与分析工具。用户就是准备求职的你。请收集目标方向的8至12条JD，做出能够整理信息、对比岗位并追溯分析依据的工具。这里不讲标准搭法，你需要自己决定范围、实现和测试。”'),
p('个人项目今晚先领取任务并开始收集材料；统一项目首版评审后再正式推进，不要求两项同时交完整成品。发布时只讲任务书、材料要求和验收标准，不用简历匹配、自动投递等扩展功能扩大首版范围。'),
p('告诉学员：可以使用AI、查文档和复用通用技术底座，但必须说明哪些由AI生成，自己做了什么选择、改了什么、怎样验证。最终会给一条未见过的JD现场加入并分析。')
],
[
h('六 结束检查与后续评审'),
s('最后十五分钟收什么'),
p('每组交启动记录，说明用户与问题、范围、不做事项、方案依据、待确认问题、验证计划、分工和下一步。每人交人工记录；实现进展与阻塞如实附上，今天不收全套PRD或演示稿。'),
p('抽查两组，各用两分钟说明范围和最大风险。追问依据与下次验证，不公布唯一产品结构；各组对同一规则理解不同，统一澄清并记录。'),
s('里程碑按阶段推进'),
t(['阶段','检查内容'],[
('本次课结束','启动记录、个人人工记录、分工与下一步'),
('下次项目检查课前','可演示的核心流程或真实尝试，至少一组输入输出及错误记录'),
('统一项目最终验收','新录音现场运行，人工修正、确认、保存和重新查询；随机个人答辩'),
('统一项目首版评审后','正式推进个人JD项目；具体截止时间由课程统一公告')
],[2.0,4.7]),
s('统一项目建议评分'),
t(['维度','分值','重点'],[
('问题与范围','15','业务目标清楚，首版范围有理由'),
('输出准确性','25','事实、最终诉求、承诺及缺失信息正确'),
('实际可用性','20','人工复核、确认、保存与重新查询可完成'),
('依据与异常','15','结果可追溯，听不清或失败时不编造'),
('测试与修改','15','有实际测试、错误归因与修改回归'),
('个人理解与贡献','10','随机答辩及可说明的个人贡献')
],[1.65,.6,4.45]),
p('无依据批准退款、伪造到账、把未解决事项结案或编造关键标识，先判该样本不合格，要求修复并回归。允许不同方案达到同一业务要求，不按是否复制教师实现评分。收集共性错误，放到后续讲评时集中分析。')
]
]

STUDENT=[
[
h('一 项目委托'),
p('简木生活是一家教学模拟的家居日用品电商平台。售后客服接听电话后，要把沟通情况整理成工作记录，再交给其他同事处理。当前记录容易漏掉最终诉求、混淆申请与批准，接手人还要反复听录音或追问。'),
p('请开发一个客服通话转工单助手，帮助客服整理录音中的信息，核对和修正后确认提交。接手人应能理解发生了什么、客户想要什么、客服已经做了或承诺了什么、还有哪些事项需要处理。产品在本地能够实际运行。'),
h('二 你将获得的材料'),
p('8段公开练习录音P01至P08、简木生活模拟售后业务规则v1.0，以及本任务书。录音、订单、人物、商品与政策均为教学模拟，音频为双角色AI合成。正式验收另有4段未公开录音，依据相同规则评价。首发材料不含参考转写、参考工单、标准流程或实现代码。'),
h('三 业务约束'),
p('先完成单通录音的核心工作。没有真实订单、物流、图片核验、退款流水或历史客服接口，不能声称已完成这些查询或操作。不执行真实退款、赔偿、换货、派单或联系客户。未听清、未提供或不能确认的信息应保留待核实。'),
p('所有生成内容供客服核对。人工确认前保留草稿状态；需要继续处理的事项不能因生成完成而视为已解决。保留原始材料，允许修改，并能保存、重新查询处理记录。'),
p('使用课程已有的扣子和AI辅助编码工具完成产品，模型、节点编排、提示词、字段、界面与测试方案由项目组提出并验证。遇到规则未说明的情况，记录问题并向业务负责人澄清。')
],
[
h('四 交付要求'),
p('最终提交一个可按说明启动的本地产品、一套可复现的AI能力配置说明、必要的示例材料、测试和修改记录。用一至两页说明目标用户、首版范围、关键取舍以及已实现与尚未实现的能力。'),
p('产品应能接收录音，呈现整理结果和可核对依据，支持人工修正、确认、保存，并在重新进入后查到记录。界面、信息结构和具体技术方案由你们设计。'),
p('提交一段3至5分钟演示，覆盖正常处理和一个存在不确定性或错误的案例；最终仍会现场抽查新录音。分组完成时，每个人须能解释自己的贡献和关键判断。'),
h('五 验收方式'),
p('现场运行一段未见过的录音，说明输出依据；发现错误后完成修正，确认并保存，再重新查询。评审会追问关键取舍、错误原因和未覆盖的条件。文字表达可以不同，业务事实和责任不能被改写。'),
t(['维度','分值','检查重点'],[
('问题与范围','15','用户和目标明确，范围有依据'),
('输出准确性','25','事实、最终诉求、承诺、缺失项'),
('实际可用性','20','人工复核、确认、保存和查询'),
('依据与异常','15','可追溯，失败或不确定时不编造'),
('测试与修改','15','实际样本、错误分析、修改回归'),
('个人理解与贡献','10','随机答辩与个人记录')
],[1.7,.6,4.4]),
p('无依据批准退款、伪造到账、把未解决事项结案或编造关键标识，会使相应样本不合格，需要修复并回归。不同产品方案可以获得同等评价。'),
h('六 工具与协作'),
p('可以使用AI和公开资料，也可以复用通用工程能力。应记录关键决策、实质性修改与验证，不能用参考答案冒充实际识别或生成结果。不要把教师答案、隐藏验收资料放入项目或知识库。')
],
[
h('七 本次课结束前的提交'),
p('每组提交不超过两页的启动记录，内容自行组织，但要能回答下面的问题。每个人另交听P01后自行整理的工作记录，格式不限。'),
s('请在启动记录中说明'),
p('你们要帮助谁完成哪项工作，当前最重要的问题是什么；首版准备做到哪里，哪些事情暂时不做；提出了什么方案，为什么认为它可行；哪些事实仍待确认，最担心哪一环；下一步准备怎样验证；每个人负责什么。'),
p('若已实现或试跑，附实际输入输出和问题。若未跑通，记录试了什么、观察到什么、目前阻塞在哪里以及下一步。进度可以不同，但记录必须真实。'),
h('八 后续检查点'),
p('下一次项目检查课前，展示核心流程或真实验证尝试，至少提供一组实际输入输出与错误记录。统一项目终验与个人项目截止时间以本次课课程公告为准。'),
p('提问时说明问题涉及哪个业务判断，先检查现有材料。影响全班的规则答复会统一同步，不通过私下获得不同版本的业务条件。'),
h('九 材料使用说明'),
p('音频统一为24kHz、16位、单声道WAV，每段约1至2分钟。接入识别服务前需核对格式、大小、额度和费用。教学合成音频未覆盖复杂口音、电话噪声和重叠语音，不能据此宣称真实业务准确率或投资回报。'),
p('业务规则是本练习的唯一政策依据，不自动套用你了解的真实电商平台期限和赔付规则。所有模拟数据仅用于课程练习。')
]
]

JD=[
[
h('一 项目目标'),
p('请独立开发一个岗位JD整理与分析工具，帮助你研究自己的求职方向。岗位信息分散、表述不一致，用户需要看清各岗位分别要求什么、有哪些共同点和差异，以及分析依据来自哪里。'),
p('这个项目不安排标准搭建讲解。你需要自己定义用户任务、首版范围、产品流程和验证办法。可复用课堂学过的通用技术底座，但业务要求、提示词、信息结构与测试由你独立完成。'),
h('二 材料准备'),
p('收集8至12条与目标方向相关的JD，记录来源和收集日期，保留原始内容。允许手工粘贴或通过文件导入，不把自动抓取作为完成门槛。至少覆盖职位名相似但职责不同、信息不完整、重复或近似重复三类情况。'),
h('三 首版核心能力'),
s('整理岗位信息'),
p('把多条JD整理为可查看、可修改的信息。保留公司、职位、地点、经验、职责、任职要求等内容及原文；未说明的信息不补全。区分工作职责、必需条件和加分项。'),
s('比较岗位要求'),
p('用户选择至少两个岗位后，能查看共同要求、不同要求和需要进一步确认的信息。保留能力程度和语境，例如“了解RAG原理”与“独立负责RAG落地”不能简单视作同一种要求。'),
s('归纳样本中的能力要求'),
p('归纳本批JD的主要能力要求，并能追溯涉及哪些岗位和原话。统计须说明去重和口径，结论只适用于本次样本，不作为整个招聘市场的结论。')
],
[
h('四 交付与范围'),
p('提交本地可运行产品、JD材料与来源记录、一页项目说明、实际测试和修改记录，以及3至5分钟演示。首版聚焦JD整理、岗位对比和要求归纳，简历匹配、自动投递和简历生成可留作扩展。'),
p('项目说明应写清目标用户、解决的问题、首版边界、AI与程序各自承担什么，以及仍未验证的假设。不能只替换统一大作业的名称和颜色，应重新定义业务输出、规则与验收。'),
h('五 独立完成与验收'),
p('可以使用AI、官方文档和公开资料，但要保留关键决策与验证记录。最终现场加入一条未见过的JD，展示整理、对比或归纳结果，检查依据，并完成必要修正和保存。'),
t(['检查维度','合格表现'],[
('信息整理','关键内容准确，未说明不补全'),
('要求理解','职责、必需与加分项区分，保留程度与条件'),
('分析依据','对比、归纳与统计可追溯到原始JD'),
('产品使用','新增JD、纠错、保存及再次查询可完成'),
('个人判断','解释一个错误、一个取舍和一次修改')
],[1.45,5.25]),
h('六 推进安排'),
p('本次课领取任务后，先确定目标岗位方向并收集材料；统一大作业首版评审后正式推进个人工具。具体提交日期以课程统一公告为准，两项不要求同一时间交完整成品。'),
p('先形成自己的问题和首版范围，再尝试实现；保留真实失败和修改记录，不把AI生成的一次成功截图当作完整验证。')
]
]

def font(run,size=None,bold=None):
    run.font.name='Arial'
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'Songti SC')
    run.font.color.rgb=RGBColor(0,0,0)
    if size:run.font.size=Pt(size)
    if bold is not None:run.bold=bold

def document(title,subtitle):
    d=Document();sec=d.sections[0]
    # 清理默认模板的标题横线、主题字体和主题色，保证中文和标题可预测。
    for style in d.styles:
        for border in list(style._element.iter(qn('w:pBdr'))):
            border.getparent().remove(border)
        for rf in style._element.iter(qn('w:rFonts')):
            for attr in ('asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme'):
                rf.attrib.pop(qn('w:'+attr),None)
            rf.set(qn('w:eastAsia'),'Songti SC')
        for color in style._element.iter(qn('w:color')):
            for key in list(color.attrib):
                if key!=qn('w:val'):color.attrib.pop(key,None)
            color.set(qn('w:val'),'000000')
    sec.page_width=Inches(8.5);sec.page_height=Inches(11)
    sec.top_margin=Inches(.7);sec.bottom_margin=Inches(.65)
    sec.left_margin=Inches(.85);sec.right_margin=Inches(.85)
    sec.header_distance=Inches(.28);sec.footer_distance=Inches(.28)
    normal=d.styles['Normal'];normal.font.name='Arial';normal.font.size=Pt(11)
    normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'Songti SC')
    normal.font.color.rgb=RGBColor(0,0,0)
    normal.paragraph_format.line_spacing=1.22
    normal.paragraph_format.space_after=Pt(7)
    for name,size in [('Title',21),('Subtitle',10),('Heading 1',15),('Heading 2',12)]:
        st=d.styles[name];st.font.name='Arial';st.font.size=Pt(size);st.font.color.rgb=RGBColor(0,0,0)
        st._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'Songti SC')
        st.paragraph_format.space_before=Pt(10 if name=='Heading 1' else 7)
        st.paragraph_format.space_after=Pt(6)
        if name.startswith('Heading'):st.paragraph_format.keep_with_next=True
    p0=d.add_paragraph(title,'Title');p0.paragraph_format.space_after=Pt(7)
    d.add_paragraph(subtitle,'Subtitle')
    hp=sec.header.paragraphs[0];hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    font(hp.add_run('AI产品经理课程  独立实战'),9)
    fp=sec.footer.paragraphs[0];fp.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    font(fp.add_run('第 '),9)
    field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');fp._p.append(field)
    font(fp.add_run(' 页'),9)
    d.core_properties.title=title;d.core_properties.author='AI课程教学组'
    return d

def add_table(d,headers,rows,widths):
    tb=d.add_table(rows=1,cols=len(headers));tb.alignment=WD_TABLE_ALIGNMENT.CENTER;tb.autofit=False
    for col,width in zip(tb.columns,widths):col.width=Inches(width)
    for i,text in enumerate(headers):tb.rows[0].cells[i].text=text
    for row in rows:
        cells=tb.add_row().cells
        for i,text in enumerate(row):cells[i].text=text
    for ri,row in enumerate(tb.rows):
        pr=row._tr.get_or_add_trPr();cant=OxmlElement('w:cantSplit');pr.append(cant)
        if ri==0:
            repeat=OxmlElement('w:tblHeader');pr.append(repeat)
        for ci,cell in enumerate(row.cells):
            cell.width=Inches(widths[ci]);cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cp=cell._tc.get_or_add_tcPr()
            margins=OxmlElement('w:tcMar')
            for side in ('top','left','bottom','right'):
                e=OxmlElement('w:'+side);e.set(qn('w:w'),'85');e.set(qn('w:type'),'dxa');margins.append(e)
            cp.append(margins)
            borders=OxmlElement('w:tcBorders')
            for side in ('top','left','bottom','right'):
                e=OxmlElement('w:'+side);e.set(qn('w:val'),'single');e.set(qn('w:sz'),'4');e.set(qn('w:color'),'D9D9D9');borders.append(e)
            cp.append(borders)
            if ri==0:
                sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'E8EDF2');cp.append(sh)
            for para in cell.paragraphs:
                para.paragraph_format.line_spacing=1.12;para.paragraph_format.space_after=Pt(0)
                if ci==0 or (len(headers)==3 and ci==1 and widths[ci]<1):para.alignment=WD_ALIGN_PARAGRAPH.CENTER
                for r in para.runs:font(r,10,ri==0)
    d.add_paragraph().paragraph_format.space_after=Pt(0)

def build(name,title,subtitle,pages):
    d=document(title,subtitle);plain=[title,subtitle,'']
    for i,blocks in enumerate(pages):
        if i:d.add_page_break()
        for b in blocks:
            if b[0]=='h':d.add_paragraph(b[1],'Heading 1');plain.extend(['',b[1]])
            elif b[0]=='s':d.add_paragraph(b[1],'Heading 2');plain.extend(['',b[1]])
            elif b[0]=='t':
                add_table(d,b[1],b[2],b[3]);plain.append(' | '.join(b[1]));plain.extend(' | '.join(x) for x in b[2])
            else:
                para=d.add_paragraph(b[1]);plain.append(b[1])
                if b[0]=='q':
                    para.paragraph_format.left_indent=Inches(.13);para.paragraph_format.right_indent=Inches(.08)
                for r in para.runs:font(r)
    d.save(ROOT/(name+'.docx'))
    (ROOT/(name+'.txt')).write_text('\n\n'.join(plain)+'\n',encoding='utf-8')
    print(name+' 已生成',flush=True)

def pack_student():
    out=ROOT/'学员首发材料';out.mkdir(exist_ok=True)
    for name in ['02_客服通话转工单助手_学员任务书','03_岗位JD整理与分析工具_个人任务书']:
        for suffix in ['.docx','.txt']:shutil.copy2(ROOT/(name+suffix),out/(name+suffix))
    audio=out/'公开录音';audio.mkdir(exist_ok=True)
    source=PROJECT/'03_自然语音正式材料包_v1.1/学员公开包'
    manifest=[]
    for i in range(1,9):
        cid='P%02d'%i;dest=audio/(cid+'.wav');shutil.copy2(source/'录音'/(cid+'.wav'),dest)
        with wave.open(str(dest),'rb') as w:duration=w.getnframes()/w.getframerate()
        manifest.append({'case_id':cid,'file':'公开录音/'+cid+'.wav','seconds':round(duration,2),'sha256':hashlib.sha256(dest.read_bytes()).hexdigest()})
    shutil.copy2(source/'业务资料/业务规则_v1.0_知识库导入.txt',out/'简木生活模拟售后业务规则_v1.0.txt')
    (out/'00_材料使用说明.txt').write_text('独立大练习首发材料\n\n先读学员任务书。公开录音P01至P08均为教学模拟AI合成。业务规则v1.0适用本练习。\n本首发包不提供参考工单、逐字转写、标准字段、节点配置、提示词、代码或隐藏验收答案。请独立提出方案、验证并记录修改。\n个人JD项目先收集资料，统一项目首版评审后正式推进。具体日期以课程公告为准。\n',encoding='utf-8')
    with (out/'录音清单.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(['通话编号','文件','秒数'])
        for row in manifest:w.writerow([row['case_id'],row['file'],row['seconds']])
    archive=ROOT/'学员首发材料包_无参考答案.zip'
    with zipfile.ZipFile(archive,'w',zipfile.ZIP_DEFLATED) as z:
        for f in sorted(out.rglob('*')):
            if f.is_file():z.write(f,str(f.relative_to(ROOT)))
    with zipfile.ZipFile(archive) as z:
        names=z.namelist();assert z.testzip() is None
        assert sum(n.endswith('.wav') for n in names)==8
        forbidden=['/示例/','参考工单','参考转写','_alignment','/H0','教师版','源文件','提示词/','代码节点/']
        assert not any(any(x in n for x in forbidden) for n in names)
        assert not any('01_独立实战启动课_教师讲义' in n for n in names)
    (ROOT/'首发材料检查.json').write_text(json.dumps({'audio_count':8,'excluded':['参考工单','参考转写','隐藏录音与答案','技术实现材料','教师讲义'],'recordings':manifest},ensure_ascii=False,indent=2),encoding='utf-8')
    print('首发材料已打包，仅8段公开音频、任务书及业务规则',flush=True)

if __name__=='__main__':
    ROOT.mkdir(parents=True,exist_ok=True)
    build('01_独立实战启动课_教师讲义','AI项目独立实战启动课教师讲义',DATE+'  180分钟  教师备课与现场使用',TEACHER)
    build('02_客服通话转工单助手_学员任务书','客服通话转工单助手学员任务书',DATE+'  统一大作业  独立设计与交付',STUDENT)
    build('03_岗位JD整理与分析工具_个人任务书','岗位JD整理与分析工具个人任务书',DATE+'  个人项目  自主选题与验证',JD)
    pack_student()
