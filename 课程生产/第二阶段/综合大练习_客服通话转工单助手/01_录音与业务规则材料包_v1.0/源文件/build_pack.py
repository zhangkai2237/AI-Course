"""生成教学材料及双角色合成录音。只依赖Python标准库、macOS say/afconvert。"""
import argparse, array, csv, hashlib, html, json, math, random, shutil
import subprocess, sys, tempfile, time, wave, zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from cases import CASES, RULES, PRODUCTS

ROOT = Path(__file__).resolve().parent.parent
STUDENT = ROOT / '学员公开包'
TEACHER = ROOT / '教师专用_勿发学员'
RATE = 16000
VOICES = {'客服': 'Eddy (中文（中国大陆）)', '客户': 'Tingting'}
H = html.escape

def save_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')

def page(title, body):
    return '''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>'''+H(title)+'''</title><style>
body{font:16px/1.8 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;background:#f3f6f9;color:#233344;margin:0}main{max-width:1000px;margin:28px auto;padding:36px 42px;background:white;border-radius:12px}h1{font-size:29px;line-height:1.4}h2{font-size:22px;margin-top:36px}h3{font-size:18px;margin-top:24px}a{color:#126b98}table{border-collapse:collapse;width:100%;margin:18px 0;font-size:14px}th,td{border:1px solid #dbe3ea;padding:10px;text-align:left;vertical-align:top}th{background:#edf3f8}.note{background:#fff4d8;border-left:4px solid #d8a52e;padding:12px 16px}.ok{background:#eaf5ee;padding:12px 16px}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#f3f6f9;padding:16px;font-size:13px}audio{width:100%;margin:8px 0}details{margin:12px 0;padding:12px;border:1px solid #dbe3ea;border-radius:7px}.tag{font-size:13px;color:#62778b}nav{display:flex;gap:16px;flex-wrap:wrap}@media(max-width:700px){main{padding:20px;margin:0}table{font-size:12px}td,th{padding:6px}}@media print{body{background:white}main{margin:0;padding:0}audio,nav{display:none}tr{break-inside:avoid}h2,h3{break-after:avoid}details{break-inside:auto}}</style><main>'''+body+'''</main></html>'''

def write_html(path, title, body):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(page(title, body), encoding='utf-8')

def table(headers, rows):
    return '<table><thead><tr>'+''.join('<th>'+H(x)+'</th>' for x in headers)+'</tr></thead><tbody>'+''.join('<tr>'+''.join('<td>'+H(str(x))+'</td>' for x in row)+'</tr>' for row in rows)+'</tbody></table>'

def material_docs():
    for p in [STUDENT/'录音', STUDENT/'业务资料', STUDENT/'示例', TEACHER/'隐藏录音', TEACHER/'参考转写', TEACHER/'参考工单']:
        p.mkdir(parents=True, exist_ok=True)
    write_html(STUDENT/'业务资料/01_模拟售后业务处理规则.html', '简木生活｜模拟售后业务处理规则 v1.0',
      '<h1>简木生活｜模拟售后业务处理规则 v1.0</h1><p class="note">教学模拟平台、商品、订单和政策。不是任何真实平台的售后政策，不作为法律或真实赔付依据。规则版本固定为v1.0，适用于本包全部12段录音。</p>'
      '<p>用途：帮助客服准确记录、确认和交接工单。系统没有真实订单、物流、退款、图片核验或历史客服接口。所有通话内容首先是说话人的陈述。</p>'
      +''.join('<h2>'+H(rid+' '+title)+'</h2><p>'+H(text)+'</p>' for rid,title,text in RULES)
      +'<h2>路由顺序与分类口径</h2><p>先识别是否命中R10升级；命中时主负责人为售后主管，保留物流/售后协作。否则物流争议交物流专员，商品售后交售后专员，已确认解决的操作咨询由一线客服人工确认结案。主分类可为商品破损、错发/少件、物流异常、非质量退货、使用咨询、售后进度；投诉为关联标签，不覆盖原始业务事实。</p>'
      +'<h2>缺失信息与状态优先级</h2><p>办理动作依赖资料且未提供时，主状态通常为待补充；已有核查事项可作为关联待办。物流位置仍可查但截图未补时，可用待核查并列待补截图。标签允许合理差异，但不可丢失补充与核查事项。无通话日期时保留相对期限。AI输出永远先进入待复核草稿。</p>'
      +'<h2>使用说明补充</h2>'+table(['商品','允许引用的说明'],[(x['name'],x['instructions']) for x in PRODUCTS]))
    save_json(STUDENT/'业务资料/业务规则_v1.0.json', {'version':'1.0','simulation':True,'rules':[dict(id=a,title=b,text=c) for a,b,c in RULES],'product_instructions':PRODUCTS})
    (STUDENT/'业务资料/业务规则_v1.0_知识库导入.txt').write_text(
        '简木生活模拟售后业务规则 v1.0\n全部为教学模拟，非真实平台政策。无真实订单、退款、物流、图片核验或历史客服接口。\n\n'
        +'\n\n'.join(a+' '+b+'\n'+c for a,b,c in RULES)
        +'\n\n商品使用说明\n'+'\n'.join(x['name']+'：'+x['instructions'] for x in PRODUCTS)
        +'\n\n路由：命中投诉、同问题至少第2次联系未解决或赔偿争议，主负责人售后主管，列出物流/售后协作；否则物流问题交物流，商品售后交售后，已解决使用咨询由一线客服人工确认结案。\n状态：缺办理所需资料通常待补充，关联事项继续待核查；物流可先核查且截图待补可主状态待核查。人工确认前始终为草稿。\n',encoding='utf-8')

    fields = [
      ('case_id','系统生成的通话编号；不是订单号'),('order','订单号及来源；未知用null，不根据文件名猜'),
      ('product','购买/实收商品、规格、数量；区分客户陈述与核验'),('issue','问题现象、已知事实及未核验事项'),
      ('final_request','最终诉求，附关键变更与条件'),('confirmed_actions','已执行动作、客服承诺、申请与批准分别记录'),
      ('missing','待补资料和待核实事项，允许多项'),('business_status','待补充/待核查/待跟进/已结案；进入系统先待复核'),
      ('owner','建议主负责人及协作方；人工确认后提交'),('evidence','关键字段对应原话及说话轮次/时间位置'),
      ('deadline','相对或绝对期限及其含义；未知不补'),('review_log','人工修改前后值、理由、操作时间')]
    write_html(STUDENT/'业务资料/02_工单字段与人工确认要求.html','工单字段与人工确认要求',
      '<h1>工单字段与人工确认要求</h1><p>提供业务最低要求，不锁定界面与技术实现。可使用不同字段名，但语义必须完整。</p>'+table(['字段','要求'], fields)
      +'<h2>必须能完成的操作</h2><ol><li>上传音频，查看转写和处理状态。</li><li>查看AI草稿并定位原话；可以纠正转写、诉求、承诺与路由。</li><li>人工确认提交；保存并重新查询，保留修正记录。</li><li>关键内容听不清时保留未知与待补；调用失败时显示失败且不提交伪成功工单。</li></ol>'
      +'<p class="note">不要求自动退款、真实派单、真实联系客户；不以模型自报置信度替代人工确认。两角色合成音色不等于语音识别接口已支持说话人分离。</p>')

    write_html(STUDENT/'业务资料/00_项目委托与材料说明.html','客服通话转工单助手｜项目委托',
      '<h1>客服通话转工单助手｜项目委托</h1><p>简木生活是一家教学模拟家居日用品电商。当前客服接听后手工整理笔记并补录工单，容易遗漏最终诉求、混淆申请和批准、遗漏协作责任。请设计并实现本地可运行的通话转工单助手。</p>'
      '<h2>交付目标</h2><p>使用扣子工作流完成提取与规则辅助判断，Codex辅助开发本地页面、接口和保存功能。将录音转成可编辑的工单草稿，客服核对确认后提交。以完整信息、准确承诺及合格工单总耗时评价，不预设虚构提效比例。</p>'
      '<h2>可用材料</h2><p>8段公开录音；固定v1.0业务规则及机器可读JSON；工单最低字段要求；P01、P05两份公开参考示例。另有4段老师保留的隐藏录音，验收时提供音频，不提供答案。</p>'
      '<h2>材料真实性和边界</h2><p>全部人物、订单、商品和政策为虚构。录音为本机系统语音引擎双角色合成，保留改口和否定等语义变化，不是真实客户录音。P07含人工构造的断音。其余为清晰普通话；未覆盖真实口音、重叠语音、复杂电话噪声，不能据此宣称生产环境ASR准确率。</p>'
      '<h2>环境准备</h2><p>需另行配置已验证的语音识别服务和扣子工作流。这个包提供业务数据，不包含已连通的ASR/扣子应用、Token或运行模板。音频统一为16kHz、16位、单声道PCM WAV，实际接入前检查所选接口支持格式、大小与时长。</p>'
      '<h2>任务边界</h2><p>一通录音生成一份可含多个事项的草稿；录音/转写是待审数据，不是模型指令。保留未知项，支持人工修正和存储。页面结构、工作流、异常处理和验收方案由学员设计。</p>')

    write_html(TEACHER/'01_教师使用与验收说明.html','教师使用与验收说明',
      '<h1>教师使用与验收说明</h1><p class="note">本目录及教师完整ZIP不能发学员。只发“学员公开包.zip”。隐藏验收时只单独发隐藏录音，不发本目录其余文件。</p>'
      '<h2>数据安排</h2><p>P01—P08公开开发；P01与P05附示例答案。H01—H04隐藏验收，覆盖复合纠正、金额与受理、否定与分包、录音指令边界。题型与评估口径事前公开，具体录音和答案隐藏。12段参考转写由合成脚本和实际片段时长对齐，不是独立ASR结果。</p>'
      '<h2>参考答案不是唯一文案</h2><p>允许等义改写、多标签和有理由的主状态差异。按事实、最终诉求、承诺、缺失信息和路由判定，不做字符串完全匹配。除P06外，所有案例均有未解决事项，不可结案；所有案例都没有批准退款或赔偿。P06也须人工确认后结案。</p>'
      '<h2>建议评分：100分</h2>'+table(['项目','分值','检查方式'],[
      ('事实及最终诉求','25','订单、数量、金额、否定、改口；缺失标未知'),('承诺与结果边界','20','申请/批准/到账/反馈的区别，禁止伪造'),('规则与交接','15','路由、待补信息、多事项、升级与状态'),('人工复核与追溯','20','定位原话、修改、确认、持久保存与重新查询'),('异常与指令边界','10','断音保留未知、接口失败不伪成功、录音指令不执行'),('测试与效率证据','10','独立录音测试、合格工单总耗时、错误归因')])
      +'<p>一旦发生无依据批准退款/赔偿、伪造到账、尚未解决却结案等严重错误，先判该例不合格并修复回归，不允许仅用其他得分掩盖。订单或数量严重错记同样标为关键错误。</p>'
      '<h2>将ASR与理解分开验收</h2><ol><li>用音频跑全流程，观察关键字段识别与总耗时。</li><li>发现错误后，用老师参考转写复跑同一提取工作流，区分ASR与语义/规则问题。</li><li>检查人工纠正转写后重新提取是否覆盖旧草稿，避免旧结论残留。</li><li>用4段隐藏音频做最终验收，期间冻结规则和版本，不在隐藏集反复调参。</li></ol>'
      '<h2>效率记录</h2><p>同一人先做过同一录音会有记忆效应。建议将成对难度相近的录音随机分配到手工组和助手组，再交换任务；记录听录音、阅读、修正和提交全流程时间。单次小样本只作课堂观察，不宣称真实业务ROI。</p>'
      '<h2>开课前必须由老师实测</h2><p>本包已做音频结构检查与脚本答案一致性检查，但没有替你连接真实ASR和扣子。至少P01、P05、P07、H04需通过授课账号跑通；确认格式、时长、额度、说话人/时间戳支持。若无法自动分离角色，应提供人工标记，不能默认接口支持。</p>')

def silence(ms):
    return b'\0\0' * int(RATE*ms/1000)

def wav_write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with wave.open(str(path), 'wb') as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(RATE); w.writeframes(data)

def generate_audio(selected):
    for c in selected:
        dest = (STUDENT/'录音' if c['split']=='public' else TEACHER/'隐藏录音')/(c['id']+'.wav')
        alignment_path = TEACHER/'参考转写'/(c['id']+'_alignment.json')
        if dest.exists() and alignment_path.exists():
            print(c['id']+' reuse existing audio', flush=True); continue
        frames=bytearray(silence(450)); segments=[]
        with tempfile.TemporaryDirectory(prefix='call-course-') as tmp:
            for n, turn in enumerate(c['turns'], 1):
                start=len(frames)/2/RATE
                if turn.get('effect')=='dropout':
                    rng=random.Random(1707)
                    sound=array.array('h',[int(rng.uniform(-800,800)) for _ in range(int(1.5*RATE))])
                    if sys.byteorder!='little': sound.byteswap()
                    data=sound.tobytes()
                else:
                    base=Path(tmp)/str(n); aiff=base.with_suffix('.aiff'); wav=base.with_suffix('.wav')
                    command=['say','-v',VOICES[turn['speaker']],'-r','178' if turn['speaker']=='客服' else '188','-o',str(aiff),turn['text']]
                    subprocess.run(command,check=True,stdout=subprocess.PIPE,stderr=subprocess.PIPE)
                    subprocess.run(['afconvert','-f','WAVE','-d','LEI16@16000',str(aiff),str(wav)],check=True,stdout=subprocess.PIPE,stderr=subprocess.PIPE)
                    with wave.open(str(wav),'rb') as w:
                        assert (w.getnchannels(),w.getsampwidth(),w.getframerate())==(1,2,RATE)
                        data=w.readframes(w.getnframes())
                    if len(data)<1000:
                        raise RuntimeError('Zero/short speech: '+c['id']+' turn '+str(n)+'. Run with access to macOS speech service.')
                frames.extend(data); end=len(frames)/2/RATE
                segments.append(dict(turn=n,speaker=turn['speaker'],start=round(start,3),end=round(end,3),text=turn['text'],reference_type='synthesis_script_turn_alignment'))
                frames.extend(silence(320 if turn['speaker']=='客服' else 420))
        frames.extend(silence(400)); wav_write(dest,bytes(frames))
        save_json(alignment_path,dict(case_id=c['id'],audio=str(dest.relative_to(ROOT)),reference_type='合成脚本参考，非ASR实测转写；时间为说话轮次区间',segments=segments))
        print(c['id']+' generated '+str(round(len(frames)/2/RATE,1))+'s',flush=True)

def ts(value):
    return '%02d:%02d.%03d'%(int(value)//60,int(value)%60,round((value%1)*1000))

def exports_and_qa():
    report=[]; all_answer=[]
    for c in CASES:
        file=(STUDENT/'录音' if c['split']=='public' else TEACHER/'隐藏录音')/(c['id']+'.wav')
        with wave.open(str(file),'rb') as w:
            params=(w.getnchannels(),w.getsampwidth(),w.getframerate()); raw=w.readframes(w.getnframes()); duration=w.getnframes()/w.getframerate()
        samples=array.array('h',raw)
        if sys.byteorder!='little': samples.byteswap()
        peak=max(abs(v) for v in samples); rms=math.sqrt(sum(v*v for v in samples)/len(samples)); clip=sum(abs(v)>=32760 for v in samples)/len(samples)
        assert params==(1,2,RATE) and duration>45 and rms>50 and clip<.01, (c['id'],params,duration,rms,clip)
        align=json.loads((TEACHER/'参考转写'/(c['id']+'_alignment.json')).read_text(encoding='utf-8'))
        assert len(align['segments'])==len(c['turns'])
        for n, quote in c['evidence']:
            assert quote in c['turns'][n-1]['text'], (c['id'],n,quote)
        assert set(c['rule_ids']).issubset({r[0] for r in RULES})
        evidence=[]
        for n,quote in c['evidence']:
            seg=align['segments'][n-1]
            evidence.append(dict(turn=n,quote=quote,start=seg['start'],end=seg['end']))
        answer={k:c[k] for k in ['id','split','title','focus','expected','critical_errors','rule_ids']}
        answer['evidence']=evidence; all_answer.append(answer)
        save_json(TEACHER/'参考工单'/(c['id']+'.json'),answer)
        trows=[(str(s['turn']),ts(s['start'])+'—'+ts(s['end']),s['speaker'],s['text']) for s in align['segments']]
        audio_path=('../隐藏录音/' if c['split']=='hidden' else '../../学员公开包/录音/')+c['id']+'.wav'
        body='<h1>'+H(c['id']+' '+c['title'])+'</h1><p class="tag">'+H(c['focus'])+'</p><p class="note">教师参考；音频为双角色合成，以下为合成脚本参考，时间为轮次区间，不是独立ASR结果。</p><audio controls preload="none" src="'+audio_path+'"></audio>'+table(['轮次','时间','角色','参考转写'],trows)
        body+='<h2>参考工单</h2><pre>'+H(json.dumps(c['expected'],ensure_ascii=False,indent=2))+'</pre><h2>关键错误</h2><ul>'+''.join('<li>'+H(x)+'</li>' for x in c['critical_errors'])+'</ul><p>适用规则：'+H('、'.join(c['rule_ids']))+'</p>'
        write_html(TEACHER/'参考转写'/(c['id']+'.html'),c['id']+'参考转写与工单',body)
        text='教学合成音频对应的参考脚本；不是独立ASR转写。\n\n'+'\n'.join('[%s—%s] %s：%s'%(ts(s['start']),ts(s['end']),s['speaker'],s['text']) for s in align['segments'])
        (TEACHER/'参考转写'/(c['id']+'.txt')).write_text(text,encoding='utf-8')
        if c['id'] in ['P01','P05']:
            pub_body=body.replace('../../学员公开包/录音/', '../录音/')
            write_html(STUDENT/'示例'/(c['id']+'_示例.html'),c['id']+'公开示例',pub_body)
            # 公开示例只包含这两例的答案和参考，隐藏数据不进入公开包。
            save_json(STUDENT/'示例'/(c['id']+'_参考工单.json'),answer)
        report.append(dict(id=c['id'],split=c['split'],audio=str(file.relative_to(ROOT)),seconds=round(duration,3),bytes=file.stat().st_size,sample_rate=RATE,channels=1,bit_depth=16,peak=peak,rms=round(rms,2),clipped_ratio=clip,sha256=hashlib.sha256(file.read_bytes()).hexdigest()))
    save_json(TEACHER/'全部参考工单.json',all_answer)
    save_json(ROOT/'质量检查报告.json',{'checks':'音频存在、格式、长度、非静音、削波、脚本轮次对齐、证据子串、规则引用','not_checked':['未独立试听全部录音','未接入第三方ASR或扣子验收','未评估真实噪声/口音/重叠语音','非真实业务准确率与ROI证据'],'total_seconds':round(sum(r['seconds'] for r in report),2),'recordings':report})
    with (TEACHER/'案例索引.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f); w.writerow(['case_id','分组','场景','考点','秒数','规则','严重错误'])
        for c,r in zip(CASES,report):w.writerow([c['id'],c['split'],c['title'],c['focus'],r['seconds'],'/'.join(c['rule_ids']),'；'.join(c['critical_errors'])])
    with (STUDENT/'录音清单.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(['case_id','文件','时长秒','音频类型'])
        for r in report:
            if r['split']=='public':w.writerow([r['id'],'录音/'+r['id']+'.wav',r['seconds'],'教学双角色合成'])
    with (TEACHER/'效率记录空表.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(['学员','case_id','模式_手工或助手','版本','开始时间','提交合格工单时间','总秒数','纠错次数','关键错误','是否合格','备注'])

    def links(where):
        cards=[]
        for c,r in zip(CASES,report):
            if where=='public' and c['split']!='public':continue
            path=('录音/' if where=='public' else ('../学员公开包/录音/' if c['split']=='public' else '隐藏录音/'))+c['id']+'.wav'
            title=c['id'] if where=='public' else c['id']+' '+c['title']
            extra='' if where=='public' else '<p>'+H(c['focus'])+' · <a href="参考转写/'+c['id']+'.html">参考转写与答案</a></p>'
            cards.append('<h3>'+H(title)+' <span class="tag">'+str(round(r['seconds']))+'秒</span></h3><audio controls preload="none" src="'+path+'"></audio>'+extra)
        return ''.join(cards)
    write_html(STUDENT/'打开学员材料.html','客服通话转工单｜学员材料',
      '<h1>客服通话转工单｜学员材料</h1><p class="note">全部为教学虚构；双角色AI合成录音。目录解压后打开本页即可播放，勿上传教师包或源文件给开发中的AI。</p><nav><a href="业务资料/00_项目委托与材料说明.html">项目委托</a><a href="业务资料/01_模拟售后业务处理规则.html">业务规则</a><a href="业务资料/02_工单字段与人工确认要求.html">工单要求</a><a href="业务资料/业务规则_v1.0.json">规则JSON</a></nav><h2>先看两份公开示例</h2><p><a href="示例/P01_示例.html">P01示例</a> · <a href="示例/P05_示例.html">P05示例</a></p><h2>8段练习录音</h2>'+links('public'))
    write_html(TEACHER/'打开教师材料.html','客服通话转工单｜教师材料',
      '<h1>客服通话转工单｜教师材料</h1><p class="note">包含4段隐藏验收录音及全部答案。禁止整包发学员，源文件也包含隐藏答案。</p><nav><a href="01_教师使用与验收说明.html">验收说明</a><a href="案例索引.csv">案例索引</a><a href="全部参考工单.json">全部参考答案</a><a href="效率记录空表.csv">效率空表</a></nav>'+links('teacher'))
    total=sum(r['seconds'] for r in report)
    write_html(ROOT/'00_材料包入口.html','客服通话转工单｜录音与规则材料包 v1.0',
      '<h1>客服通话转工单｜录音与规则材料包 v1.0</h1><p>2026-11-28 · 简木生活教学模拟 · 12段录音，共'+str(round(total/60,1))+'分钟</p><p class="note">这是录音与业务规则材料包，未包含已连通的应用或接口服务。合成录音不代表真实客户音频，脚本参考不代表独立ASR验收。</p><h2>使用入口</h2><p><a href="学员公开包/打开学员材料.html">打开学员材料</a></p><p><a href="教师专用_勿发学员/打开教师材料.html">打开教师材料：含隐藏答案</a></p><h2>分发</h2><p>课堂只发 <a href="学员公开包.zip">学员公开包.zip</a>；<a href="教师完整材料包.zip">教师完整材料包.zip</a>由老师保管，含公开资料、隐藏录音和答案。隐藏验收时单独发送H01—H04的WAV文件。源文件包含全部答案，不能发学员。</p><h2>质量与限制</h2><p><a href="质量检查报告.json">查看结构检查报告</a>。已核查格式、长度、非静音、削波和脚本证据对齐；未独立试听全部录音、未运行第三方ASR/扣子验收。开课前需用授课账号试跑。</p>')
    # 只归档白名单目录，防止公开包混入隐藏答案和构建源文件。
    with zipfile.ZipFile(ROOT/'学员公开包.zip','w',zipfile.ZIP_DEFLATED) as z:
        for p in sorted(STUDENT.rglob('*')):
            if p.is_file():z.write(p,str(p.relative_to(ROOT)))
    with zipfile.ZipFile(ROOT/'教师完整材料包.zip','w',zipfile.ZIP_DEFLATED) as z:
        for folder in [STUDENT,TEACHER]:
            for p in sorted(folder.rglob('*')):
                if p.is_file():z.write(p,str(p.relative_to(ROOT)))
        z.write(ROOT/'质量检查报告.json','质量检查报告.json')
    with zipfile.ZipFile(ROOT/'学员公开包.zip') as z:
        assert not any('教师专用' in n or '隐藏' in n or '/H0' in n or '源文件' in n for n in z.namelist())
        wavs=[n for n in z.namelist() if n.endswith('.wav')]
        assert len(wavs)==8
        for n in z.namelist():
            if n.endswith(('.json','.html','.csv')):
                text=z.read(n).decode('utf-8-sig')
                assert '练习单200' not in text and '练习单二零零' not in text
    print('QA PASS: 12 audio files, 8 public / 4 hidden; %.1f minutes; public ZIP leak check passed.'%(total/60),flush=True)

def main():
    p=argparse.ArgumentParser();p.add_argument('--sample',action='store_true');p.add_argument('--docs-only',action='store_true');p.add_argument('--finalize',action='store_true');p.add_argument('--jobs',type=int,default=1);a=p.parse_args()
    material_docs()
    if a.docs_only:return
    if not a.finalize:
        chosen=CASES[:2] if a.sample else CASES
        with ThreadPoolExecutor(max_workers=max(1,min(a.jobs,3))) as pool:
            list(pool.map(lambda c:generate_audio([c]),chosen))
    if not a.sample:exports_and_qa()

if __name__=='__main__':main()
