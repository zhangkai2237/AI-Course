"""从已公开的规则、样片生成可复制配套文件；不读取隐藏验收资料。"""
import json, shutil, zipfile
from pathlib import Path

ROOT=Path(__file__).resolve().parent
PROJECT=ROOT.parent
def dump(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')

rules=(PROJECT/'03_自然语音正式材料包_v1.1/学员公开包/业务资料/业务规则_v1.0_知识库导入.txt').read_text(encoding='utf-8')
(ROOT/'业务规则_v1.0.txt').write_text(rules,encoding='utf-8')
code='''async def main(args: Args) -> Output:
    p = args.params
    call_id = p.get("call_id")
    transcript = p.get("transcript")
    if not isinstance(call_id, str) or not call_id.strip():
        raise ValueError("call_id必须是非空String")
    if not isinstance(transcript, str) or not transcript.strip():
        raise ValueError("transcript不能为空；不要用空识别结果生成工单")
    if len(transcript) > 20000:
        raise ValueError("本教学版本仅处理20000字符内转写；请分段处理，不能直接截断")
    rules_text = '''+repr(rules)+'''
    return {
        "call_id": call_id.strip(),
        "transcript": transcript,
        "rule_version": "1.0",
        "rules_text": rules_text
    }
'''
(ROOT/'代码节点/B02_准备输入与规则.py').write_text(code,encoding='utf-8')

facts_shape={
 'order_id':'完整订单号，未知空字符串','order_raw':'原转写中的订单口述片段，未知空字符串',
 'product':'商品与规格数量，未知空字符串','problem':'问题现象与未核验事项','final_request':'最终诉求及条件',
 'request_changes':['关键改口，若无内容实际输出空数组'],
 'customer_claims':['客户陈述，实际无内容时输出空数组'],
 'agent_commitments':['客服承诺的未来动作，实际无内容时输出空数组'],
 'completed_actions':['明确已经执行的动作，实际无内容时输出空数组'],
 'approved_results':['明确归属的批准陈述，实际无依据时输出空数组'],
 'missing_information':['缺失或待核实信息，实际无内容时输出空数组'],
 'has_explicit_complaint':False,'contact_count':0,'has_compensation_dispute':False,'unresolved':True,
 'evidence':[{'field':'problem','speaker':'无法确认','quote':'必须复制本次转写里的连续原话'}]
}
decision_shape={
 'primary_category':'待确认','secondary_categories':['关联分类，若无则空数组'],
 'suggested_business_status':'待核查','suggested_owner':'待确认',
 'collaborators':['售后专员'],'pending_items':['待补或待核实项'],
 'next_actions':['建议的下一步动作及承接方'],'deadline_text':'相对期限与含义，未知空字符串',
 'rule_ids':['R01'],'reason':'给出本次建议的具体依据'
}
dump(ROOT/'模型输出结构/B03_事实结构样例.json',{'facts':facts_shape})
dump(ROOT/'模型输出结构/B04_分流结构样例.json',{'decision':decision_shape})

meta=json.loads((PROJECT/'02_自然语音试听样片_v0.1/P01_样片与参考转写.json').read_text(encoding='utf-8'))
text='\n'.join(s['speaker']+'：'+s['text'] for s in meta['segments'])
(ROOT/'调试数据').mkdir(exist_ok=True)
(ROOT/'调试数据/P01_转写参考.txt').write_text(text+'\n',encoding='utf-8')
dump(ROOT/'调试数据/P01_工作流B入参.json',{'call_id':'P01','transcript':text})
shutil.copy2(PROJECT/'03_自然语音正式材料包_v1.1/学员公开包/录音/P01.wav',ROOT/'调试数据/P01.wav')
facts={
 'order_id':'练习单1001','order_raw':'练习单一零零一',
 'product':'透明玻璃杯两只装，客户称其中1只杯口缺损','problem':'客户反馈杯口缺一块，尚未通过图片核验',
 'final_request':'申请退款，不换货','request_changes':[],
 'customer_claims':['另一只看着没事，客户称均未使用'],
 'agent_commitments':['收到破损和外包装照片后提交售后申请'],
 'completed_actions':[],'approved_results':[],
 'missing_information':['破损和外包装照片','金额及退款条件待确认'],
 'has_explicit_complaint':False,'contact_count':0,'has_compensation_dispute':False,'unresolved':True,
 'evidence':[
  {'field':'order_id','speaker':'客户','quote':'练习单一零零一'},
  {'field':'product','speaker':'客户','quote':'透明的那个，两只装'},
  {'field':'problem','speaker':'客户','quote':'杯口这儿就缺了一块'},
  {'field':'final_request','speaker':'客户','quote':'我就是想退款，别给我换一个啊'},
  {'field':'agent_commitments','speaker':'客服','quote':'我可以帮您提交售后申请'}
 ]
}
decision={
 'primary_category':'商品破损','secondary_categories':[],
 'suggested_business_status':'待补充','suggested_owner':'售后专员',
 'collaborators':[],'pending_items':['破损和外包装照片','金额及退款条件待确认'],
 'next_actions':['客户补充照片；售后核验后反馈处理条件'],
 'deadline_text':'','rule_ids':['R01','R02','R04','R05','R13'],
 'reason':'客户反馈杯口缺损并最终要求退款，照片尚未提交，客服只承诺提交申请。'
}
dump(ROOT/'调试数据/P01_人工编写的节点输出样例.json',{'notice':'仅供检查接线和代码，不是模型实跑结果','facts':facts,'decision':decision})
dump(ROOT/'调试数据/B05_代码节点试运行入参.json',{'call_id':'P01','transcript':text,'rule_version':'1.0','facts':facts,'decision':decision})
print('已生成固定规则代码、两个输出结构、P01公开调试数据；未读取隐藏案例。')
