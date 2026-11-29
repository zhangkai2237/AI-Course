"""只验证代码节点，不调用ASR或模型；不能替代平台实测。"""
import asyncio, copy, json, runpy
from pathlib import Path
from types import SimpleNamespace
from typing import Any

ROOT=Path(__file__).resolve().parent

async def run():
    ctx={'Args':Any,'Output':dict}
    asr=runpy.run_path(str(ROOT/'代码节点/A03_整理识别结果.py'),init_globals=ctx)['main']
    prep=runpy.run_path(str(ROOT/'代码节点/B02_准备输入与规则.py'),init_globals=ctx)['main']
    check=runpy.run_path(str(ROOT/'代码节点/B05_校验并组装工单.py'),init_globals=ctx)['main']
    tests=[]
    result=await asr(SimpleNamespace(params={'call_id':'P01','code':0,'text':'一段实际识别的文本','msg':''}))
    assert result['ok'] and result['status']=='transcribed'
    tests.append('ASR成功返回转写')
    for value in [{'code':1,'text':'错误返回也可能有内容'},{'code':0,'text':'   '},{'text':'缺少成功码'}]:
        result=await asr(SimpleNamespace(params={'call_id':'P01',**value}))
        assert not result['ok'] and not result['transcript']
    tests.append('ASR错误码、空文本、缺少成功码均不伪成功')
    try:
        await prep(SimpleNamespace(params={'call_id':'P01','transcript':' '}))
        raise AssertionError('Empty input not rejected')
    except ValueError:pass
    tests.append('空转写阻止进入提取')
    fixture=json.loads((ROOT/'调试数据/B05_代码节点试运行入参.json').read_text(encoding='utf-8'))
    init=await prep(SimpleNamespace(params={'call_id':'P01','transcript':fixture['transcript']}))
    assert init['rule_version']=='1.0' and 'R15' in init['rules_text'] and init['transcript']==fixture['transcript']
    tests.append('完整固定规则与原始转写保留')
    valid=await check(SimpleNamespace(params=fixture))
    assert valid['ok'],valid['error_json']
    ticket=json.loads(valid['ticket_json'])
    assert ticket['draft_status']=='待复核' and ticket['needs_human_review'] is True
    tests.append('人工P01样例通过且固定待复核')

    mutated=copy.deepcopy(fixture);mutated['facts']['evidence'][0]['quote']='一段转写中根本没有的订单号'
    result=await check(SimpleNamespace(params=mutated));assert not result['ok'] and not result['ticket_json']
    tests.append('伪造证据阻止形成可用草稿')
    mutated=copy.deepcopy(fixture);mutated['facts']['evidence'][0]['start']=12.3
    assert not (await check(SimpleNamespace(params=mutated)))['ok']
    tests.append('模型推测时间戳被拒绝')
    mutated=copy.deepcopy(fixture);mutated['facts']=json.dumps(mutated['facts'],ensure_ascii=False)
    assert not (await check(SimpleNamespace(params=mutated)))['ok']
    tests.append('Object错绑为String被识别')
    mutated=copy.deepcopy(fixture);mutated['decision']['suggested_business_status']='已结案'
    assert not (await check(SimpleNamespace(params=mutated)))['ok']
    tests.append('未解决且缺资料时禁止结案建议')
    mutated=copy.deepcopy(fixture);mutated['rule_version']='2.0'
    assert not (await check(SimpleNamespace(params=mutated)))['ok']
    tests.append('未支持规则版本被拒绝')
    mutated=copy.deepcopy(fixture);mutated['transcript']='客户：我要投诉，这是第二次联系。\n'+mutated['transcript']
    mutated['facts']['has_explicit_complaint']=True;mutated['facts']['contact_count']=2
    mutated['facts']['evidence'] += [
      {'field':'has_explicit_complaint','speaker':'客户','quote':'我要投诉'},
      {'field':'contact_count','speaker':'客户','quote':'第二次联系'}]
    result=await check(SimpleNamespace(params=mutated));assert result['ok'],result['error_json']
    assert json.loads(result['ticket_json'])['decision']['suggested_owner']=='售后主管'
    tests.append('有证据的投诉升级主管并保留协作')

    solved=copy.deepcopy(fixture)
    solved['transcript']='客户：按键杯打开了，已经好了，不退不换，没有其他问题。'
    f=solved['facts'];f.update(order_id='',order_raw='',product='按键杯',problem='操作问题已解决',final_request='不退不换',request_changes=[],customer_claims=[],agent_commitments=[],completed_actions=[],approved_results=[],missing_information=[],unresolved=False)
    f['evidence']=[
      {'field':'product','speaker':'客户','quote':'按键杯'},
      {'field':'problem','speaker':'客户','quote':'打开了'},
      {'field':'final_request','speaker':'客户','quote':'不退不换'},
      {'field':'unresolved','speaker':'客户','quote':'已经好了，不退不换，没有其他问题'}]
    solved['decision'].update(primary_category='使用咨询',suggested_business_status='已结案',suggested_owner='一线客服',pending_items=[],next_actions=['人工核对后确认咨询结案'],rule_ids=['R09','R13'])
    result=await check(SimpleNamespace(params=solved));assert result['ok'],result['error_json']
    assert json.loads(result['ticket_json'])['draft_status']=='待复核'
    tests.append('已解决咨询允许未知订单且仍需人工确认')

    report={'scope':'本地Python代码节点自测；非Coze环境、非模型或语音识别实测','passed':len(tests),'tests':tests,'not_tested':['授课账号插件可见性/额度','File到audio_url的工作区实际绑定','模型提取及规则判断质量','真实ASR转写、角色归属与延迟']}
    (ROOT/'代码自测结果.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    (ROOT/'调试数据/B05_本地代码实测输出.json').write_text(json.dumps(valid,ensure_ascii=False,indent=2),encoding='utf-8')
    print('本地代码自测通过：'+str(len(tests))+'项；未执行真实Coze/ASR调用。')

if __name__=='__main__':asyncio.run(run())
