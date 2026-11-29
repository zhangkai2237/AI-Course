"""最终文档结构和首发资料隔离检查；视觉检查另行人工完成。"""
from pathlib import Path
import hashlib,json,zipfile
from lxml import etree

ROOT=Path(__file__).resolve().parent.parent
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
docs=[('01_独立实战启动课_教师讲义','教师_最终',6),('02_客服通话转工单助手_学员任务书','统一任务书_最终',3),('03_岗位JD整理与分析工具_个人任务书','个人任务书_最终',2)]
report=[]
for name,folder,pages in docs:
    path=ROOT/(name+'.docx')
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None
        xml=etree.fromstring(z.read('word/document.xml'))
        styles=etree.fromstring(z.read('word/styles.xml'))
        title=xml.xpath('//w:p[w:pPr/w:pStyle[@w:val="Title"]]',namespaces=NS)
        assert len(title)==1
        assert not title[0].xpath('.//w:pBdr',namespaces=NS)
        assert not styles.xpath('//w:style[@w:styleId="Title"]//w:pBdr',namespaces=NS)
        text=''.join(xml.xpath('//w:t/text()',namespaces=NS))
        assert len(text)>500
        if name.startswith(('02','03')):
            assert 'asr_llm' not in text and 'async def' not in text and '{{transcript}}' not in text
    renders=list((ROOT/'内部检查'/folder).glob('page-*.png'))
    assert len(renders)==pages,(name,len(renders))
    report.append({'document':path.name,'pages':pages,'sha256':hashlib.sha256(path.read_bytes()).hexdigest()})
with zipfile.ZipFile(ROOT/'学员首发材料包_无参考答案.zip') as z:
    assert z.testzip() is None
    assert sum(x.endswith('.wav') for x in z.namelist())==8
    assert not any('01_独立实战启动课' in x or '/H0' in x or '_alignment' in x or '参考工单' in x or '提示词/' in x or '源文件/' in x for x in z.namelist())
    for name in ['02_客服通话转工单助手_学员任务书','03_岗位JD整理与分析工具_个人任务书']:
        assert z.read('学员首发材料/'+name+'.docx')==(ROOT/(name+'.docx')).read_bytes()
out={'date':'2026-11-29','documents':report,'student_package':'8段公开录音、两份任务书、规则；无参考转写、答案、隐藏录音、提示词或代码','visual_review':'已逐页检查中文、表格与分页；字体配置修正后复核，教师页2和页6局部调整后复核','page_count':11}
(ROOT/'最终检查记录.json').write_text(json.dumps(out,ensure_ascii=False,indent=2),encoding='utf-8')
print('检查通过：教师6页，统一任务书3页，个人任务书2页；首发包8段公开音频，文档与最终版一致。')
