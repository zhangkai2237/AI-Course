"""生成便于直接阅读的完整TXT并打包；不包含未验证的可导入DSL。"""
from pathlib import Path
import json,zipfile

ROOT=Path(__file__).resolve().parent
parts=[
 '00_先读这里.txt',
 '01_工作流B_文字转工单_逐节点配置.txt',
 '02_工作流A_录音转文字_逐节点配置.txt',
 '03_调试发布与网页接入.txt',
 '提示词/01_提取事实_系统提示词.txt',
 '提示词/02_提取事实_用户提示词.txt',
 '提示词/03_应用规则_系统提示词.txt',
 '提示词/04_应用规则_用户提示词.txt',
 '模型输出结构/B03_事实结构样例.json',
 '模型输出结构/B04_分流结构样例.json',
 '代码节点/A03_整理识别结果.py',
 '代码节点/B02_准备输入与规则.py',
 '代码节点/B05_校验并组装工单.py',
 '官方资料与核实边界.txt'
]
body=['客服通话转工单助手｜扣子完整搭建手册\n2026-11-29 · v1.0\n\n阅读顺序：先文字转工单，再音频转文字。下方包含全部提示词、输出结构和节点代码。\n']
for name in parts:
    f=ROOT/name
    assert f.exists(),name
    body.extend(['\n\n'+'='*60+'\n'+name+'\n'+'='*60+'\n',f.read_text(encoding='utf-8')])
(ROOT/'完整搭建手册.txt').write_text(''.join(body),encoding='utf-8')
report=json.loads((ROOT/'代码自测结果.json').read_text(encoding='utf-8'))
assert report['passed']==12
files=[]
excluded={'生成配套文件.py','打包手册.py'}
for p in sorted(ROOT.rglob('*')):
    if p.is_file() and p.name not in excluded and p.suffix!='.zip' and '__pycache__' not in p.parts:
        if p.suffix=='.json':json.loads(p.read_text(encoding='utf-8'))
        if p.suffix in ('.txt','.py','.json'):
            text=p.read_text(encoding='utf-8')
            assert '练习单二零零' not in text and '练习单200' not in text,'隐藏案例内容不应进入手册包'
        files.append(p)
dest=ROOT/'扣子搭建手册与配置材料.zip'
with zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED) as z:
    for p in files:z.write(p,str(p.relative_to(ROOT)))
with zipfile.ZipFile(dest) as z:
    assert z.testzip() is None
    assert sum(n.endswith('.wav') for n in z.namelist())==1
    assert len([n for n in z.namelist() if n.startswith('提示词/')])==4
    assert len([n for n in z.namelist() if n.startswith('代码节点/')])==3
print('手册与材料包完成：'+str(len(files))+'个文件，12项本地代码自测通过，含P01公开音频，不含隐藏案例答案。')
