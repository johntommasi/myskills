# -*- coding: utf-8 -*-
"""从内容数据 JSON 直接生成学科教研活动记录表 HTML（仅标准库）。

不依赖 reportlab、字体文件或 PDF 渲染器；浏览器打开即可查看，按 A4 打印。
栏目结构与工作区 `生成学科教研活动记录表.py` 一致：学科/时间/地点/主持人/
记录人/应到实到缺席/教研主题/活动形式，一、活动过程与主要内容纪要
（1 主题阐述、2 核心研讨、3 形成共识、后续行动、4 活动小结），
二、主要成果与收获，三、待进一步研究的问题，四、教研资源附件，
底部签字栏与使用与管理建议。

用法：
  python 生成学科教研活动记录表HTML.py --data 内容.json --output 成品.html
"""
from __future__ import annotations

import argparse
import html
import json
from pathlib import Path


def e(value) -> str:
    """普通字段转义为 HTML 文本。"""
    return html.escape(str(value or ""), quote=True)


def rich(value) -> str:
    """富文本字段：<b>、<br/> 是内容数据里的排版标记，保留为 HTML。"""
    return str(value or "")


CSS = r"""
@page { size: A4 portrait; margin: 13mm 18mm; }
* { box-sizing: border-box; }
body {
  margin: 0; padding: 16px 0; background: #eef0f2;
  font-family: "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", sans-serif;
  color: #333; font-size: 9.6pt; line-height: 1.42;
}
.page {
  width: 210mm; min-height: 297mm; margin: 0 auto; padding: 13mm 18mm;
  background: #fff; box-shadow: 0 2px 12px rgba(0,0,0,.12);
}
h1 { margin: 0 0 3mm; text-align: center; font-size: 16pt; line-height: 1.3; font-weight: 600; }
table { width: 100%; border-collapse: collapse; margin: 0 0 2mm; }
td { border: .5px solid #777; padding: 1.2mm 1.6mm; vertical-align: top; }
.lbl { background: #f2f4f6; font-weight: 600; white-space: nowrap; }
.meta td { padding: 1mm 1.4mm; }
.sec-hdr { background: #f2f4f6; font-weight: 600; }
.sec { break-inside: avoid; page-break-inside: avoid; }
.sign td { padding-top: 2mm; padding-bottom: 2mm; }
.note { font-size: 8pt; color: #666; margin: 2mm 0 0; }
.foot { margin-top: 3mm; text-align: center; font-size: 7pt; color: #777; }
@media print {
  body { background: #fff; padding: 0; font-size: 9.6pt; line-height: 1.36; }
  .page { width: auto; min-height: 0; margin: 0; padding: 0; box-shadow: none; }
  h1 { margin-bottom: 2mm; font-size: 15pt; }
  td { padding: .9mm 1.4mm; }
  .foot { display: none; }
}
"""


def section(title: str, body: str) -> str:
    return (f'<table class="sec"><tr><td class="sec-hdr">{e(title)}</td></tr>'
            f'<tr><td>{body}</td></tr></table>')


def build(a: dict) -> str:
    blocks = [
        ("1. 主题阐述（发现问题/确定议题）", "theme_text"),
        ("2. 核心研讨与交流（分析问题/寻求策略）", "discussion"),
        ("3. 形成共识与行动方案（解决问题/明确路径）", "agreement"),
        ("后续行动（任务、负责人、完成时限）", "followup"),
        ("4. 活动小结（主持人总结）", "summary"),
    ]
    sections = "".join(section(t, rich(a[key])) for t, key in blocks)
    fmt = a.get("format", "")

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>学科教研活动记录 - {e(a.get('date',''))}</title>
<style>{CSS}</style>
</head>
<body>
<div class="page">
  <h1>润文中学学科教研活动记录</h1>

  <table class="meta">
    <tr>
      <td class="lbl">学科</td><td>{e(a.get('subject','地理'))}</td>
      <td class="lbl">时间</td><td>{e(a.get('date',''))}</td>
      <td class="lbl">地点</td><td>{e(a.get('place',''))}</td>
    </tr>
    <tr>
      <td class="lbl">主持人</td><td>{e(a.get('host',''))}</td>
      <td class="lbl">记录人</td><td>{e(a.get('recorder',''))}</td>
      <td class="lbl"></td><td></td>
    </tr>
    <tr>
      <td class="lbl">应到人数</td><td>{e(a.get('expected',''))}</td>
      <td class="lbl">实到人数</td><td>{e(a.get('attended',''))}</td>
      <td class="lbl">缺席人员及原因</td><td>{e(a.get('absent',''))}</td>
    </tr>
    <tr><td class="lbl">教研主题</td><td colspan="5">{e(a.get('theme',''))}</td></tr>
    <tr><td class="lbl">活动形式</td><td colspan="5">{e(fmt)}</td></tr>
  </table>

  <table class="sec"><tr><td class="sec-hdr">一、活动过程与主要内容纪要</td></tr></table>
  {sections}

  {section('二、主要成果与收获', rich(a.get('outcomes','')))}
  {section('三、待进一步研究的问题', rich(a.get('open_questions','')))}
  {section('四、教研资源附件', rich(a.get('resources','')))}

  <table class="sign"><tr>
    <td>主持人审阅签字：________________　日期：____________</td>
    <td>教务处查阅意见：________________</td>
  </tr></table>
  <p class="note">使用与管理建议：活动记录应突出问题、讨论与决策的逻辑链，内容详实，避免流水账；签署后按学校要求归档。</p>
  <div class="foot">润文中学学科教研活动记录</div>
</div>
</body>
</html>
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="从 JSON 直接生成学科教研活动记录表 HTML（仅标准库）")
    parser.add_argument("--data", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    a = json.loads(args.data.read_text(encoding="utf-8-sig"))
    for key in ("theme", "theme_text", "discussion", "agreement", "followup",
                "summary", "outcomes", "open_questions", "resources"):
        if not a.get(key):
            raise ValueError("Missing field: " + key)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(build(a), encoding="utf-8")
    print("built:", args.output)


if __name__ == "__main__":
    main()
