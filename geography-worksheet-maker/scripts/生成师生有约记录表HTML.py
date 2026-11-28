# -*- coding: utf-8 -*-
"""从内容数据 JSON 直接生成师生有约记录表 HTML。

与 PDF 方案对比：只用 Python 标准库（json、html、pathlib），
不需要 reportlab、不需要中文字体文件、不需要 PDF 渲染/检查脚本；
生成物是浏览器可直接打开、可直接打印为 A4 的网页。

用法：
  python 生成师生有约记录表HTML.py --data 内容.json --output 成品.html
"""
from __future__ import annotations

import argparse
import html
import json
from pathlib import Path


def e(value) -> str:
    """转义为 HTML 文本，防止内容里的尖括号破坏结构。"""
    return html.escape(str(value), quote=True)


CSS = r"""
@page { size: A4 portrait; margin: 12mm 15mm; }
* { box-sizing: border-box; }
body {
  margin: 0;
  padding: 16px 0;
  background: #eef0f2;
  font-family: "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", sans-serif;
  color: #1f1f1f;
  font-size: 10.8pt;
  line-height: 1.36;
}
.page {
  width: 210mm;
  min-height: 297mm;
  margin: 0 auto;
  padding: 12mm 15mm;
  background: #fff;
  box-shadow: 0 2px 12px rgba(0,0,0,.12);
}
h1 { margin: 0 0 4mm; text-align: center; font-size: 15pt; line-height: 1.3; font-weight: 600; }
table { width: 100%; border-collapse: collapse; margin: 0; }
td { border: .5px solid #6b6b6b; padding: 1.4mm 2mm; vertical-align: top; }
.meta { border: 0; margin-bottom: 1mm; }
.meta td { border: 0; padding: 0 0 1mm; }
.hdr { background: #eef1f3; font-weight: 600; }
.sec-hdr { background: #eef1f3; font-weight: 600; }
.lbl { background: #eef1f3; font-weight: 600; width: 28mm; white-space: nowrap; }
.signs td { padding-top: 2mm; padding-bottom: 2mm; }
.foot { margin-top: 3mm; text-align: center; font-size: 7pt; color: #777; }
@media print {
  @page { size: A4 portrait; margin: 10mm 13mm; }
  body { background: #fff; padding: 0; font-size: 10.6pt; line-height: 1.26; }
  .page { width: auto; min-height: 0; margin: 0; padding: 0; box-shadow: none; }
  h1 { margin-bottom: 2mm; }
  td { padding: .9mm 1.8mm; }
  .signs td { padding-top: 1.6mm; padding-bottom: 1.6mm; }
  .foot { display: none; }
}
"""


def section_table(title: str, rows: list[str]) -> str:
    body = "".join(f"<tr><td>{row}</td></tr>" for row in rows)
    return (f'<table><tr><td class="sec-hdr">{e(title)}</td></tr>'
            f"{body}</table>")


def build(rec: dict, teacher: str, date_cn: str, grade: str, place: str) -> str:
    core_rows = "".join(
        f"<tr><td>{i}. <b>{e(lead)}</b>{e(body)}</td></tr>"
        for i, (lead, body) in enumerate(rec["core"], 1)
    )
    measure_rows = "".join(
        f"<tr><td>{i}. {e(m)}</td></tr>"
        for i, m in enumerate(rec["measures"], 1)
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>师生有约记录表 - {e(date_cn)}</title>
<style>{CSS}</style>
</head>
<body>
<div class="page">
  <h1>师生有约记录表</h1>

  <table class="meta"><tr>
    <td>教师：{e(teacher)}</td>
    <td>日期：{e(date_cn)}</td>
  </tr></table>

  <table><tr>
    <td>一、学生基础信息　班级：{e(grade)}</td>
    <td>姓名：______________</td>
    <td>性别：__________</td>
  </tr></table>

  <table>
    <tr><td>二、交流信息　交流地点：{e(place)}</td></tr>
    <tr><td>交流目标：{e(rec['goal'])}</td></tr>
  </table>

  <table>
    <tr><td class="sec-hdr">三、核心交流内容（可写学生自述、教师分析、学生诉求）</td></tr>
    {core_rows}
  </table>

  <table>
    <tr><td class="sec-hdr">四、具体改进措施</td></tr>
    {measure_rows}
  </table>

  <table>
    <tr><td class="sec-hdr" colspan="2">五、跟进反馈与确认</td></tr>
    <tr><td class="lbl">措施完成情况</td><td>{e(rec['done'])}</td></tr>
    <tr><td class="lbl">学生反馈</td><td>{e(rec['feedback'])}</td></tr>
    <tr><td class="lbl">二次交流安排</td><td>{e(rec['next'])}</td></tr>
  </table>

  <table class="signs"><tr>
    <td>教师签字：______________</td>
    <td>日期：____________</td>
    <td>学生签字：______________</td>
  </tr></table>

  <div class="foot">师生有约记录表</div>
</div>
</body>
</html>
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="从 JSON 直接生成师生有约记录表 HTML（仅标准库）")
    parser.add_argument("--data", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    payload = json.loads(args.data.read_text(encoding="utf-8-sig"))
    teacher = payload.get("teacher", "")
    date_cn = payload.get("date", "")
    grade = payload.get("class", "")
    place = payload.get("place", "")

    args.output.parent.mkdir(parents=True, exist_ok=True)
    for rec in payload["records"]:
        for key in ("goal", "core", "measures", "done", "feedback", "next"):
            if not rec.get(key):
                raise ValueError("Missing field: " + key)
        out = args.output if len(payload["records"]) == 1 else args.output.with_name(rec["file"].replace(".pdf", ".html"))
        out.write_text(build(rec, teacher, date_cn, grade, place), encoding="utf-8")
        print("built:", out)


if __name__ == "__main__":
    main()
