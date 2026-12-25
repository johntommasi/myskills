# -*- coding: utf-8 -*-
"""从内容数据 JSON 直接生成「课前一研 · 课后一结」教学教研记录表 HTML（仅标准库）。

不依赖 reportlab、字体文件或 PDF 渲染器；浏览器打开即可查看，按 A3 横向打印。
栏目结构与工作区 `生成课前一研课后一结.py` 一致：表头（学科/年级/教研教师/
授课日期段/课时课型/课程章节/教研主题）、课前一研（教学任务、教学重难点表、
重难点突破方法）、课后一结（目标达成/缺憾点/创新改进/组员建议/组长总结）、
参加人员与记录人。

用法：
  python 生成课前一研课后一结HTML.py --data 内容.json --output 成品.html
"""
from __future__ import annotations

import argparse
import html
import json
from pathlib import Path


def e(value) -> str:
    return html.escape(str(value or ""), quote=True)


def rich(value) -> str:
    """内容数据中的 <b>、<br/> 是排版标记，保留为 HTML。"""
    return str(value or "")


CSS = r"""
@page { size: A3 landscape; margin: 14mm 17mm; }
* { box-sizing: border-box; }
body {
  margin: 0; padding: 16px 0; background: #eef0f2;
  font-family: "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", sans-serif;
  color: #172b4d; font-size: 11pt; line-height: 1.45;
}
.page {
  width: 420mm; min-height: 297mm; margin: 0 auto; padding: 14mm 17mm;
  background: #fff; box-shadow: 0 2px 12px rgba(0,0,0,.12);
}
h1 { margin: 0 0 3mm; text-align: center; font-size: 19pt; line-height: 1.3; font-weight: 600; color: #172b4d; }
table { width: 100%; border-collapse: collapse; margin: 0 0 2mm; }
td { border: .6px solid #687385; padding: 1.4mm 2mm; vertical-align: top; }
.lbl { background: #f3f6fa; font-weight: 600; text-align: center; white-space: nowrap; }
.meta td { padding: 1.2mm 1.8mm; }
.band { background: #17365d; color: #fff; font-weight: 600; text-align: center; font-size: 12.5pt; padding: 1.6mm; }
.subband { background: #f3f6fa; font-weight: 600; text-align: center; padding: 1.4mm; }
.center { text-align: center; }
.note { font-size: 9pt; color: #667085; margin: 2mm 0 0; }
@media print {
  body { background: #fff; padding: 0; font-size: 11pt; line-height: 1.4; }
  .page { width: auto; min-height: 0; margin: 0; padding: 0; box-shadow: none; }
  h1 { margin-bottom: 2mm; font-size: 18pt; }
  td { padding: 1mm 1.6mm; }
}
"""


def build(d: dict) -> str:
    # 内容较多时可用 JSON 的 scale（0.8—1.0）等比缩小打印字号，保证 A3 单页。
    scale = float(d.get("scale", 1.0))
    base_pt = round(11 * scale, 2)
    scale_css = f"""
  body {{ font-size: {base_pt}pt; }}
  @media print {{ body {{ font-size: {base_pt}pt; }} }}
"""
    diff_rows = "".join(
        f"<tr><td class='center'>{i}</td><td>{e(x['label'])}</td><td>{e(x['content'])}</td></tr>"
        for i, x in enumerate(d["difficulties"], 1)
    )
    refl_rows = "".join(
        f"<tr><td class='lbl'>{e(x['label'])}</td><td>{e(x['content'])}</td></tr>"
        for x in d["reflections"]
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(d.get('title','课前一研课后一结'))}</title>
<style>{CSS}{scale_css}</style>
</head>
<body>
<div class="page">
  <h1>课前一研 · 课后一结 教学教研记录表</h1>

  <table class="meta">
    <tr>
      <td class="lbl">学科</td><td>{e(d.get('subject','地理'))}</td>
      <td class="lbl">年级</td><td>{e(d.get('grade',''))}</td>
      <td class="lbl">教研教师</td><td>{e(d.get('teacher',''))}</td>
    </tr>
    <tr>
      <td class="lbl">授课日期段</td><td>{e(d.get('date_range',''))}</td>
      <td class="lbl">课时/课型</td><td>{e(d.get('class_type',''))}</td>
      <td class="lbl">课程章节</td><td>{e(d.get('chapters',''))}</td>
    </tr>
    <tr><td class="lbl">教研主题</td><td colspan="5">{e(d.get('theme',''))}</td></tr>
  </table>

  <table><tr><td class="band">课前一研　授课教师课前教研记录</td></tr></table>
  <table><tr><td>{rich(d.get('task',''))}</td></tr></table>
  <table><tr><td class="subband">教学重难点</td></tr></table>
  <table>
    <tr><td class="lbl center">序号</td><td class="lbl">教学重点/难点</td><td class="lbl">内容与研讨要点</td></tr>
    {diff_rows}
  </table>
  <table><tr><td>{rich(d.get('strategy',''))}</td></tr></table>

  <table><tr><td class="band">课后一结　授课教师课后教学复盘</td></tr></table>
  <table>{refl_rows}</table>

  <table>
    <tr>
      <td class="lbl">参加人员</td><td>{e(d.get('participants',''))}</td>
      <td class="lbl">记录人</td><td>{e(d.get('recorder',''))}</td>
    </tr>
  </table>
</div>
</body>
</html>
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="从 JSON 直接生成课前一研课后一结 HTML（仅标准库）")
    parser.add_argument("--data", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    d = json.loads(args.data.read_text(encoding="utf-8-sig"))
    for key in ("theme", "task", "difficulties", "strategy", "reflections"):
        if not d.get(key):
            raise ValueError("Missing field: " + key)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(build(d), encoding="utf-8")
    print("built:", args.output)


if __name__ == "__main__":
    main()
