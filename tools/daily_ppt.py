#!/usr/bin/env python3
"""日報投影片產生器:python3 tools/daily_ppt.py 日報.json 輸出.pptx

資料不進儲存庫(公開的),只有這支程式在這裡。JSON 長這樣:
{
  "date": "2026-12-18", "weekday": "五",
  "tag":     "化銅保養日",   (可省略;封面日期下面一行,講今天是什麼日子)
  "notes":   [{"title": "要注意的事", "body": "為什麼、建議怎麼做"}],
  "done":    ["今天完成的一件事", ...],
  "new":     {"工作": ["..."], "待維修": ["..."]},
  "sched":   ["12/21 掛籃回廠(宜昇)", ...],
  "carry":   ["今天到期沒做、移到明天的"],
  "tomorrow":["明天要做的、行事曆"],
  "source":  "資料來源那一行"
}
空的段落不出投影片。一欄排不下排兩欄,兩欄也滿才接到下一頁。
"""
import json, sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

FONT = 'Noto Sans TC'
INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
BG = RGBColor(0xF7, 0xF7, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C = {  # 每一段一個顏色,跟 app 的語意一致:紅=要注意、綠=完成、藍=新增、琥珀=拖到的
    'note': RGBColor(0xC2, 0x41, 0x0C), 'done': RGBColor(0x15, 0x80, 0x3D),
    'new': RGBColor(0x1D, 0x4E, 0xD8), 'carry': RGBColor(0xB4, 0x53, 0x09),
    'tom': RGBColor(0x6D, 0x28, 0xD9),
}
W, H = Inches(13.333), Inches(7.5)


def tb(sl, x, y, w, h, text, size, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = sl.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    lines = text if isinstance(text, list) else [text]
    for i, t in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = t
        r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = FONT
    return box


def rect(sl, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    s = sl.shapes.add_shape(shape, x, y, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def page(prs, title, color, sub=''):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = BG
    rect(sl, 0, 0, Inches(0.25), H, color)
    tb(sl, Inches(0.7), Inches(0.45), Inches(9), Inches(0.9), title, 36, INK, True)
    if sub:
        tb(sl, Inches(9.3), Inches(0.6), Inches(3.5), Inches(0.6), sub, 16, MUTED, align=PP_ALIGN.RIGHT)
    return sl


def chunks(lst, n):
    return [lst[i:i + n] for i in range(0, len(lst), n)] or [[]]


def list_pages(prs, title, color, items, sub):
    """一行一件事,左邊一顆色點。照高度排:先排左欄,滿了排右欄,兩欄都滿才換頁。"""
    TOP, BOT, ITEM, HEAD = 1.6, 6.75, 0.66, 0.56
    one_col = sum(HEAD if isinstance(i, dict) else ITEM for i in items) <= BOT - TOP
    colw = 11.6 if one_col else 5.75
    pages, cur, col, y = [], [], 0, TOP
    for it in items:
        h = HEAD if isinstance(it, dict) else ITEM
        if y + h > BOT:
            col, y = col + 1, TOP
            if col > 1 or one_col:
                pages.append(cur); cur, col = [], 0
        cur.append((it, col, y)); y += h
    pages.append(cur)
    for k, part in enumerate(pages):
        t = title + (f'({k + 1}/{len(pages)})' if len(pages) > 1 else '')
        sl = page(prs, t, color, sub)
        for it, col, y in part:
            x = 0.9 + col * 6.0
            if isinstance(it, dict):  # 分組標題(例如「工作」「待維修」)
                tb(sl, Inches(x), Inches(y), Inches(colw), Inches(HEAD), it['head'], 18, it.get('color', color), True)
                continue
            rect(sl, Inches(x + 0.05), Inches(y + 0.2), Inches(0.16), Inches(0.16), color, MSO_SHAPE.OVAL)
            tb(sl, Inches(x + 0.45), Inches(y), Inches(colw - 0.5), Inches(ITEM), it, 22, INK)


def build(d, out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    date = d['date']; md = date[5:].replace('-', '/').lstrip('0')
    sub = f'{date}({d.get("weekday", "")})'

    # 封面:日期 + 四個數字,一眼知道今天的量
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = INK
    tb(sl, Inches(0.8), Inches(0.9), Inches(11), Inches(0.6), '工作日報', 24, RGBColor(0xCB, 0xD5, 0xE1))
    tb(sl, Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.4), f'{md}({d.get("weekday", "")})', 66, WHITE, True)
    if d.get('tag'):
        tb(sl, Inches(0.8), Inches(2.95), Inches(11.5), Inches(0.7), d['tag'], 28, RGBColor(0xFB, 0xBF, 0x24), True)
    nnew = sum(len(v) for v in d.get('new', {}).values())
    stats = [('完成', len(d.get('done', [])), C['done']), ('新增', nnew, C['new']),
             ('移到明天', len(d.get('carry', [])), C['carry']), ('要注意', len(d.get('notes', [])), C['note'])]
    for i, (lab, n, col) in enumerate(stats):
        x = Inches(0.8 + i * 3.0)
        rect(sl, x, Inches(3.9), Inches(2.7), Inches(2.3), WHITE, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.08
        rect(sl, x, Inches(3.9), Inches(2.7), Inches(0.14), col)
        tb(sl, x, Inches(4.15), Inches(2.7), Inches(1.2), str(n), 60, col, True, PP_ALIGN.CENTER)
        tb(sl, x, Inches(5.4), Inches(2.7), Inches(0.6), lab, 20, INK, False, PP_ALIGN.CENTER)

    # 要注意放最前面:日報的價值在使用者自己沒注意到的事
    notes = d.get('notes', [])
    for k, part in enumerate(chunks(notes, 4) if notes else []):  # 4 條以內一頁看完
        sl = page(prs, '要注意' + (f'({k + 1})' if len(notes) > 4 else ''), C['note'], sub)
        y = Inches(1.55)
        hgt = Inches(1.75 if len(part) <= 3 else 1.36)
        top = Inches(0.15 if len(part) <= 3 else 0.08)
        gap = Inches(0.2 if len(part) <= 3 else 0.12)
        for j, n in enumerate(part):
            card = rect(sl, Inches(0.7), y, Inches(11.9), hgt, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE)
            card.adjustments[0] = 0.06
            rect(sl, Inches(0.7), y, Inches(0.12), hgt, C['note'])
            num = k * 4 + j + 1
            tb(sl, Inches(1.0), y + top, Inches(0.7), Inches(0.8), str(num), 32, C['note'], True)
            tb(sl, Inches(1.7), y + top, Inches(10.7), Inches(0.6), n['title'], 24, INK, True)
            tb(sl, Inches(1.7), y + top + Inches(0.55), Inches(10.7), hgt - top - Inches(0.6), n.get('body', ''), 17, MUTED)
            y += hgt + gap

    if d.get('done'):
        list_pages(prs, f'今天完成 {len(d["done"])} 件', C['done'], d['done'], sub)

    rows = []
    for g, l in d.get('new', {}).items():
        if l:
            rows.append({'head': f'{g}({len(l)})'}); rows += l
    if d.get('sched'):
        rows.append({'head': '排程(以後的事)'}); rows += d['sched']
    if rows:
        list_pages(prs, '今天新增', C['new'], rows, sub)

    rows = []
    if d.get('carry'):
        rows.append({'head': '今天到期沒做 → 移到明天', 'color': C['carry']}); rows += d['carry']
    if d.get('tomorrow'):
        rows.append({'head': '明天'}); rows += d['tomorrow']
    if rows:
        list_pages(prs, '明天', C['tom'], rows, sub)

    if d.get('source'):  # 最後一頁的頁尾寫資料來源
        s = prs.slides[-1]
        tb(s, Inches(0.7), Inches(6.95), Inches(12), Inches(0.4), '資料來源:' + d['source'], 12, MUTED)
    prs.save(out)


if __name__ == '__main__':
    build(json.load(open(sys.argv[1], encoding='utf-8')), sys.argv[2])
