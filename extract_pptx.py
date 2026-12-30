# -*- coding: utf-8 -*-
import io
from pptx import Presentation

path = r"C:\Users\LEGION\Desktop\答辩PPT_就业管理系统_第22组.pptx"
out = r"C:\Users\LEGION\web-summarizer\pptx_text.txt"
prs = Presentation(path)

def shape_text(shape):
    texts = []
    if shape.shape_type == 6:  # group
        for s in shape.shapes:
            texts.append(shape_text(s))
        return "\n".join(t for t in texts if t)
    if shape.has_text_frame:
        t = shape.text_frame.text
        if t.strip():
            texts.append(t)
    if shape.has_table:
        for row in shape.table.rows:
            cells = [c.text.strip() for c in row.cells]
            texts.append(" | ".join(cells))
    return "\n".join(t for t in texts if t)

buf = io.StringIO()
for i, slide in enumerate(prs.slides, 1):
    buf.write(f"\n{'='*70}\nSLIDE {i}\n{'='*70}\n")
    for shape in slide.shapes:
        txt = shape_text(shape)
        if txt:
            buf.write(txt + "\n")
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text
        if notes.strip():
            buf.write("---- NOTES ----\n" + notes + "\n")

with open(out, "w", encoding="utf-8") as f:
    f.write(buf.getvalue())
print("done, total slides:", len(prs.slides._sldIdLst))