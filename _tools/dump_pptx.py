# -*- coding: utf-8 -*-
"""Dump structure/text of a pptx for analysis."""
import sys
from pptx import Presentation
from pptx.util import Emu

path = sys.argv[1]
prs = Presentation(path)
print(f"Slide size: {prs.slide_width} x {prs.slide_height} EMU = {Emu(prs.slide_width).inches:.2f} x {Emu(prs.slide_height).inches:.2f} in")
print(f"Num slides: {len(prs.slides)}")
print("=" * 80)

def shape_info(sh, indent=0):
    pad = "  " * indent
    t = sh.shape_type
    name = sh.name
    try:
        pos = f"L={Emu(sh.left).inches:.2f} T={Emu(sh.top).inches:.2f} W={Emu(sh.width).inches:.2f} H={Emu(sh.height).inches:.2f}"
    except Exception:
        pos = "pos=?"
    print(f"{pad}[{t}] '{name}' {pos}")
    if sh.has_text_frame:
        for p in sh.text_frame.paragraphs:
            txt = "".join(r.text for r in p.runs)
            if txt.strip():
                sizes = set()
                fonts = set()
                colors = set()
                bold = set()
                for r in p.runs:
                    if r.font.size: sizes.add(r.font.size.pt)
                    if r.font.name: fonts.add(r.font.name)
                    if r.font.bold is not None: bold.add(r.font.bold)
                    try:
                        if r.font.color and r.font.color.type is not None:
                            colors.add(str(r.font.color.rgb))
                    except Exception:
                        pass
                meta = f"sz={sizes} fn={fonts} b={bold} c={colors}" if (sizes or fonts) else ""
                print(f"{pad}    > {txt[:120]}  {meta}")
    if sh.shape_type == 19:  # table
        tbl = sh.table
        print(f"{pad}    TABLE {len(tbl.rows)}x{len(tbl.columns)}")
        for ri, row in enumerate(tbl.rows):
            cells = [c.text.replace('\n', '|')[:30] for c in row.cells]
            print(f"{pad}      row{ri}: {cells}")
    if sh.shape_type == 6:  # group
        for sub in sh.shapes:
            shape_info(sub, indent + 1)

for i, slide in enumerate(prs.slides):
    print(f"\n--- SLIDE {i+1} (layout: {slide.slide_layout.name}) ---")
    for sh in slide.shapes:
        shape_info(sh)
