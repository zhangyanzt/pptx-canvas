#!/usr/bin/env python3
"""
Compile official ECMA-376 Part 1 Annex D `presetShapeDefinitions.xml`
into the compact `data/preset-shapes.json` table consumed by `pptx-canvas`.

Usage:
    python3 scripts/compile-preset-shapes.py <path-to-presetShapeDefinitions.xml> [output.json]
"""

import json
import sys
import xml.etree.ElementTree as ET

NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
FILL_CODE = {
    "norm": 0,
    "none": 1,
    "darken": 2,
    "darkenLess": 3,
    "lighten": 4,
    "lightenLess": 5,
}


def tag(name: str) -> str:
    return f"{{{NS}}}{name}"


def esc_arg(val: str) -> str:
    return val.replace(" ", "|") if " " in val else val


def compile_shapes(src_xml: str, out_json: str) -> int:
    tree = ET.parse(src_xml)
    root = tree.getroot()
    shapes = {}

    for sh in root:
        name = sh.tag.split("}")[-1]
        av = []
        av_lst = sh.find(tag("avLst"))
        if av_lst is not None:
            for gd in av_lst.findall(tag("gd")):
                fmla = gd.attrib.get("fmla", "")
                if fmla.startswith("val "):
                    fmla = fmla[4:]
                av.append(f"{gd.attrib['name']}={fmla}")

        gd_list = []
        gd_lst = sh.find(tag("gdLst"))
        if gd_lst is not None:
            for g in gd_lst.findall(tag("gd")):
                gd_list.append(f"{g.attrib['name']}={g.attrib['fmla']}")

        rect_el = sh.find(tag("rect"))
        rect = None
        if rect_el is not None:
            r = [
                rect_el.attrib.get("l", "l"),
                rect_el.attrib.get("t", "t"),
                rect_el.attrib.get("r", "r"),
                rect_el.attrib.get("b", "b"),
            ]
            if r != ["l", "t", "r", "b"]:
                rect = " ".join(r)

        paths = []
        path_lst = sh.find(tag("pathLst"))
        if path_lst is not None:
            for p in path_lst.findall(tag("path")):
                cmds = []
                for c in p:
                    ln = c.tag.split("}")[-1]
                    if ln == "moveTo":
                        pt = c.find(tag("pt"))
                        cmds.append(f"M {pt.attrib['x']} {pt.attrib['y']}")
                    elif ln == "lnTo":
                        pt = c.find(tag("pt"))
                        cmds.append(f"L {pt.attrib['x']} {pt.attrib['y']}")
                    elif ln == "cubicBezTo":
                        pts = c.findall(tag("pt"))
                        cmds.append("C " + " ".join(f"{pt.attrib['x']} {pt.attrib['y']}" for pt in pts))
                    elif ln == "quadBezTo":
                        pts = c.findall(tag("pt"))
                        cmds.append("Q " + " ".join(f"{pt.attrib['x']} {pt.attrib['y']}" for pt in pts))
                    elif ln == "arcTo":
                        cmds.append(
                            f"A {esc_arg(c.attrib['wR'])} {esc_arg(c.attrib['hR'])} "
                            f"{esc_arg(c.attrib['stAng'])} {esc_arg(c.attrib['swAng'])}"
                        )
                    elif ln == "close":
                        cmds.append("Z")
                if not cmds:
                    continue

                w = p.attrib.get("w")
                h = p.attrib.get("h")
                fill = FILL_CODE.get(p.attrib.get("fill", "norm"), 0)
                stroke = 0 if p.attrib.get("stroke") in ("false", "0") else 1
                entry = [";".join(cmds)]
                if fill != 0 or stroke != 1 or w or h:
                    entry.append(fill)
                    entry.append(stroke)
                    if w or h:
                        entry.append(int(w) if w else 0)
                        entry.append(int(h) if h else 0)
                paths.append(entry)

        if not paths:
            continue

        item = [",".join(av), ",".join(gd_list), paths]
        if rect:
            item.append(rect)
        shapes[name] = item

    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(shapes, f, separators=(",", ":"), ensure_ascii=True)
    return len(shapes)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 scripts/compile-preset-shapes.py <presetShapeDefinitions.xml> [data/preset-shapes.json]")
        sys.exit(1)
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else "data/preset-shapes.json"
    count = compile_shapes(src, out)
    print(f"Compiled {count} ECMA-376 preset shapes -> {out}")
