"""Optional offline Graphviz renderer for explicit process flow DSL.

Uses the existing parsed/validated graph; does not infer nodes or edges.
Outputs audited PNG and layout metadata. No runtime dependency installation.
"""
from collections import Counter
from io import BytesIO
import json
import shutil
import subprocess
import re
from PIL import Image

SHAPES = {"process": "box", "decision": "diamond", "terminator": "oval",
          "event": "ellipse", "data": "parallelogram", "subprocess": "box3d"}
STYLES = {"solid", "dashed", "dotted", "bold"}
FONT_SIZE = 11.0


def _quoted(text):
    return json.dumps(str(text), ensure_ascii=False)


def _wrap(text, width):
    """Wrap only at whitespace; keep parenthesized phrases and IDs intact."""
    lines = []
    for line in text.split("\n"):
        words = re.findall(r"\([^()\n]*\)\S*|\S+", line)
        current = ""
        for word in words:
            if current and len(current)+1+len(word) > width:
                lines.append(current)
                current = word
            else:
                current = (current + " " + word).lstrip()
        lines.append(current)
    return "\n".join(("\u200f" + line) if re.search(r"[\u0600-\u06ff]", line) else line for line in lines)


def build_dot(spec, font):
    if spec["type"] != "process_flow" or spec["direction"] not in {"TB", "LR"}:
        raise ValueError("unsupported Graphviz graph type/direction")
    if spec["groups"] or spec["lanes"] or spec["notes"]:
        raise ValueError("groups, lanes and notes are not yet supported by Graphviz process renderer")
    nodes, edges = spec["nodes"], spec["edges"]
    if not nodes or not edges or len(nodes) > 80 or len(edges) > 200:
        raise ValueError("graph size outside initial renderer limits")
    if sum(len(item["label"]) for item in nodes + edges) > 12000:
        raise ValueError("graph labels exceed initial renderer limit")
    if any(n["shape"] not in SHAPES or n["rank"] is not None or n["attrs"] for n in nodes):
        raise ValueError("unsupported node shape/rank/attribute")
    if any(e["kind"] != "directed" or e["style"] not in STYLES or e["attrs"] for e in edges):
        raise ValueError("unsupported edge semantics")
    ids = {n["id"]: f"n{i}" for i,n in enumerate(nodes)}
    if len(ids) != len(nodes):
        raise ValueError("duplicate node ID")
    duplicates = {label for label,count in Counter(n["label"] for n in nodes).items() if count > 1}
    lines = ["digraph DPE {", f'graph [rankdir={spec["direction"]}, bgcolor="white", pad="0.06", nodesep="0.22", ranksep="0.27", splines=polyline, outputorder=edgesfirst, dpi=220];',
             f'node [fontname={_quoted(font)}, fontsize={FONT_SIZE}, style="filled", color="#526273", fillcolor="#F1F5F9", penwidth=1.0, margin="0.10,0.055", height="0.28"];',
             f'edge [fontname={_quoted(font)}, fontsize={FONT_SIZE}, color="#526273", fontcolor="#172B4D", arrowsize="0.65", penwidth=1.0];']
    expected_nodes = {}
    expected_edges = {}
    for i,n in enumerate(nodes):
        name = ids[n["id"]]
        label = n["label"] + (f"\n[{n['id']}]" if n["label"] in duplicates else "")
        limit = 26 if n["shape"] == "decision" else 42
        label = _wrap(label, limit if spec["direction"] == "TB" else min(limit, 25))
        shape = SHAPES[n["shape"]]
        fill = "#FFF2CC" if n["shape"] == "decision" else ("#E2EFDA" if n["shape"] == "terminator" else "#F1F5F9")
        lines.append(f'{name} [id="dpe_n{i}", label={_quoted(label)}, shape={shape}, fillcolor="{fill}"];')
        expected_nodes[f"dpe_n{i}"] = (name, label, shape)
    for i,e in enumerate(edges):
        a,b = ids[e["source"]],ids[e["target"]]
        label = _wrap(e["label"], 24)
        if label:
            label = "  " + label + "  "
        lines.append(f'{a} -> {b} [id="dpe_e{i}", label={_quoted(label)}, style={e["style"]}];')
        expected_edges[f"dpe_e{i}"] = (a,b,label,e["style"])
    lines.append("}")
    return "\n".join(lines), expected_nodes, expected_edges


def _run(dot, payload, output_format):
    result = subprocess.run([dot, "-T" + output_format], input=payload.encode("utf-8"),
                            capture_output=True, timeout=30, check=False)
    if result.returncode != 0:
        raise RuntimeError("Graphviz failed: " + result.stderr.decode("utf-8", "replace")[:600])
    return result.stdout


def _layout_label(value):
    return value.replace("\\n", "\n")


def audit_layout(layout, nodes, edges):
    objects = layout.get("objects", [])
    names = {obj["_gvid"]:obj["name"] for obj in objects}
    seen_nodes,seen_edges = {},{}
    boxes = []
    for obj in objects:
        ident = obj.get("id")
        if ident in seen_nodes or ident not in nodes or "pos" not in obj:
            raise ValueError("unexpected, duplicate or unpositioned Graphviz node")
        seen_nodes[ident] = (obj["name"], _layout_label(obj.get("label", "")), obj.get("shape"))
        x,y = map(float,obj["pos"].split(","))
        w,h = float(obj["width"])*72, float(obj["height"])*72
        boxes.append((ident,x-w/2,y-h/2,x+w/2,y+h/2))
    for i,(ident,x0,y0,x1,y1) in enumerate(boxes):
        for other,a0,b0,a1,b1 in boxes[i+1:]:
            if min(x1,a1)-max(x0,a0)>0.5 and min(y1,b1)-max(y0,b0)>0.5:
                raise ValueError(f"overlapping node bounds: {ident}, {other}")
    for edge in layout.get("edges", []):
        ident = edge.get("id")
        if ident in seen_edges or ident not in edges or not edge.get("pos") or not edge.get("_hdraw_"):
            raise ValueError("unexpected, duplicate or missing arrow geometry")
        if edge.get("label") and not edge.get("lp"):
            raise ValueError("missing edge label position")
        seen_edges[ident] = (names[edge["tail"]],names[edge["head"]],_layout_label(edge.get("label", "")),edge.get("style", "solid"))
    if seen_nodes != nodes or seen_edges != edges:
        raise ValueError("Graphviz layout differs from the explicit graph")
    return {"nodes":len(seen_nodes),"edges":len(seen_edges),"labels":sum(bool(e[2]) for e in seen_edges.values())}


def render(spec, font, max_width, max_height):
    dot = shutil.which("dot")
    if not dot:
        raise RuntimeError("optional Graphviz dot executable is not on PATH")
    payload,nodes,edges = build_dot(spec,font)
    layout = json.loads(_run(dot,payload,"json"))
    counts = audit_layout(layout,nodes,edges)
    png = _run(dot,payload,"png:cairo")
    with Image.open(BytesIO(png)) as image:
        image.verify()
    with Image.open(BytesIO(png)) as image:
        width,height = image.size
    if width <= 0 or height <= 0 or width*height > 30_000_000:
        raise ValueError("invalid or excessively large diagram image")
    natural_w,natural_h = width/220,height/220
    scale = min(1.0,max_width/natural_w,max_height/natural_h)
    if FONT_SIZE*scale < 8.0:
        raise ValueError("diagram would require text below 8 pt to fit one page")
    return {"png":png,"width":natural_w*scale,"height":natural_h*scale,
            "effective_font_pt":round(FONT_SIZE*scale,2),"counts":counts,
            "pixel_size":[width,height],"font":font}
