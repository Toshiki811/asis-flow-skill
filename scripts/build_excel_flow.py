#!/usr/bin/env python3
"""build_excel_flow.py — 書き出した業務フローの図（draw.io）を、同じ見た目の Excel の図形に写す（納品する業務フローは、この Excel。もとの draw.io も一緒に渡す）。

  python3 scripts/build_excel_flow.py -w <作業フォルダ>          # out/業務フロー_as-is.xlsx（draw.io の 1 ページ＝1 シート）

画像を貼るのではなく、Excel の図形とコネクタで描く（箱を動かすと、つないだ線が付いてくる。文字・色も Excel で直せる）。
  箱・判断・帳票・別ページの箱・レーン・確認事項・出典・合流の矢印: 図形。draw.io の 1px を 1pt に写す（字の大きさも同じ数）
  線: カギ線コネクタ。両端を、箱のつなぐ点（上・左・下・右）に付ける
  線またぎ: Excel には、交わる線を半円でまたぐ機能が無い。またぐ線を交点の手前で切り、半円の図形を挟んでつなぐ
  別ページへのリンク: シートへのハイパーリンク。マウスを乗せると出る出典・引用は、図形の代替テキストに入れる
  シートは 15pt の方眼。レーンの見出しまでを固定して表示し、1 ページに収めて印刷する
中身は .drawio だけから作る（フローを直すときは、flow.json・直しの一覧を直し、build_drawio.py のあとで、これを実行し直す）。
同じ図からは、いつも同じ中身になる。check_flow.py が図との違いを見る。deliver.py は、無い・図より古いときに図と一緒に書き出し直して、納品物に入れる。
"""
import argparse
import html
import html.parser
import io
import pathlib
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape, quoteattr

from build_drawio import LABEL_FONT, units
from common import FLOW_FIG, OUTPUT_FONT, work_dir
from flow_layout import crossings, simplify

PT = 12700                                                           # 1pt（＝draw.io の 1px）の EMU
CELL = 15 * PT                                                       # 方眼の 1 マス（15pt＝20px）
COL_WIDTH = 2.85546875                                               # 20px の列の幅（標準の字 Calibri 11 の幅 7px で数える）
ZOOM = 70
SITES = {"top": 0, "left": 1, "bottom": 2, "right": 3}               # 図形のつなぐ点の番号（四角・角丸・ひし形・自作の形）
ELLIPSE = {"top": 0, "left": 2, "bottom": 4, "right": 6}             # 楕円は 8 点
HAIR = PT // 4                                                       # 幅か高さが 0 のカギ線に与える、見えない幅
MODEL = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}"')
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def styles(text):
    """draw.io の style → dict。値の無い語（ellipse・text など）は {語: ""}"""
    return {k: v for k, _, v in (p.partition("=") for p in (text or "").split(";") if p)}


def blend(color, opacity):
    """白い紙の上に、不透明度 opacity（%）で塗ったときの色（重なる図形で、同じ色を作れるように、透明は使わない）"""
    c = [int(color.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(v * opacity / 100 + 255 * (1 - opacity / 100)):02X}" for v in c)


class Runs(html.parser.HTMLParser):
    """箱の文字（HTML）→ 行の並び [[(文字, 大きさ, 色, 太字), …], …]"""

    def __init__(self, size, color, bold):
        super().__init__(convert_charrefs=True)
        self.lines, self.stack = [[]], [(size, color, bold)]

    def handle_starttag(self, t, attrs):
        a, (size, color, bold) = dict(attrs), self.stack[-1]
        if t == "br":
            self.lines.append([])
            return
        m = re.search(r"font-size:\s*([0-9.]+)", a.get("style") or "")
        c = a.get("color") or (re.search(r"(?<![-\w])color:\s*(#[0-9A-Fa-f]{6})", a.get("style") or "") or [None, None])[1]
        self.stack.append((float(m.group(1)) if m else size, c or color, bold or t == "b"))

    def handle_endtag(self, t):
        if t != "br" and len(self.stack) > 1:
            self.stack.pop()

    def handle_data(self, d):
        if d:
            self.lines[-1].append((d, *self.stack[-1]))


class Cell:
    """draw.io のセル 1 つ（箱か線）。rect は、ページの上の [x, y, 幅, 高さ]"""

    def __init__(self, el, obj):
        o = obj if obj is not None else el
        self.id, self.value = o.get("id"), (o.get("label") if obj is not None else el.get("value")) or ""
        self.link, self.tip = o.get("link"), o.get("tooltip") or ""
        self.style, self.parent = styles(el.get("style")), el.get("parent")
        self.edge, self.source, self.target = el.get("edge") == "1", el.get("source"), el.get("target")
        g = el.find("mxGeometry")
        num = lambda e, k: float(e.get(k) or 0) if e is not None else 0.0
        self.geo = [num(g, k) for k in ("x", "y", "width", "height")]
        off = g.find("mxPoint[@as='offset']") if g is not None else None
        self.offset = (num(off, "x"), num(off, "y")) if off is not None else None
        self.points = [(num(p, "x"), num(p, "y")) for p in g.findall("Array/mxPoint")] if g is not None else []
        self.rect = None

    def num(self, k, d):
        try:
            return float(self.style.get(k, d))
        except ValueError:
            return d


def cells_of(diagram):
    out = {}
    for el in diagram.find("mxGraphModel/root"):
        c = el if el.tag == "mxCell" else el.find("mxCell")
        if c is not None and (c.get("vertex") == "1" or c.get("edge") == "1"):
            x = Cell(c, None if c is el else el)
            out[x.id] = x
    for x in out.values():
        if not x.edge and x.parent == "1":                           # 線の子（合流の矢印）の位置は、線の道から決める
            x.rect = list(x.geo)
    return out


def path_of(e, cells):
    """線の折れ点（両端を含む）と、両端の辺の名前"""
    a, b = cells[e.source].rect, cells[e.target].rect
    mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)

    def end(r, kx, ky, other):
        if kx in e.style:
            fx, fy = float(e.style[kx]), float(e.style[ky])
        else:                                                        # つなぐ所の指定が無い線（隣どうしの資料の関係）: 相手に向いた辺の真ん中
            (x, y), (ox, oy) = mid(r), other
            fx, fy = ((1 if ox > x else 0), 0.5) if abs(ox - x) >= abs(oy - y) else (0.5, (1 if oy > y else 0))
        side = "left" if fx == 0 else "right" if fx == 1 else "top" if fy == 0 else "bottom"
        return (r[0] + r[2] * fx, r[1] + r[3] * fy), side
    p, sa = end(a, "exitX", "exitY", e.points[0] if e.points else mid(b))
    q, sb = end(b, "entryX", "entryY", e.points[-1] if e.points else mid(a))
    pts = [p, *e.points, q]
    full = [pts[0]]
    for s, t in zip(pts, pts[1:]):                                   # 斜めになる所は、横・縦に直す
        if abs(s[0] - t[0]) > 0.3 and abs(s[1] - t[1]) > 0.3:
            full.append((t[0], s[1]))
        full.append(t)
    return simplify(full), sa, sb


def along(pts, d):
    """折れ線の始まりから、長さ d の点"""
    for a, b in zip(pts, pts[1:]):
        n = abs(b[0] - a[0]) + abs(b[1] - a[1])
        if d <= n and n:
            return a[0] + (b[0] - a[0]) * d / n, a[1] + (b[1] - a[1]) * d / n
        d -= n
    return pts[-1]


def length(pts):
    return sum(abs(b[0] - a[0]) + abs(b[1] - a[1]) for a, b in zip(pts, pts[1:]))


class Sheet:
    """draw.io の 1 ページ → シート 1 枚の図形"""

    def __init__(self, diagram, name, sheets):
        self.name, self.sheets, self.cells = name, sheets, cells_of(diagram)
        self.xml, self.links, self.ids, self.n = [], [], {}, 1       # ids: draw.io の id → 図形の番号
        lanes = [c for i, c in self.cells.items() if re.fullmatch(r"lane-.*-c", i or "")]
        boxes = [c.rect for c in self.cells.values() if c.rect and not c.id.startswith("anchor-")]
        x0, y0 = min(r[0] for r in boxes), min(r[1] for r in boxes)
        self.split = None                                            # レーンの見出しの下の行（ここまでを固定して表示する）
        self.dx = 15 - x0
        self.dy = 15 - y0
        if lanes:                                                    # レーンの中身の上端を、方眼の境にそろえる
            top = lanes[0].rect[1]
            rows = -(-(top - y0 + 8) // 15)
            self.dy, self.split = rows * 15 - top, int(rows)
        self.paths = {}
        for c in self.cells.values():
            if c.edge and c.source in self.cells and c.target in self.cells:
                self.paths[c.id] = path_of(c, self.cells)
        self.stats = {"shapes": 0, "connectors": 0, "glued": 0, "jumps": 0}
        self.build()
        ends = [(c.rect[0] + c.rect[2], c.rect[1] + c.rect[3]) for c in self.cells.values() if c.rect]
        self.cols, self.rows = (int(-(-(max(e[i] for e in ends) + d + 8) // 15)) for i, d in ((0, self.dx), (1, self.dy)))

    # ---- 部品 ----

    def emu(self, x, y):
        return round((x + self.dx) * PT), round((y + self.dy) * PT)

    def anchor(self, x0, y0, x1, y1, body):
        at = lambda t, x, y: (f"<xdr:{t}><xdr:col>{x // CELL}</xdr:col><xdr:colOff>{x % CELL}</xdr:colOff>"
                              f"<xdr:row>{y // CELL}</xdr:row><xdr:rowOff>{y % CELL}</xdr:rowOff></xdr:{t}>")
        self.xml.append(f"<xdr:twoCellAnchor>{at('from', x0, y0)}{at('to', x1, y1)}{body}<xdr:clientData/></xdr:twoCellAnchor>")

    def head(self, name, tip="", link=None):
        self.n += 1
        inner = ""
        if link:
            self.links.append(link)
            inner = f'<a:hlinkClick xmlns:r="{REL}" r:id="rId{len(self.links)}"/>'
        return self.n, f"<xdr:cNvPr id=\"{self.n}\" name={quoteattr(name[:120])}" + (f" descr={quoteattr(tip)}" if tip else "") + (f">{inner}</xdr:cNvPr>" if inner else "/>")

    @staticmethod
    def line(color, width, tail=""):
        if color in (None, "none"):
            return "<a:ln><a:noFill/></a:ln>"
        return f'<a:ln w="{round(width * PT)}"><a:solidFill><a:srgbClr val="{color.lstrip("#").upper()}"/></a:solidFill><a:miter lim="800000"/>{tail}</a:ln>'

    def shape(self, name, rect, geom, fill, line, text="", tip="", link=None, box=False):
        """図形 1 つ。rect は draw.io の位置。図形の番号を返す"""
        (x, y), (x1, y1) = self.emu(rect[0], rect[1]), self.emu(rect[0] + rect[2], rect[1] + rect[3])
        n, head = self.head(name, tip, link)
        paint = f'<a:solidFill><a:srgbClr val="{fill.lstrip("#").upper()}"/></a:solidFill>' if fill not in (None, "none") else "<a:noFill/>"
        self.anchor(x, y, x1, y1, f'<xdr:sp macro="" textlink=""><xdr:nvSpPr>{head}<xdr:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if box else ""}/></xdr:nvSpPr>'
                    f'<xdr:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{x1 - x}" cy="{y1 - y}"/></a:xfrm>{geom}{paint}{line}</xdr:spPr>{text}</xdr:sp>')
        self.stats["shapes"] += 1
        return n

    def text(self, c, value=None, style=None, pad=2, wrap=None):
        """図形の中の文字"""
        st = style if style is not None else c.style
        size, bold = float(st.get("fontSize", 12)), st.get("fontStyle", "0") in ("1", "3", "5", "7")
        p = Runs(size, st.get("fontColor", "#000000"), bold)
        p.feed(c.value if value is None else value)
        if not any(p.lines):
            return ""
        under = ' u="sng"' if st.get("fontStyle") in ("4", "5", "6", "7") else ""
        algn = {"left": "l", "right": "r"}.get(st.get("align"), "ctr")
        face = f'<a:latin typeface="{OUTPUT_FONT}"/><a:ea typeface="{OUTPUT_FONT}"/>'
        out = []
        for ln in p.lines:
            big = max([r[1] for r in ln] or [size])
            prop = lambda t, r: (f'<a:{t} lang="ja-JP" altLang="en-US" sz="{round(r[1] * 100)}" b="{int(r[3])}"{under}><a:solidFill><a:srgbClr val="{r[2].lstrip("#").upper()}"/>'
                                 f'</a:solidFill>{face}</a:{t}>')
            out.append(f'<a:p><a:pPr algn="{algn}"><a:lnSpc><a:spcPts val="{round(big * 120)}"/></a:lnSpc></a:pPr>'
                       + "".join(f"<a:r>{prop('rPr', r)}<a:t>{escape(r[0])}</a:t></a:r>" for r in ln) + ("" if ln else prop("endParaRPr", ("", size, "#000000", False))) + "</a:p>")
        left, top = pad + float(st.get("spacingLeft", 0)), pad + float(st.get("spacingTop", 0))
        if wrap is None:
            wrap = st.get("whiteSpace") == "wrap"
        vert = {"top": "t", "bottom": "b"}.get(st.get("verticalAlign"), "ctr")
        return (f'<xdr:txBody><a:bodyPr vertOverflow="overflow" horzOverflow="overflow" wrap="{"square" if wrap else "none"}" lIns="{round(left * PT)}" tIns="{round(top * PT)}" '
                f'rIns="{round(pad * PT)}" bIns="{round(pad * PT)}" rtlCol="0" anchor="{vert}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{"".join(out)}</xdr:txBody>')

    @staticmethod
    def preset(name, **adj):
        return f'<a:prstGeom prst="{name}"><a:avLst>' + "".join(f'<a:gd name="{k}" fmla="val {v}"/>' for k, v in adj.items()) + "</a:avLst></a:prstGeom>"

    @staticmethod
    def custom(w, h, paths, sites=(("3cd4", "hc", "t"), ("cd2", "l", "vc"), ("cd4", "hc", "b"), ("0", "r", "vc"))):
        """自作の形。paths: [(塗り方, 中身)]・sites: つなぐ点（既定は、上・左・下・右の順）"""
        cx = "".join(f'<a:cxn ang="{a}"><a:pos x="{x}" y="{y}"/></a:cxn>' for a, x, y in sites)
        ps = "".join(f'<a:path w="{round(w * PT)}" h="{round(h * PT)}"{f" fill={chr(34)}{mode}{chr(34)}" if mode else ""}>{body}</a:path>' for mode, body in paths)
        return f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst>{cx}</a:cxnLst><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>{ps}</a:pathLst></a:custGeom>'

    @staticmethod
    def poly(pts, close=True):
        at = lambda p: f'<a:pt x="{round(p[0] * PT)}" y="{round(p[1] * PT)}"/>'
        return f"<a:moveTo>{at(pts[0])}</a:moveTo>" + "".join(f"<a:lnTo>{at(p)}</a:lnTo>" for p in pts[1:]) + ("<a:close/>" if close else "")

    # ---- 箱 ----

    def geometry(self, c):
        """draw.io の形 → (Excel の形, つなぐ点の番号)"""
        st, (_x, _y, w, h) = c.style, c.rect
        r = min(w, h) * 0.15                                         # 角の丸み（draw.io の既定）
        if st.get("absoluteArcSize") == "1":
            r = min(w / 2, h / 2, float(st.get("arcSize", 20)) / 2)
        if "ellipse" in st:
            return self.preset("ellipse"), ELLIPSE
        if "rhombus" in st:
            return self.preset("flowChartDecision"), SITES
        if "triangle" in st:
            at = {"east": ((0, 0), (w, h / 2), (0, h)), "west": ((w, 0), (0, h / 2), (w, h)), "south": ((0, 0), (w, 0), (w / 2, h)), "north": ((0, h), (w / 2, 0), (w, h))}
            return self.custom(w, h, [("", self.poly(at[st.get("direction", "east")]))], ()), SITES
        if st.get("shape") == "note":                                # 帳票: 右上の角を折った紙
            s = min(w, h, float(st.get("size", 12)))
            return self.custom(w, h, [("", self.poly(((0, 0), (w - s, 0), (w, s), (w, h), (0, h)))),
                                      ("darkenLess", self.poly(((w - s, 0), (w - s, s), (w, s))))]), SITES
        if st.get("shape") == "process":                             # 別ページの箱: 左右に縦線
            b, R = float(st.get("size", 0.1)) * w, round(r * PT)
            arc = lambda a: f'<a:arcTo wR="{R}" hR="{R}" stAng="{a}" swAng="5400000"/>'
            go = lambda x, y: f'<a:lnTo><a:pt x="{round(x * PT)}" y="{round(y * PT)}"/></a:lnTo>'
            body = f'<a:moveTo><a:pt x="0" y="{R}"/></a:moveTo>' + arc(10800000) + go(w - r, 0) + arc(16200000) + go(w, h - r) + arc(0) + go(r, h) + arc(5400000) + "<a:close/>"
            return self.custom(w, h, [("", body), ("none", self.poly(((b, 0), (b, h)), False) + self.poly(((w - b, 0), (w - b, h)), False))]), SITES
        if st.get("rounded") == "1":
            return self.preset("roundRect", adj=round(r / min(w, h) * 100000) if min(w, h) else 0), SITES
        return self.preset("rect"), SITES

    def box(self, c):
        st, op = c.style, c.num("opacity", 100)
        fill, stroke = st.get("fillColor", "#FFFFFF"), st.get("strokeColor", "#000000")
        if "triangle" in st:                                         # 合流の矢印: 線の子（位置は、線の上の割合＋ずらし）
            pts = self.paths[c.parent][0]
            x, y = along(pts, (c.geo[0] + 1) / 2 * length(pts))
            c.rect = [x + c.offset[0], y + c.offset[1], c.geo[2], c.geo[3]]
        if fill != "none":
            fill = blend(fill, op)
        if stroke != "none":
            stroke = blend(stroke, op)
        link = None
        if c.link and c.link.startswith("data:page/id,"):
            link = self.sheets.get(c.link.split(",", 1)[1])
        plain = re.sub(r"<[^>]+>", " ", html.unescape(c.value)).strip()
        name = f"{c.id} {plain}" if plain else c.id
        line = self.line(stroke, c.num("strokeWidth", 1))
        geom, sites = self.geometry(c)
        self.ids[c.id] = self.shape(name, c.rect, geom, fill, line, self.text(c, wrap=False if "rhombus" in st or "ellipse" in st else None),
                                    c.tip, link, box="text" in st)
        c.sites = sites

    # ---- 線 ----

    def jumps(self):
        """またぐ所: {線: [[始まりからの長さ, x, y, 半円の半径]]}。いつも、縦の線が横の線をまたぐ（draw.io の図も、縦の線がまたぐ順に書いてある）"""
        lines = {i: p[0] for i, p in self.paths.items() if self.cells[i].style.get("jumpStyle") == "arc"}
        out = {}
        for v, _h, x, y in crossings(lines):
            pts, d = lines[v], 0
            for a, b in zip(pts, pts[1:]):
                n = length([a, b])
                if abs(a[0] - b[0]) < 0.01 and abs(a[0] - x) < 0.01 and min(a[1], b[1]) <= y <= max(a[1], b[1]):
                    m = abs(y - a[1])
                    out.setdefault(v, {})[round(y, 1)] = [d + m, x, y, min(self.cells[v].num("jumpSize", 10) / 2, m, n - m)]   # 横の線が何本重なっていても、1 か所
                    break
                d += n
        out = {v: sorted(js.values()) for v, js in out.items()}
        least = {}                                                   # 同じ所でまたぐ線（合流したあとなど）は、同じ半円を使う
        for js in out.values():
            for p, q in zip(js, js[1:]):                             # 続けてまたぐ所が近いときは、半円を小さくして、重ねない
                if q[0] - p[0] < p[3] + q[3] and abs(p[1] - q[1]) < 0.01:
                    p[3] = q[3] = (q[0] - p[0]) / 2
            for _d, x, y, r in js:
                least[round(x, 1), round(y, 1)] = min(r, least.get((round(x, 1), round(y, 1)), r))
        return {v: [(d, x, y, least[round(x, 1), round(y, 1)]) for d, x, y, _r in js] for v, js in out.items()}

    def edges(self):
        """線を全部。またぐ所で切り、半円を挟む。同じ所を通る同じ線（合流したあと・分かれる前）で、切れ目からの部分が同じなら、1 本にする"""
        jumps, arcs, done = self.jumps(), {}, set()
        for i, (pts, sa, sb) in self.paths.items():
            c = self.cells[i]
            color, width = c.style.get("strokeColor", "#000000"), c.num("strokeWidth", 1)
            head = {"none": "", "open": "arrow"}.get(c.style.get("endArrow", "classic"), "triangle")
            a, b = self.cells[c.source], self.cells[c.target]
            start = (self.ids.get(a.id), getattr(a, "sites", SITES)[sa])
            name = f"線 {c.source}→{c.target}"
            whole, d0 = length(pts), 0
            for d, x, y, r in jumps.get(i, []):
                down = along(pts, d + r)[1] > along(pts, d - r)[1]
                key = (round(x, 1), round(y, 1), color)
                if key not in arcs:
                    R = round(r * PT)
                    half = f'<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:arcTo wR="{R}" hR="{R}" stAng="16200000" swAng="10800000"/>'
                    geom = self.custom(r, 2 * r, [("none", half)], (("16200000", "l", "t"), ("5400000", "l", "b")))
                    arcs[key] = self.shape(f"線またぎ {c.source}→{c.target}", [x, y - r, r, 2 * r], geom, None, self.line(color, width))
                    self.stats["jumps"] += 1
                self.piece(name, self.cut(pts, d0, d - r), start, (arcs[key], 0 if down else 1), color, width, "", done)
                start, d0 = (arcs[key], 1 if down else 0), d + r
            self.piece(name, self.cut(pts, d0, whole), start, (self.ids.get(b.id), getattr(b, "sites", SITES)[sb]), color, width, head, done)
            self.edge_text(c, pts)

    @staticmethod
    def cut(pts, d0, d1):
        """折れ線の、長さ d0 から d1 までの部分"""
        out, d = [along(pts, d0)], 0
        for a, b in zip(pts, pts[1:]):
            d += abs(b[0] - a[0]) + abs(b[1] - a[1])
            if d0 < d < d1:
                out.append(b)
        return simplify(out + [along(pts, d1)])

    def piece(self, name, pts, a, b, color, width, head, done):
        """カギ線 1 本。曲がりが 4 回までなら、コネクタ 1 本（bentConnector2〜5）。それより多い線は、途中に線と同じ色の点を挟んで、2 本にする。
        縦から始まる線は、Excel と同じく、横から始まる形を 90 度回して書く（図形の位置は、回したあとの見た目の四角。Excel が書いたファイルで確かめた決まり）"""
        if len(pts) < 2 or length(pts) < 0.05:
            return
        if len(pts) > 6:
            m = len(pts) // 2
            p = ((pts[m - 1][0] + pts[m][0]) / 2, (pts[m - 1][1] + pts[m][1]) / 2)
            dot = self.shape(f"{name} の中継", [p[0] - width / 2, p[1] - width / 2, width, width], self.preset("rect"), color, self.line(None, 0))
            level = abs(pts[m - 1][1] - pts[m][1]) < 0.01
            into = SITES[("left" if pts[m][0] > pts[m - 1][0] else "right") if level else ("top" if pts[m][1] > pts[m - 1][1] else "bottom")]
            self.piece(name, pts[:m] + [p], a, (dot, into), color, width, "", done)
            self.piece(name, [p] + pts[m:], (dot, into ^ 2), b, color, width, head, done)
            return
        key = (tuple((round(x, 1), round(y, 1)) for x, y in pts), color, width, head)
        if key in done and (a[0] in self.ids.values()) + (b[0] in self.ids.values()) < 2:
            return                                                   # またいだあとの共通の部分。箱から箱への線は、重なっても残す（つながりが消えないように）
        done.add(key)
        q = [self.emu(*p) for p in pts]
        up = len(pts) > 2 and abs(pts[0][0] - pts[1][0]) < 0.01      # 縦から始まる（2 点の直線は、回さない）
        size, back, adj = [0, 0], [False, False], {}                 # 横・縦の、大きさ・向き（右下へ向かうなら False）
        for k in (0, 1):
            size[k] = abs(q[-1][k] - q[0][k])
            if size[k] > HAIR:
                back[k] = q[-1][k] < q[0][k]
            elif len(pts) > 2:                                       # 始まりと終わりがそろっていて、途中だけ張り出す線: 見えない幅を与え、張り出しを比で書く
                size[k], back[k] = HAIR, next((p[k] < q[0][k] for p in q if abs(p[k] - q[0][k]) > HAIR), False)
        x, y = (min(q[0][k], q[0][k] + (-size[k] if back[k] else size[k])) for k in (0, 1))
        for n, p in enumerate(q[2:-1]):                              # 2 本めからあとの折れ目の位置。始まりの向き・直角の向きの順に、全体の長さに対する比
            k = (n % 2) ^ up
            adj[f"adj{n + 1}"] = round((q[n + 1][k] - q[0][k]) / size[k] * (-1 if back[k] else 1) * 100000)
        prst = "straightConnector1" if len(pts) == 2 else f"bentConnector{len(pts) - 1}"
        off, ext, flip = (x, y), size, back
        if up:                                                       # 回す前の四角は、真ん中が同じで、幅と高さが入れ替わる
            ext = [size[1], size[0]]
            off = (x + (size[0] - ext[0]) // 2, y + (size[1] - ext[1]) // 2)
            flip = [back[0] == back[1], False]
        turn = (f' rot="{5400000 if back[0] else 16200000}"' if up else "") + "".join(f' flip{"HV"[k]}="1"' for k in (0, 1) if flip[k])
        glue = "".join(f'<a:{t} id="{g[0]}" idx="{g[1]}"/>' for t, g in (("stCxn", a), ("endCxn", b)) if g[0])
        big = "lg" if width >= 2 else "med"
        tail = f'<a:tailEnd type="{head}" w="{big}" len="{big}"/>' if head else ""
        _n, hd = self.head(name)
        self.anchor(x, y, x + size[0], y + size[1], f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr>{hd}<xdr:cNvCxnSpPr>{glue}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm{turn}>'
                    f'<a:off x="{off[0]}" y="{off[1]}"/><a:ext cx="{ext[0]}" cy="{ext[1]}"/></a:xfrm>{self.preset(prst, **adj)}{self.line(color, width, tail)}</xdr:spPr></xdr:cxnSp>')
        self.stats["connectors"] += 1
        self.stats["glued"] += bool(a[0]) + bool(b[0])

    def edge_text(self, c, pts):
        """線のラベル（白い地の文字の箱）"""
        if not c.value:
            return
        size = c.num("fontSize", LABEL_FONT)
        w, h = units(html.unescape(c.value)) * size + 6, size * 1.2 + 2
        x, y = (pts[0][0] + c.offset[0], pts[0][1] + c.offset[1]) if c.offset else along(pts, length(pts) / 2)
        st = {"fontSize": f"{size:g}", "fontColor": c.style.get("fontColor", "#000000")}
        self.labels.append((f"ラベル {c.source}→{c.target}", [x - w / 2, y - h / 2, w, h], self.text(c, style=st, pad=0, wrap=False)))

    def build(self):
        self.labels = []
        late = lambda c: c.parent in self.paths or c.id.startswith("q-")   # 線の上に載せるもの: 合流の矢印・確認事項の番号
        boxes = [c for c in self.cells.values() if not c.edge and not c.id.startswith("anchor-")]
        for c in boxes:
            if not late(c):
                self.box(c)
        self.edges()
        for c in boxes:
            if late(c):
                self.box(c)
        for name, rect, text in self.labels:
            self.shape(name, rect, self.preset("rect"), "#FFFFFF", self.line(None, 0), text, box=True)

    # ---- 書く ----

    def drawing(self):
        return f"{HEAD}<xdr:wsDr {NS}>{''.join(self.xml)}</xdr:wsDr>"

    def drawing_rels(self):
        return f'{HEAD}<Relationships xmlns="{PKG}">' + "".join(
            f'<Relationship Id="rId{k}" Type="{REL}/hyperlink" Target={quoteattr("#" + quoted(t) + "!A1")}/>' for k, t in enumerate(self.links, 1)) + "</Relationships>"

    def sheet(self, active):
        pane = f'<pane ySplit="{self.split}" topLeftCell="A{self.split + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>' if self.split else ""
        wide = self.cols >= self.rows
        return (f'{HEAD}<worksheet xmlns="{MODEL}" xmlns:r="{REL}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1"/>'
                f'<sheetViews><sheetView showGridLines="0"{" tabSelected=" + chr(34) + "1" + chr(34) if active else ""} zoomScale="{ZOOM}" zoomScaleNormal="{ZOOM}" workbookViewId="0">{pane}</sheetView></sheetViews>'
                f'<sheetFormatPr defaultColWidth="{COL_WIDTH}" defaultRowHeight="15" customHeight="1"/><cols><col min="1" max="16384" width="{COL_WIDTH}" customWidth="1"/></cols><sheetData/>'
                f'<printOptions horizontalCentered="1"/><pageMargins left="0.3" right="0.3" top="0.3" bottom="0.3" header="0.1" footer="0.1"/>'
                f'<pageSetup paperSize="8" orientation="{"landscape" if wide else "portrait"}" fitToWidth="1" fitToHeight="1"/><drawing r:id="rId1"/></worksheet>')


def quoted(name):
    return "'" + name.replace("'", "''") + "'"


def col_name(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def sheet_names(diagrams):
    """ページの id → シートの名前（31 字まで。使えない字は除き、同じ名前には番号を付ける）"""
    out, seen = {}, set()
    for d in diagrams:
        base = re.sub(r"[\[\]:*?/\\]", "・", d.get("name") or "図").strip("'") or "図"
        name, k = base[:31], 1
        while name.lower() in seen:
            k += 1
            name = base[:31 - len(str(k)) - 1] + f"_{k}"
        seen.add(name.lower())
        out[d.get("id")] = name
    return out


def book(drawio):
    """.drawio → (xlsx の中身 bytes, シートの並び)"""
    diagrams = ET.fromstring(drawio.read_text(encoding="utf-8") if isinstance(drawio, pathlib.Path) else drawio).findall("diagram")
    names = sheet_names(diagrams)
    sheets = [Sheet(d, names[d.get("id")], names) for d in diagrams]
    n = range(1, len(sheets) + 1)
    area = "".join(f'<definedName name="_xlnm.Print_Area" localSheetId="{k}">{escape(quoted(s.name))}!$A$1:${col_name(s.cols)}${s.rows}</definedName>' for k, s in enumerate(sheets))
    over = lambda part, kind: f'<Override PartName="{part}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>'
    files = {
        "[Content_Types].xml": f'{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                               '<Default Extension="xml" ContentType="application/xml"/>' + over("/xl/workbook.xml", "spreadsheetml.sheet.main") + over("/xl/styles.xml", "spreadsheetml.styles")
                               + "".join(over(f"/xl/worksheets/sheet{k}.xml", "spreadsheetml.worksheet") + over(f"/xl/drawings/drawing{k}.xml", "drawing") for k in n) + "</Types>",
        "_rels/.rels": f'{HEAD}<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'{HEAD}<workbook xmlns="{MODEL}" xmlns:r="{REL}"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000"/></bookViews><sheets>'
                           + "".join(f'<sheet name={quoteattr(s.name)} sheetId="{k}" r:id="rId{k}"/>' for k, s in zip(n, sheets)) + f"</sheets><definedNames>{area}</definedNames></workbook>",
        "xl/_rels/workbook.xml.rels": f'{HEAD}<Relationships xmlns="{PKG}">' + "".join(f'<Relationship Id="rId{k}" Type="{REL}/worksheet" Target="worksheets/sheet{k}.xml"/>' for k in n)
                                      + f'<Relationship Id="rId{len(sheets) + 1}" Type="{REL}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'{HEAD}<styleSheet xmlns="{MODEL}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
                         '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                         '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
                         '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    }
    for k, s in zip(n, sheets):
        files[f"xl/worksheets/sheet{k}.xml"] = s.sheet(k == 1)
        files[f"xl/worksheets/_rels/sheet{k}.xml.rels"] = f'{HEAD}<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing{k}.xml"/></Relationships>'
        files[f"xl/drawings/drawing{k}.xml"] = s.drawing()
        if s.links:
            files[f"xl/drawings/_rels/drawing{k}.xml.rels"] = s.drawing_rels()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in files.items():
            ET.fromstring(text)                                      # 書いたものが XML として読めることを確かめる
            z.writestr(zipfile.ZipInfo(name, (2020, 1, 1, 0, 0, 0)), text, zipfile.ZIP_DEFLATED)   # 時刻を固定する（同じ図からは、同じファイル）
    return buf.getvalue(), sheets


def members(data):
    with zipfile.ZipFile(data) as z:
        return {n: z.read(n) for n in z.namelist()}


def stale_books(out):
    """out/ にある Excel のうち、いまの図から作ったものと違うもの: [(ファイル, 理由)]（圧縮の違いは見ない。無いのは、納品の門 deliver.py が見る）"""
    bad = []
    for p in sorted(out.glob(f"{FLOW_FIG}*.xlsx")):
        fig = p.with_suffix(".drawio")
        try:
            same = fig.exists() and members(p) == members(io.BytesIO(book(fig)[0]))
        except (zipfile.BadZipFile, OSError, ET.ParseError):
            same = False
        if not same:
            bad.append((p, "もとの図（.drawio）と違う" if fig.exists() else "もとの図（.drawio）が無い（前の分け方の残り）"))
    return bad


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("-w", "--work", required=True)
    a = ap.parse_args()
    work = work_dir(a.work)
    figs = sorted((work / "out").glob(f"{FLOW_FIG}*.drawio"))
    if not figs:
        sys.exit(f"out/{FLOW_FIG}*.drawio が無い（先に python3 scripts/build_drawio.py -w {a.work}）")
    for p in figs:
        data, sheets = book(p)
        out = p.with_suffix(".xlsx")
        out.write_bytes(data)
        st = {k: sum(s.stats[k] for s in sheets) for k in sheets[0].stats}
        print(f"{out}  （{len(sheets)} シート・図形 {st['shapes']}・コネクタ {st['connectors']} 本（端 {st['glued']}/{2 * st['connectors']} を図形に接続）・線またぎ {st['jumps']} か所）")


if __name__ == "__main__":
    main()
