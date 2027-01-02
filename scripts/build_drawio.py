#!/usr/bin/env python3
"""build_drawio.py — flows/*.flow.json を、所定テンプレートのスタイルで draw.io に書き出す。

  python3 scripts/build_drawio.py -w <作業フォルダ>                    # out/業務フロー_as-is.drawio
  python3 scripts/build_drawio.py -w <作業フォルダ> -o out/xxx.drawio     # 相対パスは作業フォルダから
  python3 scripts/build_drawio.py -w <作業フォルダ> --split            # 最上位の業務分類ごとにファイルを分ける

XML は手で書かない。フローを直すときは flow.json（直しの一覧で作ったフローは、直しの一覧）を直して、これを実行し直す（draw.io 側を手で直すと JSON と食い違う）。
  1ページ目「全体構成」: 業務分類の階層（各フローのページへのリンク・結び付く資料・業務どうしの「続く」）と、資料の一覧・役割・資料間の関係
  2ページ目以降: 業務分類ごとに1ページ。レーン＝列、時系列＝上から下。下位フローは別ページにし、親のノードからリンクする
  ノード: 枠の外（右下）に、出典「業務マニュアル p.3」（資料の題名とページ）を小さい字で出し（切らない）、属性に出典・引用・確認事項番号を持つ（マウスを乗せると出る）。
          ページ番号は資料に刷られた番号（Excel はシート名とセル）。ファイルの何枚目かは出さない
  線はどれも同じ色の実線で、交わる所は半円でまたぐ。分かれた道は、レーンの中で横の列に出す。凡例は置かない
  推定で置いた箱は赤い枠で、下に「推定（原典に記載なし）」と書く。確認事項の番号（Q-012）を、箱の右肩と線のラベルに付ける
スタイルと寸法は assets/template_styles.json（harvest_template.py がテンプレートから抜いたもの）だけを使う。
配置を out/<名前>.layout.json にも書く（check_layout.py と make_compare.py が使う）。
"""
import argparse
import collections
import copy
import datetime
import html
import math
import pathlib
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET

from common import (ASSETS, HIERARCHY_LABEL, OUTPUT_FONT, STEP_TYPES, collect_questions, labels, load, load_flows, manifest,
                    question_ids, save, src_label, tree_nodes, work_dir)
from flow_layout import Router, Squeeze, Widen, assign_cols, assign_rows, assign_spread, flow_order, joints, jump_order, simplify  # noqa: F401（配置の部品。build_activity.py・自己点検も、ここから使う）
from validate import blocking
from common import REL_LABEL as REL, ROLE_LABEL as ROLE, SEV_LABEL as SEV

TRACK, TRACKS = 9, 6                                                 # 線の通り道の間隔・行の間に用意する横の通り道の数（使わない分は、あとで詰める）
GAP = 8 + TRACK * (TRACKS - 1) + 20                                  # 行と行の間（通り道と、矢じりの分）
KEEP_X, KEEP_Y = 28, 28                                              # 余白を詰めるときに残す、何も無い帯の幅
EXIT = {"bottom": (0.5, 1), "left": (0, 0.5), "right": (1, 0.5)}     # 線が出る辺 → draw.io の exitX・exitY（いつも、辺の真ん中＝ひし形の頂点）
ENTRY = {"top": (0.5, 0), "left": (0, 0.5), "right": (1, 0.5)}       # 線が入る辺 → entryX・entryY
LABEL_FONT = 10                                                      # 線のラベルの字の大きさ（テンプレートの flow_label の fontSize）
JOINT = (11, 10)                                                     # 合流の矢印の長さ・幅（線の終わりの矢じりと同じ大きさ）
NOSE = 20                                                            # 箱の辺と、いちばん近い縦の通り道の間（矢じりが入る幅）
FILE_GAP, FILE_BUS, FILE_STEP = 26, 9, 5                             # 箱と帳票の間／帳票の線を束ねる縦の線を、帳票の何 px 手前に通すか／帳票と帳票の間
CAP_FONT, CAP_LINE = 9, 11                                           # 出典（枠の外）の字の大きさ・行の送り
CAP_MAX = 200                                                        # 出典の1行の幅の上限（px）。超える行は折る（切らない）
CAP_DX, CAP_DY, CAP_PAD = 8, 2, 12                                   # 出典の置き場所: 形の中心から右へ・形の下端から下へ／列の右に残す余白
BASIS = {"folder": "フォルダ", "toc": "目次", "numbering": "見出し番号", "outline": "しおり", "sections": "セクション",
         "sheets": "シート構成", "cross_ref": "資料間の参照", "filename": "ファイル名", "inferred": "内容からの推定"}


CONTROL = dict.fromkeys(set(range(32)) - {9, 10, 13}, " ")           # XML に書けない制御文字（PowerPoint の行内改行 \x0b など）


def clean(t):
    return str(t if t is not None else "").translate(CONTROL)


def esc(t):
    return html.escape(clean(t), quote=False)


def units(s):
    """文字幅（全角＝1、半角＝0.55）"""
    return sum(1.0 if unicodedata.east_asian_width(c) in "WFA" else 0.55 for c in str(s))


def n_lines(text, px, font):
    if not text:
        return 0
    per = max(1.0, px / font)
    return sum(max(1, math.ceil(units(p) / per)) for p in str(text).split("\n"))


def src_parts(sources):
    """出典を [(資料ID, [書き方…])] にする。同じ資料のページはまとめる（p.3,4）。ページは刷られた番号（common.Labels が引く）"""
    lab, by = labels(), {}
    for s in sources or []:
        ts = by.setdefault(s.get("doc_id"), [])
        if s.get("page") is None:
            continue
        cell = lab.code_lines(s["doc_id"], s["page"], s.get("lines")) or (lab.cell(s["doc_id"], s["page"], s.get("quote", "")) if s.get("quote") else "")
        t = lab.short(s["doc_id"], s["page"]) + (f" {cell}" if cell else "")
        if t not in ts:
            ts.append(t)
    out = []
    for d, ts in by.items():
        parts = []
        for unit in ("p.", "スライド "):
            nums = [t[len(unit):] for t in ts if t.startswith(unit)]
            if nums:
                parts.append(unit + ",".join(nums))
        out.append((d, parts + [t for t in ts if not t.startswith(("p.", "スライド "))]))
    return out


# 半角の字の幅（Helvetica・Arial。1000 分の 1 em）。出典の字（枠の外）の幅を測るのに使う
ASCII_W = dict(zip(map(chr, range(32, 127)), (
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,              # 空白 ! " # $ % & ' ( ) * + , - . /
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,              # 0〜9 : ; < = > ?
    1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,             # @ A〜O
    667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,              # P〜Z [ \ ] ^ _
    333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,              # ` a〜o
    556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584)))                 # p〜z { | } ~


def text_px(s, font):
    """文字の幅（px）。半角は字ごとの幅、全角は字の大きさ"""
    return sum(ASCII_W[ch] / 1000 if ch in ASCII_W else 1.0 if unicodedata.east_asian_width(ch) in "WFA" else 0.6 for ch in str(s)) * font


def wrap(line, px, font=CAP_FONT):
    """1行を、幅 px に収まるように折る。空白の所で折り、1語が長ければ字で折る（切らない）"""
    out, cur = [], ""
    for word in re.findall(r"\S+\s*", str(line)) or [str(line)]:
        if cur and text_px((cur + word).rstrip(), font) > px:
            out.append(cur.rstrip())
            cur = ""
        while text_px(word.rstrip(), font) > px:                     # 1語で幅を超える: 字で折る
            k = next((i for i in range(1, len(word) + 1) if text_px(word[:i], font) > px), len(word)) - 1
            out.append(word[:max(1, k)])
            word = word[max(1, k):]
        cur += word
    return out + ([cur.rstrip()] if cur.strip() else [])


D_LINE, D_EDGE, D_MAX = 12, 5, 170                                   # ひし形の中: 1行の高さ・行の端から辺までの余白・高さの上限
NO_HEAD, NO_TAIL = "、。，．）」』】？！：；ー〜…・", "（「『【"              # 行の頭に置かない字・行の末に置かない字


def tokens(text):
    """折ってよい所で分ける。半角の語・数字はまとめ（長い語は 14 字ごと）、行の頭（末）に置かない字は、前（後ろ）の字に付ける"""
    out = []
    for t in re.findall(r"[!-~]{1,14}|\s+|.", str(text)):
        if out and (t.isspace() or t[0] in NO_HEAD or out[-1][-1] in NO_TAIL):
            out[-1] += t
        else:
            out.append(t)
    return out


def break_cost(a, b):
    """a と b の間で折るときの悪さ。0＝文節の切れ目らしい（ひらがな・読点・閉じかっこ・空白のあとで、次がひらがなでない）、
    3＝ひらがなが続く所、14＝語の途中らしい（漢字・カタカナの並びの中、送りがなの前）"""
    kana = "ぁ" <= b[0] <= "ん"
    if a[-1] in "、。）」』】 " or "ぁ" <= a[-1] <= "ん":
        return 3 if kana and a[-1] not in "、。 " else 0
    return 14


def fit_lines(text, widths, font, back):
    """文字を、行ごとの幅（widths）に、前から詰める。(行, 折った所の悪さの合計)。行の数がちょうど len(widths) にならなければ None。
    折る所は、手前 back 個までに文節の切れ目らしい所があれば、そこにする"""
    toks, lines, bad, start = tokens(text), [], 0, 0
    while start < len(toks):
        if len(lines) == len(widths):
            return None
        end = start
        while end < len(toks) and text_px("".join(toks[start:end + 1]).rstrip(), font) <= widths[len(lines)]:
            end += 1
        if end == start:                                             # 1語だけで、その行の幅を超える
            return None
        if end < len(toks):
            end = next((j for j in range(end, max(start, end - 1 - back), -1) if not break_cost(toks[j - 1], toks[j])), end)
            bad += break_cost(toks[end - 1], toks[end])
        lines.append("".join(toks[start:end]).strip())
        start = end
    return (lines, bad) if len(lines) == len(widths) else None


def diamond_lines(label, dw, dh, id_px, font):
    """ひし形（幅 dw）に収まるように、条件の文を行に分ける。(高さ, 行)。
    ひし形は上下が細いので、行ごとに使える幅が違う（番号の行が、いちばん上）。低い形・少ない行・文節で折れる分け方を選ぶ。
    番号の行の分、条件は下に寄る。下に空の行を 1 つ足すと、条件がまん中（いちばん広い所）に来るので、それも試す。
    収まらなければ、上限の高さで、折るのを描画に任せる"""
    best = None
    for h in range(int(dh), D_MAX + 1, 4):
        for k, pad in ((k, pad) for k in range(1, 7) for pad in (0, 1)):
            n = 1 + k + pad
            if n * D_LINE > h - 24:                                  # 上下の角には、字を入れない
                continue
            ws = [dw * (1 - 2 * (abs(i - (n - 1) / 2) * D_LINE + D_EDGE) / h) - 2 for i in range(1 + k)]
            for back in (3, 0) if ws[0] >= id_px else ():            # 文節で折る分け方と、幅いっぱいまで詰める分け方の、よいほう
                got = fit_lines(label, ws[1:], font, back)
                if not got:
                    continue
                rows, bad = got
                cost = h + 8 * k + bad + (12 if k > 1 and text_px(rows[-1], font) < 3 * font else 0)   # 最後の行に 1〜2 字だけ残るのは避ける
                if best is None or cost < best[0]:
                    best = (cost, h, rows + ["\u00a0"] * pad)
    return best[1:] if best else (D_MAX, [str(label)])


def src_lines(sources, px=CAP_MAX):
    """枠の外に出す出典: 「研修資料 スライド 3,4」「請求管理「手順」シート C2」（資料は題名で書く）。1か所1行で、切らない（幅 px を超える行は、折る）"""
    lab, out = labels(), []
    for d, parts in src_parts(sources):
        for t in parts or [""]:
            out += wrap(lab.join(d, t) if t else lab.title(d), px)
    return out


def paren(t):
    """補足を、かっこ書きにする（動詞で終わる箱の名前と、見分けられるように）。全体がすでにかっこで包んであれば、重ねない"""
    t = str(t).strip()
    if t.startswith("（") and t.endswith("）"):
        depth = 0
        for i, ch in enumerate(t):
            depth += (ch == "（") - (ch == "）")
            if depth == 0 and i < len(t) - 1:
                break
        else:
            return t
    return f"（{t}）"


def tied_docs(cat, hier):
    """その業務分類に結び付く資料 [(資料ID, 役割, 詳しくしているか)]。業務の木の refs から引く。無ければ割り当てたページの資料"""
    roles = {d.get("doc_id"): d.get("role") for d in hier.get("docs") or []}
    node = next((n for n, _p in tree_nodes(hier.get("tree")) if n.get("id") == (cat or {}).get("hierarchy_id")), {})
    out = []
    for r in node.get("refs") or []:
        if r.get("doc_id") not in [x[0] for x in out]:
            out.append((r["doc_id"], roles.get(r["doc_id"]), r.get("rel") == "details"))
    for ps in (cat or {}).get("pages") or []:
        if ps.get("doc_id") not in [x[0] for x in out]:
            out.append((ps["doc_id"], roles.get(ps["doc_id"]), False))
    return out


def small(text, S):
    css = S["extensions"]["source_font"]
    size = css.split("font-size:")[1].split(";")[0]
    color = css.split("color:")[1].split(";")[0]
    return f'<font style="font-size:{size}" color="{color}">{esc(text)}</font>'


def tag(text, S):
    """札（使うシステム）と、別の図への番号の字。システム連携の線と同じ青"""
    css = S["extensions"].get("system_tag_font", "font-size:10px;color:#0066CC")
    size = css.split("font-size:")[1].split(";")[0]
    color = css.split("color:")[1].split(";")[0]
    return f'<font style="font-size:{size}" color="{color}">{esc(text)}</font>'


class Page:
    def __init__(self, did, name, model_attrs):
        self.id, self.name, self.mark = did, name, None              # mark: 描いた図のデータの印（照合に出す版と、書き出した図をそろえる）
        self.diagram = ET.Element("diagram", {"name": name, "id": did})
        model = ET.SubElement(self.diagram, "mxGraphModel", model_attrs)
        self.root = ET.SubElement(model, "root")
        ET.SubElement(self.root, "mxCell", {"id": "0"})
        ET.SubElement(self.root, "mxCell", {"id": "1", "parent": "0"})
        self.ids = {"0", "1"}
        self.nodes, self.edges = {}, []
        self.captions = {}                                           # ノード → 枠の外に出した出典の場所 [x, y, 幅, 高さ]
        self.b = [1e9, 1e9, -1e9, -1e9]

    def uid(self, base):
        i, cand = 1, base
        while cand in self.ids:
            i += 1
            cand = f"{base}-{i}"
        self.ids.add(cand)
        return cand

    def layout(self):
        """配置の点検（check_layout.page_problems）が見る形"""
        return {"nodes": self.nodes, "edges": self.edges, "captions": self.captions}

    def grow(self, x, y, w=0, h=0):
        self.b = [min(self.b[0], x), min(self.b[1], y), max(self.b[2], x + w), max(self.b[3], y + h)]

    def vertex(self, cid, value, style, x, y, w, h, parent="1", attrs=None):
        cid = self.uid(cid)
        geo = {"x": f"{x:g}", "y": f"{y:g}", "width": f"{w:g}", "height": f"{h:g}", "as": "geometry"}
        if attrs is None:
            c = ET.SubElement(self.root, "mxCell", {"id": cid, "value": value, "style": style, "vertex": "1", "parent": parent})
        else:
            o = ET.SubElement(self.root, "object", dict({"label": value, "id": cid}, **{k: clean(v) for k, v in attrs.items()}))
            c = ET.SubElement(o, "mxCell", {"style": style, "vertex": "1", "parent": parent})
        ET.SubElement(c, "mxGeometry", geo)
        if parent == "1":
            self.grow(x, y, w, h)
        return cid

    def joint(self, eid, pts, at, d, style, color):
        """合流の矢印: 線 eid（折れ点 pts）が、ほかの線に合流する点 at に置く三角。d は進む向き。線の子にするので、箱を動かすと線と一緒に動く"""
        total = sum(abs(b[0] - a[0]) + abs(b[1] - a[1]) for a, b in zip(pts, pts[1:]))
        gone = 0
        for a, b in zip(pts, pts[1:]):
            n = abs(b[0] - a[0]) + abs(b[1] - a[1])
            if min(a[0], b[0]) - 0.01 <= at[0] <= max(a[0], b[0]) + 0.01 and min(a[1], b[1]) - 0.01 <= at[1] <= max(a[1], b[1]) + 0.01:
                gone += abs(at[0] - a[0]) + abs(at[1] - a[1])
                break
            gone += n
        L, W = JOINT
        w, h = (L, W) if d[0] else (W, L)
        ox, oy = (-L - 1 if d[0] > 0 else 1, -W / 2) if d[0] else (-W / 2, -L - 1 if d[1] > 0 else 1)   # 三角の先が、合流する線のふちに触れる
        way = "east" if d[0] > 0 else "west" if d[0] else "south" if d[1] > 0 else "north"
        c = ET.SubElement(self.root, "mxCell", {"id": self.uid(f"join-{eid}"), "value": "", "style": f"{style}direction={way};fillColor={color};",
                                                "vertex": "1", "connectable": "0", "parent": eid})
        g = ET.SubElement(c, "mxGeometry", {"x": f"{2 * gone / total - 1:.5f}", "width": f"{w:g}", "height": f"{h:g}", "relative": "1", "as": "geometry"})
        ET.SubElement(g, "mxPoint", {"x": f"{ox:g}", "y": f"{oy:g}", "as": "offset"})

    def edge(self, cid, value, style, source, target, points=None, label=None, parent="1"):
        cid = self.uid(cid)
        a = {"id": cid, "style": style, "edge": "1", "parent": parent, "source": source, "target": target}
        if value:
            a["value"] = value
        c = ET.SubElement(self.root, "mxCell", a)
        g = ET.SubElement(c, "mxGeometry", {"relative": "1", "as": "geometry"})
        if label:
            g.set("x", f"{label[0]:g}")
            ET.SubElement(g, "mxPoint", {"x": f"{label[1]:g}", "y": f"{label[2]:g}", "as": "offset"})
        if points:
            arr = ET.SubElement(g, "Array", {"as": "points"})
            for x, y in points:
                ET.SubElement(arr, "mxPoint", {"x": f"{x:g}", "y": f"{y:g}"})
                self.grow(x, y)
        return cid


def add_style(base, extra):
    return base if not extra else (base if base.endswith(";") else base + ";") + extra


INFERRED_NOTE = "推定（原典に記載なし）"                                # 推定で置いた箱の下に、出典の代わりに書く
NOTE_GAP, NOTE_W = 60, 360                                           # 最後のレーンから確認事項の欄までの間・欄の幅


def info_box(page, S, x, y, w, lines):
    body = "<br>".join(lines)
    h = 16 + sum(max(1, n_lines(html.unescape(ln.replace("<b>", "").replace("</b>", "")), w - 14, 10)) for ln in lines) * 12.5
    page.vertex("info", body, S["info_style"], x, y, w, h)
    return y + h


def anchors(page, ext):
    """書き出し範囲を決める見えない点（make_compare.py が、画像上のノードの位置を正確に求めるため）"""
    b = page.b
    page.vertex("anchor-tl", "", ext["anchor"], b[0] - 20, b[1] - 20, 1, 1)
    page.vertex("anchor-br", "", ext["anchor"], b[2] + 20, b[3] + 20, 1, 1)


def lane_palettes(lanes, S):
    """レーンごとの色。システムのレーンは専用の色、ほかはテンプレートの色を順に使う"""
    pal, k = [], 0
    for l in lanes:
        if l.get("kind") == "system":
            pal.append(S["system_palette"])
        else:
            pal.append(S["palettes"][k % len(S["palettes"])])
            k += 1
    return pal


def node_box(n, S):
    """ノードの大きさと、中に書く文字、枠の外に出す出典。(幅, 高さ, 文字の HTML, 出典の行)"""
    t = n["type"]
    if t in ("start", "end"):
        w, h = S["size"]["start_end"]
        return w, h, esc(n.get("label") or ("開始" if t == "start" else "終了")), []
    cite = src_lines(n.get("sources")) + ([INFERRED_NOTE] if n.get("inferred") else [])   # 出典は、枠の中に入れない（長い出典で、形が縦に伸びる・字が切れる）
    if t == "decision":
        DW, DH = S["size"]["decision"]
        size = re.search(r"fontSize=([0-9.]+)", S["node"]["decision"])
        h, rows = diamond_lines(n["label"], DW, DH, text_px(n["id"], CAP_FONT), float(size.group(1)) if size else 10)
        return DW, h, f"{small(n['id'], S)}<br>" + "<br>".join(esc(r) for r in rows), cite   # 番号は小さい字で上に（一覧から引けるように）。条件は、形に合わせて折る
    PW, PH = S["size"]["process"]
    inner = PW - 12
    if t == "subprocess":                                            # 両脇の帯の分、文字の入る幅が狭い（見積もりが広いと、文字が箱からはみ出す）
        bar = re.search(r"size=([0-9.]+)", S["extensions"]["subprocess"])
        inner = inner * (1 - 2 * float(bar.group(1) if bar else 0.1)) - 16   # 帯の内側の余白と、行頭・行末の禁則で早く折れる分
    head = f"{n['id']}: {n['label']}"
    parts, lines = [esc(head)], n_lines(head, inner, 11)
    if n.get("loop"):                                                # アクティビティ図: 繰り返す箱（ソースの条件は、図に出さない。一覧の「プログラムのノード一覧」に出る）
        parts.append(small("↻ 繰り返し", S))
        lines += 1
    if n.get("detail"):                                              # 補足は、かっこ書き（箱の名前は、動詞で終わる。その後ろに続く補足を、名前と見分ける）
        parts.append(esc(paren(n["detail"])))
        lines += n_lines(paren(n["detail"]), inner, 11)
    if n.get("folded"):                                              # アクティビティ図: 技術的な分岐・繰り返しを畳んだ箱
        parts.append(small(f"（細かい場合分けを、この箱にまとめた: {n['folded']}）", S))
        lines += n_lines(f"（細かい場合分けを、この箱にまとめた: {n['folded']}）", inner, 9)
    if t == "subprocess" and n.get("link_flow"):
        parts.append(small(f"→ 別ページ {n['link_flow']}", S))
        lines += 1
    for c in n.get("calls") or []:                                   # アクティビティ図: 同じ共通の処理を続けて呼ぶ並びを、1つにまとめた箱
        text = f"→ 別ページ {c['to']} {c.get('label', '')}（{c['times']} 回）"
        parts.append(small(text, S))
        lines += n_lines(text, inner, 9)
    for name in n.get("systems") or []:                              # 札: その作業で使うシステム
        parts.append(tag(f"［{name}］", S))
        lines += n_lines(f"［{name}］", inner, 10)
    if n.get("activity"):                                            # プログラムの起動点の箱: 中身は、この番号のアクティビティ図
        parts.append(tag(f"▶ アクティビティ図 {n['activity']}", S))
        lines += 1
    return PW, max(PH, 14 + 14 * lines), "<br>".join(parts), cite


def node_attrs(n, lane_name, qs, m, link):
    """ノードの属性（出典・引用・確認事項の番号）。マウスを乗せると出る。check_flow.py と make_compare.py も読む"""
    attrs = {"node_id": n["id"], "node_type": n["type"], "lane": lane_name}
    if n.get("sources"):
        attrs["src"] = "; ".join(src_label(m, s) for s in n["sources"])
        attrs["quote"] = " ／ ".join(s.get("quote", "") for s in n["sources"] if s.get("quote"))[:400]
        attrs["src_image"] = "; ".join(f"pages/{s['doc_id']}/p{int(s['page']):04d}.png" for s in n["sources"]
                                       if isinstance(s.get("page"), int))
    if n.get("inferred"):
        attrs["inferred"] = "1"
    if n.get("systems"):
        attrs["systems"] = "、".join(n["systems"])
    if n.get("activity"):
        attrs["activity"] = n["activity"]
    if qs:
        attrs["questions"] = ", ".join(qs)
    tip = []
    if n.get("systems"):
        tip.append("使うシステム: " + attrs["systems"])
    if n.get("activity"):
        tip.append(f"プログラムの中身: アクティビティ図 {n['activity']}（アクティビティ図.drawio）")
    if attrs.get("src"):
        tip.append("出典: " + attrs["src"])
    if attrs.get("quote"):
        tip.append("引用: " + attrs["quote"])
    if n.get("reference"):                                           # 箱に収まらない一覧・表の中身（図には出さない）
        attrs["reference"] = str(n["reference"])
        tip.append("参考: " + attrs["reference"])
    if n.get("inferred"):
        tip.append("※ 推定で置いた箇所（原典に記載なし）")
    if qs:
        tip.append("確認事項: " + ", ".join(qs))
    if tip:
        attrs["tooltip"] = "\n".join(tip)
    if link:
        attrs["link"] = link
    return attrs


def question_lines(fl, ctx, most=20):
    """レーンの右の黄色い欄: その図の確認事項だけを書く（無ければ、空＝欄を置かない）"""
    myq = [q for q in ctx["questions"] if q.get("flow") == fl["flow_id"]]
    if not myq:
        return []
    return [f"<b>確認事項 {len(myq)} 件</b>"] + [f"{q['id']}［{SEV.get(q['severity'], q['severity'])}］{esc(q['question'] if len(q['question']) <= 120 else q['question'][:119] + '…')}" for q in myq[:most]] \
        + ([f"… ほか {len(myq) - most} 件（確認事項一覧を参照）"] if len(myq) > most else [])


class FlowDrawing:
    """フロー1本を1ページに描く。列と行を決め、大きさを測って置き場所を決め、線を通し、余白を詰めてから、レーン・ノード・帳票・線・確認事項の番号・凡例の順に置く。
    spread=False は、レーンに1列（縦一列）の配置。横に並べると線・箱が重なるときの控え"""

    def __init__(self, fl, ctx, spread=True):
        from review import figure_mark
        mark = figure_mark(fl)                                       # 描く前の図のデータ（flow.json・activity.json の中身）の印
        self.fl, self.ctx, self.spread = fl, ctx, spread
        self.S = S = ctx["styles"]
        self.L, self.ext = S["lane"], S["extensions"]
        self.q_node, self.q_edge = question_ids(ctx["questions"], fl["flow_id"])
        self.title = f"{fl.get('number', '')} {fl['name']}".strip()
        self.page = Page(f"flow-{fl['flow_id']}", f"{fl['flow_id']} {fl['name']}"[:60], S["model"])
        self.page.mark = mark
        self.lanes = fl.get("lanes") or [{"id": "L1", "name": "（担当不明）", "kind": "dept"}]
        self.li = {l["id"]: i for i, l in enumerate(self.lanes)}     # レーン → 左から何列目か
        self.pal = lane_palettes(self.lanes, S)
        self.nodes = {n["id"]: n for n in fl["nodes"]}
        self.main = [n for n in fl["nodes"] if n["type"] != "file" and n.get("lane") in self.li]   # 帳票以外（線でつながるノード）
        mids = {n["id"] for n in self.main}
        self.E = [e for e in fl.get("edges", []) if e["from"] in mids and e["to"] in mids]
        files = {n["id"] for n in fl["nodes"] if n["type"] == "file"}
        for n in fl["nodes"]:                                        # 図に置けないものは、黙って落とさない（点検では FAIL になるもの）
            if n["type"] != "file" and n["id"] not in mids:
                print(f"  {fl['flow_id']}: ノード {n['id']} のレーン「{n.get('lane')}」が lanes に無いので、図に置けない")
        for e in fl.get("edges", []):
            if e not in self.E and not {e["from"], e["to"]} & files:
                print(f"  {fl['flow_id']}: 線 {e['from']}→{e['to']} の端が図に無いので、描けない")
        self.col, row = self.split_cols()                            # ノード → レーンの中の列
        self.row = row or assign_rows(self.main, self.E)
        self.ncol = [1 + max([self.col.get(n["id"], 0) for n in self.main if self.li[n["lane"]] == i] or [0]) for i in range(len(self.lanes))]
        self.v0 = [sum(self.ncol[:i]) for i in range(len(self.lanes))]   # レーン → そのいちばん左の列（図の左からの通し番号）

    def build(self):
        self.layout()
        self.draw_lanes()
        self.draw_nodes()
        self.draw_files()
        self.draw_edges()
        self.draw_badges()
        self.draw_notes()
        anchors(self.page, self.ext)
        return self.page

    def layout(self):
        """置き場所と線の道を決める（まだ描かない）"""
        self.measure()
        self.place()
        self.route()
        self.widen()
        self.squeeze()

    def draw_notes(self):
        """レーンの右の欄: 確認事項だけ（無ければ、欄も無い）。凡例は置かない（推定・別ページ・アクティビティ図の番号は、箱のそばに言葉で書く）"""
        lines = question_lines(self.fl, self.ctx)
        if lines:
            info_box(self.page, self.S, self.lx(len(self.vw)) + NOTE_GAP, self.L["header_y"], NOTE_W, lines)

    def split_cols(self):
        """({ノード: レーンの中の列}, {ノード: 行})。分かれた道を、横の列に出す"""
        return assign_spread(self.main, self.E, [l["id"] for l in self.lanes]) if self.spread and self.main else ({}, None)

    def vcol(self, nid):
        """ノードの列（図の左からの通し番号）"""
        return self.v0[self.li[self.nodes[nid]["lane"]]] + self.col.get(nid, 0)

    def lx(self, v):
        """列 v の左端の x"""
        return self.L["x0"] + sum(self.vw[:v])

    def lane_x(self, i):
        return self.lx(self.v0[i]) if i < len(self.lanes) else self.lx(len(self.vw))

    def lane_w(self, i):
        return sum(self.vw[self.v0[i]:self.v0[i] + self.ncol[i]])

    # ---- 大きさと置き場所 ----

    def measure(self):
        """ノードと帳票の大きさ、中に書く文字"""
        FW, FH = self.S["size"]["file"]
        self.geo, self.label, self.cap = {}, {}, {}                  # ノード → [x, y, 幅, 高さ]／中に書く文字／枠の外に出す出典の行
        for n in self.main:
            w, h, self.label[n["id"]], cite = node_box(n, self.S)
            self.geo[n["id"]] = [0, 0, w, h]
            if cite:
                self.cap[n["id"]] = cite
        self.files_of = {}                                           # プロセス → そこで使う帳票（読むものを上、書くものを下に）
        for f in self.fl["nodes"]:
            if f["type"] != "file":
                continue
            if f.get("attach_to") in self.geo:
                self.files_of.setdefault(f["attach_to"], []).append(f)
            else:
                print(f"  {self.fl['flow_id']}: ファイル {f['id']} の attach_to が無い・不正なので図に置けない")
        for fs in self.files_of.values():
            fs.sort(key=lambda f: f.get("direction") == "out")
        self.fgeo = {f["id"]: [0, 0, FW, max(FH, 16 + 11 * (1 + n_lines(f["label"], FW - 6, 9)))]
                     for fs in self.files_of.values() for f in fs}

    def edge_text(self, e):
        """線のラベル（確認事項の番号つき）"""
        qs = self.q_edge.get((e["from"], e["to"]), [])
        return (e.get("label") or "") + (f"〔{', '.join(qs)}〕" if qs else "")

    def straight_down(self):
        """ノード → 真下へ出す線の番号（同じ列で、いちばん近い先）。出典を置く所を、そのラベルの右に空けるのに使う"""
        out = {}
        for k, e in enumerate(self.E):
            u, v = e["from"], e["to"]
            if self.vcol(u) == self.vcol(v) and self.row[v] > self.row[u] and (u not in out or self.row[v] < self.row[self.E[out[u]]["to"]]):
                out[u] = k
        return out

    def place(self):
        """行の高さと y を決め、ノードと帳票をレーンの中に置く。出典は、形のすぐ下・真ん中の線の右（枠の外）。その分、行を高く、列を広くする"""
        L, row, geo = self.L, self.row, self.geo
        PW = self.S["size"]["process"][0]
        self.cx = L["node_dx"] + PW / 2                              # 列の中の、ノードの真ん中（どの形も、ここに中心をそろえる）
        self.file_x = L["node_dx"] + PW + FILE_GAP
        FW = self.S["size"]["file"][0]
        self.vw = [L["width"] if self.ncol[i] == 1 else self.cx + PW / 2 + NOSE + TRACK * 3 for i in range(len(self.lanes)) for _ in range(self.ncol[i])]
        self.down = self.straight_down()
        self.row_h = [0] * (max(row.values()) + 1 if row else 1)
        block = {}                                                   # ノード → (形の真ん中から上の高さ, 全体の高さ, 出典の左端・幅・高さ, 出典の上端（形の真ん中から）)
        for n in self.main:
            nid, (w, h) = n["id"], geo[n["id"]][2:]
            fs = self.files_of.get(nid) or []
            up = down = h / 2                                        # 形の真ん中から、上・下へ占める高さ（帳票も入れて）
            hang, cap, cap_y, v = 0, None, h / 2, self.vcol(nid)
            if fs:
                self.vw[v] = max(self.vw[v], self.file_x + FW + 14)
            reach = 0                                                # 出典の右端（列の左端から）
            if self.cap.get(nid):
                text = self.edge_text(self.E[self.down[nid]]) if nid in self.down else ""
                dx = max(CAP_DX, (units(text) * LABEL_FONT + 6) / 2 + 6 if text else 0)   # 下へ出る線のラベル（真ん中に乗る）の右から
                cw = math.ceil(max(text_px(x, CAP_FONT) for x in self.cap[nid])) + 3
                cap, hang = (dx, cw, CAP_LINE * len(self.cap[nid]) + 2), CAP_DY + CAP_LINE * len(self.cap[nid]) + 2
                reach = self.cx + dx + cw
                self.vw[v] = max(self.vw[v], math.ceil(reach + CAP_PAD))
            if fs:
                k = self.file_anchor(fs, reach > self.file_x - FILE_BUS - 4)   # この帳票の線を、まっすぐにする（ほかは、その上下に並べて束ねる）
                dy = h * (self.file_port(fs, fs[k]) - 0.5) - self.fgeo[fs[k]["id"]][3] / 2
                y = dy - sum(self.fgeo[f["id"]][3] + FILE_STEP for f in fs[:k])
                up = max(up, -y)
                for f in fs:
                    self.fgeo[f["id"]][1] = y                        # いまは、形の真ん中からの隔たり
                    y += self.fgeo[f["id"]][3] + FILE_STEP
                down = max(down, y - FILE_STEP)
                if reach > self.file_x - FILE_BUS - 4:
                    cap_y = down                                     # 帳票が、形より下まである: 出典は、その下
            tall = up + max(down, cap_y + hang)
            block[nid] = (up, tall, cap, cap_y)
            self.row_h[row[nid]] = max(self.row_h[row[nid]], tall)
        self.vw = [math.ceil(w) for w in self.vw]
        self.row_y, y = [], L["first_y"]
        for h in self.row_h:
            self.row_y.append(y)
            y += h + GAP
        self.bottom = y - GAP + 30
        self.cap_box = {}                                            # ノード → 出典の場所 [x, y, 幅, 高さ]
        for n in self.main:
            nid, g = n["id"], geo[n["id"]]
            left = self.lx(self.vcol(nid))
            up, tall, cap, cap_y = block[nid]
            mid = self.row_y[row[nid]] + (self.row_h[row[nid]] - tall) / 2 + up   # 形（と帳票）＋出典を、1かたまりで、行の中央に
            g[0], g[1] = left + self.cx - g[2] / 2, mid - g[3] / 2
            for f in self.files_of.get(nid) or []:
                fg = self.fgeo[f["id"]]
                fg[0], fg[1] = left + self.file_x, mid + fg[1]
            if cap:
                self.cap_box[nid] = [g[0] + g[2] / 2 + cap[0], mid + cap_y + CAP_DY, cap[1], cap[2]]

    @staticmethod
    def file_port(fs, f):
        """帳票の線を、箱の右の辺のどの高さにつなぐか（0＝上端・1＝下端）。読むものと書くものがあるときは、上下に分ける"""
        return 0.5 if len({x.get("direction") == "out" for x in fs}) == 1 else 0.65 if f.get("direction") == "out" else 0.35

    @staticmethod
    def file_anchor(fs, cramped):
        """何番目の帳票を、つなぐ所と同じ高さに置くか。出典の字が帳票の下まで来る（cramped）ときは、いちばん下。読むものと書くものがあるときは、書くものの先頭"""
        outs = [i for i, f in enumerate(fs) if f.get("direction") == "out"]
        return outs[0] if 0 < len(outs) < len(fs) else len(fs) - 1 if cramped else len(fs) // 2

    def extra_boxes(self):
        """線を通さない字（ノードの右肩の、確認事項の番号）"""
        return [[self.geo[n["id"]][0] + self.geo[n["id"]][2] - 30, self.geo[n["id"]][1] - 8, 50, 16] for n in self.main if self.q_node.get(n["id"])]

    def route(self):
        """線の道を決める（flow_layout.Router）。通り道: 縦は、列の真ん中と、列の左右のすき間。横は、行の間と、箱の横（判断の頂点の高さ）"""
        PW = self.S["size"]["process"][0]
        xs, ys = set(), {g[1] + g[3] / 2 for g in self.geo.values()}
        for v, w in enumerate(self.vw):
            left = self.lx(v)
            a, b = left + self.cx - PW / 2, left + self.cx + PW / 2
            inner = [b] + [x + bw for nid, (x, _y, bw, _h) in list(self.cap_box.items()) + [(f["id"], self.fgeo[f["id"]]) for fs in self.files_of.values() for f in fs]
                           if left <= x < left + w]
            xs |= {left + self.cx} | {a - NOSE - TRACK * i for i in range(TRACKS) if a - NOSE - TRACK * i > left + 5}
            xs |= {b + NOSE + TRACK * i for i in range(3)} | {max(inner) + 8 + TRACK * i for i in range(3)}
            xs -= {x for x in xs if left + w - 5 < x < left + w + 5}
        for y, h in zip(self.row_y, self.row_h):
            ys |= {y + h + 8 + TRACK * i for i in range(TRACKS if y != self.row_y[-1] else 2)}
        solid = list(self.geo.values()) + list(self.fgeo.values())
        shut = set()
        for nid, fs in self.files_of.items():                        # 帳票と箱の間（帳票の線を束ねる所）も、通さない
            g, top, end = self.geo[nid], self.fgeo[fs[0]["id"]], self.fgeo[fs[-1]["id"]]
            solid.append([g[0] + g[2] + 1, min(g[1], top[1]), FILE_GAP, max(g[1] + g[3], end[1] + end[3]) - min(g[1], top[1])])
            shut.add((nid, "right"))
        back = flow_order(self.main, self.E)[1]
        texts = [(t, units(t) * LABEL_FONT + 6) for t in map(self.edge_text, self.E)]
        down = {u: k for u, k in self.down.items() if self.nodes[u]["type"] == "decision"}
        r = Router(self.geo, self.row, {n["id"]: n["type"] for n in self.main}, self.E, texts, xs, ys, solid,
                   list(self.cap_box.values()) + self.extra_boxes(), back, shut, down)
        r.run()
        for k, e in enumerate(self.E):
            if k not in r.paths:
                print(f"  {self.fl['flow_id']}: 線 {e['from']}→{e['to']} の通り道が見つからない（図に描けない）")
        self.sides = dict(r.ends)                                    # 線 → (出る辺, 入る辺)
        self.lines = {k: r.line(k) for k in r.paths}                 # 線 → 折れ点（両端を含む）
        self.lab = dict(r.labels)                                    # 線 → ラベルの四角

    def widen(self):
        """レーンの境をまたぐ、線のラベル: またがない所まで、レーンを広げる"""
        gaps = []
        for i in range(len(self.lanes) + 1):
            x = self.lane_x(i)
            for k, b in self.lab.items():
                if b[0] - 3 < x < b[0] + b[2] + 3:
                    right = self.lines[k][0][0] > x                  # 線の出どころのあるほうのレーンに入れる
                    gaps.append((x + 0.5, x + 4 - b[0]) if right else (x - 0.5, b[0] + b[2] + 4 - x))
        if not gaps:
            return
        f = Widen(gaps)
        for k, b in self.lab.items():                                # ラベルは、線の出どころと一緒に動く
            x0 = self.lines[k][0][0]
            b[0] += f(x0) - x0
        cols = [f(self.lx(v)) for v in range(len(self.vw) + 1)]
        for b in list(self.geo.values()) + list(self.cap_box.values()) + list(self.fgeo.values()):
            b[0] = f(b[0])
        self.lines = {k: [(f(x), y) for x, y in pts] for k, pts in self.lines.items()}
        self.vw = [b - a for a, b in zip(cols, cols[1:])]

    def squeeze(self):
        """何も無い帯を詰める。横は、列を分けたレーンの中だけ（1列のレーンは、テンプレートの幅のまま）"""
        boxes = list(self.geo.values()) + list(self.cap_box.values()) + list(self.fgeo.values()) + list(self.lab.values()) + self.extra_boxes()
        xs, ys = [(b[0], b[0] + b[2]) for b in boxes], [(b[1], b[1] + b[3]) for b in boxes]
        for pts in self.lines.values():
            for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
                if abs(x0 - x1) < 0.01:
                    xs.append((x0 - 4, x0 + 4))
                else:
                    ys.append((y0 - 4, y0 + 4))
        edge = [self.lane_x(i) for i in range(len(self.lanes) + 1)]
        fx = Squeeze(xs + [(x, x) for x in edge], KEEP_X, [(edge[i], edge[i + 1]) for i, k in enumerate(self.ncol) if k > 1])
        fy = Squeeze(ys, KEEP_Y)
        cols = [fx(self.lx(v)) for v in range(len(self.vw) + 1)]
        for i in range(len(self.lanes)):                             # 列の境は、レーンの端だけが図に出る
            cols[self.v0[i]] = fx(edge[i])
        cols[-1] = fx(edge[-1])
        self.vw = [b - a for a, b in zip(cols, cols[1:])]
        for b in boxes[:len(boxes) - len(self.extra_boxes())]:
            b[0], b[1] = fx(b[0]), fy(b[1])
        self.lines = {k: [(fx(x), fy(y)) for x, y in pts] for k, pts in self.lines.items()}
        self.bottom = fy(self.bottom)

    # ---- 描く ----

    def draw_lanes(self):
        page, S, L = self.page, self.S, self.L
        for i, l in enumerate(self.lanes):
            page.vertex(f"lane-{l['id']}-h", esc(l["name"]), self.pal[i]["header_style"], self.lane_x(i), L["header_y"], self.lane_w(i), L["header_h"])
            page.vertex(f"lane-{l['id']}-c", "", self.pal[i]["container_style"], self.lane_x(i), L["content_y"], self.lane_w(i), self.bottom - L["content_y"])
        page.vertex("title", esc(f"{self.fl['flow_id']}　{self.title}（as-is 業務フロー）"), add_style(S["text_style"], self.ext["title"]),
                    L["x0"], L["header_y"] - 52, max(sum(self.vw), 600), 30)
        page.vertex("to-overview", "◀ 全体構成へ", add_style(S["text_style"], self.ext["link_text"]), L["x0"], L["header_y"] - 24, 120, 18,
                    attrs={"link": "data:page/id,overview"})

    def node_style(self, n):
        t, i = n["type"], self.li[n["lane"]]
        if t in ("start", "end"):
            style = self.S["node"]["start_end"]
        elif t == "decision":
            style = self.S["node"]["decision"]
        elif t == "system" or self.lanes[i].get("kind") == "system":
            style = self.S["node"]["system"]
        else:
            style = self.pal[i]["process_style"]
        if t == "subprocess":
            style = add_style(style, self.ext["subprocess"])
        if n.get("inferred"):
            style = add_style(style, self.ext["inferred"])
        return style

    def draw_nodes(self):
        lane_name = {l["id"]: l["name"] for l in self.lanes}
        for n in self.main:
            linked = n["type"] == "subprocess" and n.get("link_flow") and n["link_flow"] in self.ctx["page_ids"]
            attrs = node_attrs(n, lane_name[n["lane"]], self.q_node.get(n["id"], []), self.ctx["manifest"],
                               f"data:page/id,{self.ctx.get('page_prefix', 'flow-')}{n['link_flow']}" if linked else None)
            g = self.geo[n["id"]]
            self.page.vertex(n["id"], self.label[n["id"]], self.node_style(n), g[0], g[1], g[2], g[3], attrs=attrs)
            self.page.nodes[n["id"]] = [round(v, 1) for v in g]
        style = add_style(self.S["text_style"], "align=left;verticalAlign=top;whiteSpace=nowrap;spacing=0;")
        for nid, b in self.cap_box.items():                          # 出典（枠の外・右下。切らない）
            self.page.vertex(f"src-{nid}", "<br>".join(small(x, self.S) for x in self.cap[nid]), style, *b)
            self.page.captions[nid] = [round(v, 1) for v in b]

    def draw_files(self):
        """帳票（プロセスの右に小さく）と、箱へつなぐ線。線は、帳票のすぐ左の縦の線に束ねて、箱の右の辺に 1 本でつなぐ。読むものと書くものがあるときは、つなぐ所を上下に分ける"""
        S, page = self.S, self.page
        for nid, fs in self.files_of.items():
            g = self.geo[nid]
            for f in fs:
                fg, out = self.fgeo[f["id"]], f.get("direction") == "out"
                attrs = {"node_id": f["id"], "node_type": "file"}
                if f.get("sources"):
                    attrs["src"] = "; ".join(src_label(self.ctx["manifest"], s) for s in f["sources"])
                    attrs["tooltip"] = "出典: " + attrs["src"]
                style = add_style(S["node"]["file"], self.ext["inferred"]) if f.get("inferred") else S["node"]["file"]
                page.vertex(f["id"], f"{esc(f['id'])}<br>{esc(f['label'])}", style, fg[0], fg[1], fg[2], fg[3], attrs=attrs)
                page.nodes[f["id"]] = [round(v, 1) for v in fg]
                at = self.file_port(fs, f)
                y0, y1, bus = g[1] + g[3] * at, fg[1] + fg[3] / 2, fg[0] - (FILE_GAP - FILE_BUS if out else FILE_BUS)
                pts = simplify([(g[0] + g[2], y0), (bus, y0), (bus, y1), (fg[0], y1)])
                ends = f"exitX=1;exitY={at};exitDx=0;exitDy=0;entryX=0;entryY=0.5;entryDx=0;entryDy=0;" if out \
                    else f"exitX=0;exitY=0.5;exitDx=0;exitDy=0;entryX=1;entryY={at};entryDx=0;entryDy=0;"
                if not out:
                    pts.reverse()
                page.edge(f"ref-{f['id']}", "", add_style(S["edge"]["ref"], ends), *((nid, f["id"]) if out else (f["id"], nid)), points=pts[1:-1])

    def draw_badges(self):
        """確認事項の番号（ノードの右肩）"""
        for n in self.main:
            qs = self.q_node.get(n["id"], [])
            if qs:
                g = self.geo[n["id"]]
                self.page.vertex(f"q-{n['id']}", qs[0] + ("他" if len(qs) > 1 else ""), self.ext["badge"], g[0] + g[2] - 30, g[1] - 8,
                                 50 if len(qs) > 1 else 44, 16, attrs={"tooltip": "確認事項: " + ", ".join(qs)})

    def draw_edges(self):
        """線。あとに書いた線が、先に書いた線をまたぐ（jumpStyle=arc）ので、縦の線がまたぐ順に書く"""
        S, ext, nodes = self.S, self.ext, self.nodes
        label_extra = "".join(p + ";" for p in S["edge"]["flow_label"].split(";") if p and p not in S["edge"]["flow"].split(";"))
        self.joints = joints(self.lines, self.E)
        kind = lambda e: e.get("kind") or ("system" if "system" in (nodes[e["from"]]["type"], nodes[e["to"]]["type"]) else "flow")
        for k in jump_order(self.lines, {k for k in self.lines if kind(self.E[k]) == "system"}):
            e, pts, (sd, en) = self.E[k], self.lines[k], self.sides[k]
            style = S["edge"]["system"] if kind(e) == "system" else S["edge"]["flow"]
            text, lab = self.edge_text(e), None
            if text:
                style = add_style(add_style(style, label_extra), ext["edge_label_bg"])
                b = self.lab[k]                                      # ラベルの真ん中を、線の始まりからの隔たりで書く
                lab = (-1, b[0] + b[2] / 2 - pts[0][0], b[1] + b[3] / 2 - pts[0][1])
                self.page.grow(*b)                                   # ラベルが図の端を越えると、書き出した画像が配置より大きくなる（照合シートの赤枠がずれる）
            (ex, ey), (nx, ny) = EXIT[sd], ENTRY[en]
            style = add_style(add_style(style, ext["line_jump"]),
                              f"exitX={ex};exitY={ey};exitDx=0;exitDy=0;entryX={nx};entryY={ny};entryDx=0;entryDy=0;")
            eid = self.page.edge(f"e-{e['from']}-{e['to']}", esc(text), style, e["from"], e["to"], points=pts[1:-1], label=lab)
            joint = [(x, y, dx, dy) for x, y, dx, dy in self.joints.get(k, ())]
            for x, y, dx, dy in joint:
                self.page.joint(eid, pts, (x, y), (dx, dy), ext["joint"], re.search(r"strokeColor=([^;]+)", style).group(1))
            self.page.edges.append(dict({"id": eid, "from": e["from"], "to": e["to"], "points": [[round(x, 1), round(y, 1)] for x, y in pts]},
                                        **({"label": [round(v, 1) for v in self.lab[k]]} if text else {}),
                                        **({"joints": [[round(x, 1), round(y, 1), dx, dy] for x, y, dx, dy in joint]} if joint else {})))


def fails(page):
    """配置の点検が FAIL にする所の数（箱の重なり・線が箱を貫く・線どうしの重なり・出典の字の重なり）"""
    from check_layout import page_problems
    return [text for kind, text in page_problems(page.layout()) if kind == "fail"]


def flow_page(fl, ctx):
    """フロー1本。分かれた道を横に並べて描き、配置の点検が FAIL にする所があれば、縦一列でも描いて、少ないほうを採る"""
    page = FlowDrawing(fl, ctx).build()
    bad = fails(page)
    if bad:
        plain = FlowDrawing(fl, ctx, spread=False).build()
        if len(fails(plain)) < len(bad):
            print(f"  {fl['flow_id']}: 横に並べると、線・箱が重なる所がある（{len(bad)} か所）。縦一列で描き直した")
            return plain
    return page


class OverviewDrawing:
    """全体構成のページ: 業務分類の階層（各フローへのリンク・結び付く資料・業務どうしの「続く」）と、資料の一覧・役割・資料間の関係"""
    BW, BH, DX, DY = 250, 64, 290, 80                                # 分類の箱の幅・高さ、階層1段の字下げ、行の送り
    DOC_DY = 84                                                      # 資料の箱の行の送り

    def __init__(self, ctx, flows, here):
        self.ctx, self.here = ctx, here
        self.S, self.hier = ctx["styles"], ctx["hierarchy"]
        self.L, self.ext = self.S["lane"], self.S["extensions"]
        self.page = Page("overview", "全体構成", self.S["model"])
        self.by_flow = {f["flow_id"]: f for f in flows}
        self.cats = ctx["taxonomy"].get("categories") or [
            {"id": f["flow_id"], "name": f["name"], "number": f.get("number", ""), "parent": f.get("parent"), "basis": f.get("basis", "llm")}
            for f in flows]
        ids = {c["id"] for c in self.cats}
        self.kids = {}                                               # 親の分類 → 子の分類
        for c in self.cats:
            self.kids.setdefault(c.get("parent") if c.get("parent") in ids else None, []).append(c)
        self.qcount = collections.Counter(q["flow"] for q in ctx["questions"] if q.get("flow"))
        self.x0, self.y0 = self.L["x0"], self.L["header_y"]
        self.pos, self.y = {}, self.y0 + 14                          # 分類 → 箱の位置／次の箱を置く y

    def build(self):
        page, S, x0, y0 = self.page, self.S, self.x0, self.y0
        page.vertex("title", "全体構成（業務分類の階層と資料）", add_style(S["text_style"], self.ext["title"]), x0, y0 - 52, 700, 30)
        page.vertex("sub-a", "■ 業務分類とフロー（青い箱をクリックするとフローのページへ。箱の下段は結び付く資料、右の線は業務どうしの「続く」）",
                    add_style(S["text_style"], "fontSize=12;fontStyle=1;"), x0, y0 - 18, 900, 20)
        for c in self.kids.get(None, []):
            self.category(c, 0)
        self.sequence()
        right = max([x for x, _ in self.pos.values()] + [x0]) + self.BW
        info_box(page, S, right + 60, y0 + 14, 450, self.summary_lines())
        y1 = max(self.y, y0 + 14) + 50
        page.vertex("sub-b", "■ 資料の一覧・役割と資料間の関係（列＝フォルダ）", add_style(S["text_style"], "fontSize=12;fontStyle=1;"), x0, y1 - 26, 600, 20)
        self.relations(self.documents(y1), y1)
        anchors(page, self.ext)
        return page

    def category(self, c, depth):
        """分類の箱を置き、その下に子の分類を字下げして置く"""
        S, page, BW, BH = self.S, self.page, self.BW, self.BH
        x, y = self.x0 + depth * self.DX, self.y
        self.y += self.DY
        fl = self.by_flow.get(c["id"])
        head = f"{c.get('number', '')} {c['name']}".strip()
        basis = "目次準拠" if c.get("basis") == "toc" else "LLM 分類"
        attrs = {"category": c["id"]}
        if fl:
            steps = sum(1 for n in fl["nodes"] if n["type"] in STEP_TYPES)
            sub = f"{c['id']}｜{steps} ステップ｜確認事項 {self.qcount.get(c['id'], 0)} 件｜{basis}"
            style = S["palettes"][0]["process_style"]
            if c["id"] in self.here:
                attrs["link"] = f"data:page/id,flow-{c['id']}"
            else:
                sub += "｜別ファイル"
        else:
            sub = f"{c['id']}｜分類（フローなし）｜{basis}"
            style = add_style(S["palettes"][1 % len(S["palettes"])]["header_style"], "fontSize=11;")
        if c.get("toc_ref"):
            attrs["tooltip"] = f"目次: {src_label(self.ctx['manifest'], c['toc_ref'])}「{c['toc_ref'].get('text', '')}」"
        tied = "・".join(labels().title(d) + ("（詳細）" if det else "") for d, _role, det in tied_docs(c, self.hier))
        page.vertex(f"cat-{c['id']}", f"{esc(head)}<br>{small(sub, S)}" + (f"<br>{small('資料: ' + tied, S)}" if tied else ""),
                    style, x, y, BW, BH, attrs=attrs)
        self.pos[c["id"]] = (x, y)
        for ch in self.kids.get(c["id"], []):
            self.category(ch, depth + 1)
            page.edge(f"tree-{c['id']}-{ch['id']}", "",
                      add_style(S["edge"]["flow"], "exitX=0.08;exitY=1;exitDx=0;exitDy=0;entryX=0;entryY=0.5;entryDx=0;entryDy=0;endArrow=none;strokeWidth=1;"),
                      f"cat-{c['id']}", f"cat-{ch['id']}", points=[(x + BW * 0.08, self.pos[ch["id"]][1] + BH / 2)])

    def sequence(self):
        """業務どうしの「続く」（資料をまたぐ受け渡しも、ここに出る）。箱の右を通す"""
        pos, BW, BH = self.pos, self.BW, self.BH
        of_h = {}                                                    # 業務の木の id → 分類
        for c in self.cats:
            if c.get("hierarchy_id") and c["id"] in pos:
                of_h.setdefault(c["hierarchy_id"], []).append(c["id"])
        style = add_style(self.S["edge"]["flow"], "exitX=1;exitY=0.5;exitDx=0;exitDy=0;entryX=1;entryY=0.5;entryDx=0;entryDy=0;"
                                                  "fontSize=10;" + self.ext["edge_label_bg"])
        k = 0
        for q in self.hier.get("sequence") or []:
            for a in of_h.get(q.get("from"), []):
                for b in of_h.get(q.get("to"), []):
                    xr = max(pos[a][0], pos[b][0]) + BW + 16 + 8 * (k % 4)
                    self.page.edge(f"seq-{k}", "続く", style, f"cat-{a}", f"cat-{b}", points=[(xr, pos[a][1] + BH / 2), (xr, pos[b][1] + BH / 2)])
                    k += 1

    def summary_lines(self):
        """階層の判定と、分類の根拠"""
        hier, tax, qs = self.hier, self.ctx["taxonomy"], self.ctx["questions"]
        lines = ["<b>階層構造の判定</b>",
                 HIERARCHY_LABEL.get(hier.get("is_hierarchical"), "未判定")
                 + (f"（根拠: {'・'.join(BASIS.get(b, b) for b in hier.get('basis') or [])}）" if hier.get("basis") else "")]
        if hier.get("rationale"):
            lines.append(esc(hier["rationale"]))
        lines.append("<b>業務分類の決め方</b>")
        lines.append({"toc": "目次の業務フロー一覧に準拠", "llm": "目次に一覧が無いため LLM が分類（確認事項を参照）",
                      "mixed": "目次に準拠し、目次に無い部分は LLM が分類"}.get(tax.get("basis"), "未設定"))
        if tax.get("rationale"):
            lines.append(esc(tax["rationale"]))
        lines.append(f"<b>確認事項 {len(qs)} 件</b>（高 {sum(q['severity'] == 'high' for q in qs)}・"
                     f"中 {sum(q['severity'] == 'mid' for q in qs)}・低 {sum(q['severity'] == 'low' for q in qs)}）")
        lines.append(f"作成: {self.ctx['today']}（asis-flow-skill）")
        return lines

    def doc_top(self, y1, row):
        return y1 + self.L["header_h"] + 34 + row * self.DOC_DY

    def documents(self, y1):
        """資料の一覧（フォルダ＝列）。{資料: (列, 行)} を返す"""
        S, L, page, LW = self.S, self.L, self.page, self.L["width"]
        roles = {d.get("doc_id"): d.get("role") for d in self.hier.get("docs") or []}
        folders = {}
        for d in self.ctx["manifest"]["docs"]:
            folders.setdefault("/".join(d["folder"]) or "（直下）", []).append(d)
        cell_of = {}
        tall = max(len(v) for v in folders.values()) if folders else 1
        for i, (fname, ds) in enumerate(folders.items()):
            p = S["palettes"][i % len(S["palettes"])]
            fx = self.x0 + i * LW
            page.vertex(f"folder-{i}-h", esc(fname), p["header_style"], fx, y1, LW, L["header_h"])
            page.vertex(f"folder-{i}-c", "", p["container_style"], fx, y1 + L["header_h"], LW, 30 + tall * self.DOC_DY)
            for j, d in enumerate(ds):
                note = "同一: " + labels().title(d["duplicate_of"]) if d.get("duplicate_of") else (f"{d.get('pages') or 0} ページ" if d.get("page_list") else "読めていない")
                if d.get("has_macro"):
                    note += "・マクロあり"
                if roles.get(d["doc_id"]):
                    note = ROLE.get(roles[d["doc_id"]], roles[d["doc_id"]]) + "・" + note
                page.vertex(f"doc-{d['doc_id']}", f"{esc(labels().title(d['doc_id']))}<br>{small(d['name'] + '｜' + note, S)}",
                            add_style(S["node"]["file"], "align=left;spacingLeft=6;"), fx + 15, self.doc_top(y1, j), LW - 70, 50,
                            attrs={"doc_id": d["doc_id"], "tooltip": d["name"] + (("\n" + d["render_note"]) if d.get("render_note") else "")})
                cell_of[d["doc_id"]] = (i, j)
        return cell_of

    def relations(self, cell_of, y1):
        """資料間の関係の線。隣どうしはまっすぐ、離れた資料は列の右の通り道と行の上のすき間を通す（ほかの資料の箱を横切らない）"""
        S, LW, x0 = self.S, self.L["width"], self.x0
        for k, r in enumerate(self.hier.get("doc_relations") or []):
            if r.get("from") not in cell_of or r.get("to") not in cell_of:
                continue
            style = S["edge"]["flow"] if r.get("type") in ("parent_of", "appendix_of", "basis_of") else S["edge"]["ref"]
            name = esc(REL.get(r.get("type"), r.get("type") or ""))
            (ca, ra), (cb, rb) = cell_of[r["from"]], cell_of[r["to"]]
            if (ca == cb and abs(ra - rb) == 1) or (ra == rb and abs(ca - cb) == 1):
                self.page.edge(f"rel-{k}", name, add_style(style, "fontSize=10;" + self.ext["edge_label_bg"]), f"doc-{r['from']}", f"doc-{r['to']}")
                continue
            xa = x0 + ca * LW + LW - 34 - 7 * (k % 3)
            yg = self.doc_top(y1, rb) - 10 - 6 * (k % 3)
            self.page.edge(f"rel-{k}", name,
                           add_style(style, "fontSize=10;exitX=1;exitY=0.5;exitDx=0;exitDy=0;entryX=0.5;entryY=0;entryDx=0;entryDy=0;" + self.ext["edge_label_bg"]),
                           f"doc-{r['from']}", f"doc-{r['to']}",
                           points=[(xa, self.doc_top(y1, ra) + 25), (xa, yg), (x0 + cb * LW + 15 + (LW - 70) / 2, yg)])


def overview_page(ctx, flows, here):
    return OverviewDrawing(ctx, flows, here).build()


def with_font(style, font=OUTPUT_FONT):
    """セルの style に書体を足す（テンプレート・様式が書体を決めていれば、そのまま）"""
    if "fontFamily=" in style:
        return style
    return add_style(style, f"fontFamily={font};") if style else f"fontFamily={font};"


def render(name, pages):
    """ページの並び → (draw.io の文字, 配置)。書き出し（write）と、点検の作り直し（check_flow.py）が使う。
    どのセル（箱・線・確認事項の欄）にも、書体（OUTPUT_FONT）を足す"""
    mx = ET.Element("mxfile", {"host": "app.diagrams.net", "agent": "asis-flow-skill", "version": "24.0.0"})
    for p in pages:
        d = copy.deepcopy(p.diagram)
        for c in d.iter("mxCell"):
            if c.get("vertex") == "1" or c.get("edge") == "1":
                c.set("style", with_font(c.get("style") or ""))
        mx.append(d)
    ET.indent(mx, space=" ")
    return ET.tostring(mx, encoding="unicode") + "\n", {"file": name, "pages": [
        dict({"index": i + 1, "id": p.id, "name": p.name, "bounds": [round(v, 1) for v in p.b], "nodes": p.nodes, "edges": p.edges, "captions": p.captions},
             **({"mark": p.mark} if p.mark else {}))
        for i, p in enumerate(pages)]}


def write(path, pages):
    text, layout = render(path.name, pages)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")
    ET.parse(path)                                                   # 書いたものが XML として読めることを確かめる
    save(path.with_suffix(".layout.json"), layout)


def figures(work, styles, split=False, write_questions=True):
    """書き出す図: [(ファイル名の後ろ（"" か "_<最上位の分類>"）, ページの並び)]。write_questions=False は点検用（questions.json を書かない）"""
    flows = load_flows(work)
    ctx = {"styles": styles, "manifest": manifest(work), "taxonomy": load(work / "taxonomy.json", {}) or {},
           "hierarchy": load(work / "structure" / "hierarchy.json", {}) or {}, "questions": collect_questions(work, write_questions),
           "today": datetime.date.today().isoformat(), "page_ids": {f["flow_id"] for f in flows}}
    groups = [("", flows)]
    if split:
        cats = {c["id"]: c for c in ctx["taxonomy"].get("categories", [])}

        def top(i):
            seen = set()
            while cats.get(i, {}).get("parent") in cats and i not in seen:
                seen.add(i)
                i = cats[i]["parent"]
            return i
        g = {}
        for f in flows:
            g.setdefault(top(f["flow_id"]), []).append(f)
        groups = [(f"_{k}", v) for k, v in g.items()]
    out = []
    for suffix, fs in groups:
        here = {f["flow_id"] for f in fs}
        ctx["page_ids"] = here
        out.append((suffix, [overview_page(ctx, flows, here)] + [flow_page(f, ctx) for f in fs], len(fs)))
    return out, ctx


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("-w", "--work", required=True)
    ap.add_argument("-o", "--out")
    ap.add_argument("--split", action="store_true", help="最上位の業務分類ごとにファイルを分ける")
    ap.add_argument("--styles", default=str(ASSETS / "template_styles.json"))
    a = ap.parse_args()
    work = work_dir(a.work)
    styles = load(a.styles)
    if styles is None:
        sys.exit("template_styles.json が無い（先に harvest_template.py を実行する）")
    blocking(work)
    if not load_flows(work):
        sys.exit("flows/*.flow.json が無い")
    out = (work / pathlib.Path(a.out).expanduser()).resolve() if a.out else work / "out" / "業務フロー_as-is.drawio"   # 相対パスは作業フォルダから
    mine = out.parent == (work / "out").resolve()                    # 片付けるのは、作業フォルダの out/ の中だけ
    for old in (list(out.parent.glob(f"{out.stem}_*.drawio")) + ([] if not a.split else [out])) if mine else []:
        if old.exists():                                             # 分け方を変えたときの、前の回の図（残すと、古い図まで点検・照合される）
            old.unlink()
            old.with_suffix(".layout.json").unlink(missing_ok=True)

    groups, ctx = figures(work, styles, a.split)
    for suffix, pages, n in groups:
        path = out.with_name(out.stem + suffix + out.suffix)
        write(path, pages)
        print(f"{path}  （{len(pages)} ページ: 全体構成 ＋ フロー {n}）")
    print(f"確認事項 {len(ctx['questions'])} 件 → {work / 'questions.json'}")


if __name__ == "__main__":
    main()
