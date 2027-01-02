#!/usr/bin/env python3
"""build_heatmap.py — 業務マトリクス一覧（asis-flow-skill の納品物）から、AI化ヒートマップ（xlsx・html）を作る。

  python3 scripts/build_heatmap.py <業務マトリクス一覧.xlsx か、それの入ったフォルダ> --to <出力先>
      --high 30 --medium 10      「高」「中」の境を、分で決める（その数以上。書かなければ、時間の偏りから決める）

読むのは、シート「業務フローのノード一覧」（1行＝1ノード。担当・作業・動作の種類・処理時間）だけ。
行＝業務（1フロー）、列＝動作の種類。1つの欄＝その業務の、その動作の作業すべて。
AI化の余地（高・中・低）は、欄の作業の処理時間（1件あたり・分）の合計だけで決める。数字も判定も、LLM は作らない。
境の既定は、時間の長い欄から足していって、全体の約半分に届く所までが「高」、約8割に届く所までが「中」（ABC 分析）。
分で固定すると、短い作業ばかりの資料では「高」が無く、長い作業ばかりの資料では大半が「高」になり、どこから始めるかが分からない。

止まるとき（FAIL。何も書き出さない）: ブックが無い・読めない／要る列が無い／処理時間が空・数でない作業がある／境が正しくない。
列の順・見出しを変えた様式で出したブックは、となりの <ブックの名前>.columns.json（作業フォルダの out/ にある）を通して読む。
要るもの: openpyxl だけ（asis-flow-skill の部品は使わない）。
"""
import argparse
import datetime
import json
import pathlib
import re
import sys
import zipfile
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col

HERE = pathlib.Path(__file__).resolve().parent.parent
BOOK, NAME = "業務マトリクス一覧.xlsx", "AI化ヒートマップ"
NODES = ("業務フローのノード一覧", "ノード一覧")                          # 読むシート（あとのほうは、前の版の名前）
NEED = ["大分類", "中分類", "フローID", "担当", "作業", "動作の種類", "処理時間（分）", "時間の根拠"]
ALSO = ["順番", "ノード番号", "補足", "システム", "出典", "量"]              # 無くても作れる列
GROUPS = [("受付・情報収集", ["受け取る", "調べる"]), ("計算・作成", ["計算する", "作成する"]), ("確認・承認", ["確認する", "判断する", "承認する"]),
          ("入力", ["入力する"]), ("出力・連絡・保管", ["出力する", "提出・回付する", "連絡する", "保管する"]), ("その他", ["その他"])]
KNOWN = {a for _g, actions in GROUPS for a in actions}
NOT_HUMAN = {"システムが処理する", "別のフローへ進む"}                       # 人の作業でない箱（時間は、ふつう 0 分）
ACT_JOIN = "／"                                                       # 2つの動きのある作業（確認する／承認する）
HIGH, MEDIUM, LOW = "高", "中", "低"
SHARE = (0.5, 0.8)                                                    # 境の既定: 時間の長い欄から足した割合が、これにいちばん近い所


class Stop(Exception):
    """入力が足りない・おかしい（何も書き出さずに止まる）"""


# ---------- 読む ----------

def find_book(path):
    p = pathlib.Path(path).expanduser()
    if p.is_file():
        return p
    for d in (p, p / "納品物", p / "out", p / "asis-flow-work" / "out"):
        if (d / BOOK).is_file():
            return d / BOOK
    raise Stop(f"{BOOK} が見つからない: {p}（ブックか、asis-flow-skill の出力先のフォルダを指す）")


def text(v):
    return "" if v is None else str(v).strip()


def node_sheet(wb, book):
    """ノード一覧のシートと、{欄の名前: 列の番号}、見出しの行の番号"""
    side = book.with_name(book.stem + ".columns.json")                    # 書き出したときの列の対応（様式で、シート・列の名前を変えていても読める）
    known = json.loads(side.read_text(encoding="utf-8")).get("sheets", {}) if side.is_file() else {}
    for ws in wb.worksheets:
        s = known.get(ws.title, {})
        if s.get("canon") in NODES:
            return ws, {name: i for i, name in enumerate(s["columns"]) if name}, s.get("header_rows", 1)
    for ws in wb.worksheets:
        if ws.title in NODES:
            heads = [{text(v): i for i, v in enumerate(row) if text(v) in NEED + ALSO} for row in ws.iter_rows(max_row=10, values_only=True)]
            at = max(heads, key=len, default={})                          # 見出しの上に、題の行がある様式もある
            return ws, at, heads.index(at) + 1 if at else 1
    raise Stop(f"{book.name}: シート「{NODES[0]}」が無い（あるのは {'・'.join(wb.sheetnames)}）")


def base_table(wb):
    """処理時間の基準の表: {(動作の種類, 量): 分}。無ければ空"""
    d = wb.defined_names.get("処理時間の表")
    if d is None:
        return {}
    title, area = next(iter(d.destinations))
    rows = [[c.value for c in r] for r in wb[title][area.replace("$", "")]]
    return {(text(r[0]), text(h)): v for r in rows[1:] for h, v in zip(rows[0][1:], r[1:]) if isinstance(v, (int, float))}


def main_action(words, volume, table):
    """2つの動きのある作業は、基準の表で時間の長いほうの動作に入れる（仮の値も、そちらの値。2回は数えない）。表が無ければ、先に書いてあるほう"""
    acts = [a for a in words.split(ACT_JOIN) if a]
    size = re.split(r"[（(]", volume)[0]
    return max(acts, key=lambda a: table.get((a, size), 0))               # 同じ長さなら、先に書いてあるほう


def read_book(book):
    try:
        wb = load_workbook(book, data_only=True)
    except Exception as e:                                                # 壊れている・暗号化されている・xlsx でない
        raise Stop(f"{book} を読めない（{type(e).__name__}）")
    ws, at, head = node_sheet(wb, book)
    lost = [n for n in NEED if n not in at]
    if lost:
        raise Stop(f"{book.name} のシート「{ws.title}」に、列 {'・'.join(lost)} が無い。処理時間の入る版の asis-flow-skill で書き出し直す。"
                   "見出しを変えた様式なら、作業フォルダの out/ にあるブックを指す（となりの .columns.json で、列の対応が分かる）")
    table, tasks, other, blank = base_table(wb), [], [], []
    for row in ws.iter_rows(min_row=head + 1, values_only=True):
        t = {n: text(row[at[n]]) if n in at and at[n] < len(row) else "" for n in NEED + ALSO}
        minutes = row[at["処理時間（分）"]] if at["処理時間（分）"] < len(row) else None
        if not t["動作の種類"] and minutes is None:                        # 開始・終了・帳票の行
            continue
        if isinstance(minutes, bool) or not isinstance(minutes, (int, float)) or minutes < 0:
            blank.append(f"{t['中分類']} の「{t['作業']}」（{text(minutes) or '空'}）")
            continue
        words = t["動作の種類"] or "その他"
        task = {"flow": t["フローID"], "major": t["大分類"], "minor": t["中分類"], "no": t["順番"], "node": t["ノード番号"], "lane": t["担当"], "label": t["作業"],
                "detail": t["補足"], "system": t["システム"], "source": t["出典"], "words": words, "minutes": round(minutes, 1), "by": t["時間の根拠"]}
        if words in NOT_HUMAN:
            other.append(task)
        else:
            tasks.append({**task, "action": main_action(words, t["量"], table)})
    if blank:
        raise Stop(f"{book.name}: 処理時間の数が読めない作業が {len(blank)} 件: " + "、".join(blank[:5]) + ("…" if len(blank) > 5 else "") +
                   "。Excel で開いて保存し直すか（計算の結果が残る）、数を入れてから、やり直す")
    if not any(t["minutes"] for t in tasks):
        raise Stop(f"{book.name}: 時間のかかる人の作業が1件も無い")
    return tasks, other


# ---------- 判定 ----------

def level(minutes, high, medium):
    return HIGH if minutes >= high else MEDIUM if minutes >= medium else LOW


def borders(minutes):
    """欄の時間の並びから決めた、「高」「中」の境（分）。同じ分の欄は、同じ判定になる"""
    total, kinds = sum(minutes), sorted({m for m in minutes if m}, reverse=True)
    near = lambda vs, share: min(vs, key=lambda v: abs(sum(m for m in minutes if m >= v) / total - share))
    high = near(kinds, SHARE[0])
    lower = [v for v in kinds if v < high]
    return high, near(lower, SHARE[1]) if lower else num(high / 2)


def num(v):
    """15.0 → 15、2.5 → 2.5"""
    v = round(v, 1)
    return int(v) if float(v).is_integer() else v


def make(tasks, other, high, medium, book):
    """ヒートマップの中身（xlsx も html も、ここからだけ作る）"""
    seen = [t["action"] for t in tasks]
    groups = [[g, [a for a in actions if a in seen]] for g, actions in GROUPS]
    groups[-1][1] += sorted({a for a in seen if a not in KNOWN})           # asis-flow-skill が動作の語を足したとき
    groups = [{"name": g, "actions": actions} for g, actions in groups if actions]
    rows = {}
    for t in tasks:
        r = rows.setdefault(t["flow"], {"flow": t["flow"], "major": t["major"], "minor": t["minor"], "cells": {}})
        r["cells"].setdefault(t["action"], []).append(t)
    for r in rows.values():
        for a, ts in r["cells"].items():
            r["cells"][a] = {"minutes": num(sum(t["minutes"] for t in ts)), "soft": any(t["by"] != "人" for t in ts),
                             "tasks": sorted(ts, key=lambda t: -t["minutes"])}
        r["total"] = num(sum(c["minutes"] for c in r["cells"].values()))
    rows = sorted(rows.values(), key=lambda r: [x["major"] for x in rows.values()].index(r["major"]))   # 同じ大分類を続ける（中の順は、もとのまま）
    total = num(sum(r["total"] for r in rows))
    cells = [c for r in rows for c in r["cells"].values()]
    auto = high is None
    if auto:
        high, medium = borders([c["minutes"] for c in cells])
    for c in cells:
        c["level"] = level(c["minutes"], high, medium)
    rank = sorted(({"row": i, "action": a, "minutes": c["minutes"], "level": c["level"], "share": c["minutes"] / total}
                   for i, r in enumerate(rows) for a, c in r["cells"].items()), key=lambda x: -x["minutes"])
    soft = sum(t["by"] != "人" for t in tasks)
    model = {"book": book.name, "date": datetime.date.today().isoformat(), "high": num(high), "medium": num(medium), "auto": auto, "groups": groups, "rows": rows,
             "total": total, "rank": rank, "tasks": len(tasks), "soft": soft, "other": len(other), "other_minutes": num(sum(t["minutes"] for t in other))}
    model["notes"] = notes(model)
    return model


def notes(m):
    out = [
        ["行と列", "行＝業務（業務マトリクス一覧の1フロー）、列＝動作の種類。1つの欄は、その業務の、その動作の作業すべて。斜線は、当たる作業が無い欄。"],
        ["AI化の余地", "欄の作業の、現行の処理時間（1件あたり・分）の合計だけで決めている。時間のかかっている所ほど「高」。"
                  + ("境は、この資料の中の偏りから決めた（時間の長い欄から足して、全体の約半分に届く所までが「高」、約8割に届く所までが「中」）。" if m["auto"] else "")],
        ["見ていないこと", "件数・頻度と、AI に向く作業か（責任の重さ・判断の難しさ・データの有無）は、判定に入れていない。"
                     "承認・判断の欄が「高」「中」のときは、AI に任せる所と人に残す所を、別に決める。"],
        ["処理時間", f"「{m['book']}」の値。「（仮）」は、仮の値（動作の種類と量から引いた目安）を含む欄。対象の作業 {m['tasks']} 件のうち、仮の値は {m['soft']} 件。"
                 "実際の時間を業務マトリクス一覧に入れて作り直すと、判定が変わる。"],
        ["足し方", "判断で分かれた先の作業も、全部足している（業務マトリクス一覧の「処理時間の合計」と同じ）。2つの動きのある作業は、目安の時間が長いほうの列に入れ、2回は数えない。"],
    ]
    if m["other"]:
        out.append(["対象外", f"システムの自動処理と、別の業務へ続くだけの箱 {m['other']} 件は、人の作業でないので入れていない"
                    + (f"（業務マトリクス一覧では、合わせて {m['other_minutes']}分 が入っている）。" if m["other_minutes"] else "。")])
    return out


# ---------- Excel ----------

FONT = "Yu Gothic UI"
INK, PALE, HEAD, RULE = "1D1D1F", "6E6E73", "EEEEF0", "D2D2D7"
FILL = {HIGH: ("8F1A16", "FFFFFF"), MEDIUM: ("CC473A", "FFFFFF"), LOW: ("F0A095", INK)}   # 塗り・字（html の明るい色と同じ）
HEAT, RANK, TASKS, SUMS, RULES = NAME, "AI化候補の順", "タスク一覧", "時間の集計", "判定の基準"
TASK_HEAD = [("フローID", 9), ("大分類", 18), ("中分類", 22), ("順番", 6), ("ノード番号", 10), ("担当", 14), ("作業", 42), ("補足", 30), ("システム", 20),
             ("動作の種類", 14), ("処理時間（分）", 15), ("時間の根拠", 11), ("属する欄の AI化の余地", 13), ("出典", 36)]
T = {name: col(i) for i, (name, _w) in enumerate(TASK_HEAD, 1)}


def font(**kw):
    return Font(name=FONT, **{"size": 10, "color": INK, **kw})


class Sheet:
    """セルを書く。式には、計算の結果も添えて控える（計算をしない表示〔プレビュー・保護ビュー〕でも、値が出るように）"""

    def __init__(self, ws, results):
        self.ws, self.results = ws, results.setdefault(ws.title, {})

    def put(self, r, c, value, shown=None, fill=None, h="left", v="center", border=True, fmt=None, **kw):
        x = self.ws.cell(r, c, value)
        if isinstance(value, str):
            x.data_type = "f" if shown is not None else "s"               # 「=」で始まる作業名を、式にしない
        x.font, x.alignment = font(**kw), Alignment(horizontal=h, vertical=v, wrap_text=True)
        if fill:
            x.fill = PatternFill("solid", fgColor=fill)
        if border:
            x.border = Border(*[Side(style="thin", color=RULE)] * 4)
        if fmt:
            x.number_format = fmt
        if shown is not None:
            self.results[x.coordinate] = shown
        return x

    def widths(self, ws):
        for i, w in enumerate(ws, 1):
            self.ws.column_dimensions[col(i)].width = w


def paint(ws, area, first):
    """高・中・低の色（判定の字を見る条件付き書式。境を変えると、色も変わる）"""
    for lv, (bg, ink) in FILL.items():
        ws.conditional_formatting.add(area, FormulaRule(formula=[f'LEFT({first},1)="{lv}"'], fill=PatternFill("solid", bgColor=bg), font=Font(color=ink)))


def page(ws, rows=None):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation, ws.page_setup.paperSize, ws.page_setup.fitToHeight = "landscape", 9, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if rows:
        ws.print_title_rows = rows


def write_xlsx(m, path):
    wb, results = Workbook(), {}
    sheets = {n: Sheet(wb.active if i == 0 else wb.create_sheet(), {}) for i, n in enumerate([HEAT, RANK, TASKS, SUMS, RULES])}
    for n, s in sheets.items():
        s.ws.title, s.results = n, results.setdefault(n, {})
    heat, rank, tasks, sums, rules = sheets.values()
    acts = [a for g in m["groups"] for a in g["actions"]]
    hi, mid = f"'{RULES}'!$B$3", f"'{RULES}'!$B$4"
    judge = lambda x: f'IF({x}>={hi},"{HIGH}",IF({x}>={mid},"{MEDIUM}","{LOW}"))'
    n = m["tasks"] + 1
    rng = lambda name: f"'{TASKS}'!${T[name]}$2:${T[name]}${n}"
    pick = lambda flow, act: f'{rng("フローID")},{flow},{rng("動作の種類")},{act}'

    # 判定の基準（境は、ここの2つのセルだけ）
    rules.put(1, 1, "AI化の余地の境（黄色のセルを変えると、このブックの判定と色が変わる。HTML は、作り直すと変わる）", border=False, b=True, size=11).alignment = Alignment(vertical="center")
    for i, h in enumerate(["AI化の余地", "境（分）", "意味"], 1):
        rules.put(2, i, h, fill=HEAD, b=True)
    for r, lv, v, why in ((3, HIGH, m["high"], "1件あたり、この分以上" + ("（時間の長い欄から足して、全体の約半分に届く所）" if m["auto"] else "")),
                          (4, MEDIUM, m["medium"], "1件あたり、この分以上" + ("（同じく、約8割に届く所）" if m["auto"] else "") + "。「高」の境より小さい数にする"), (5, LOW, "—", "「中」の境に届かない")):
        rules.put(r, 1, lv, h="center", b=True)
        rules.put(r, 2, v, h="center", fill="FFF9C4" if r < 5 else None, color="0000FF" if r < 5 else INK)
        rules.put(r, 3, why)
    paint(rules.ws, "A3:A5", "$A3")
    rules.put(7, 1, "項目", fill=HEAD, b=True)
    rules.put(7, 2, "読み方", fill=HEAD, b=True)
    rules.ws.merge_cells("B7:C7")
    for r, (k, v) in enumerate(m["notes"], 8):
        rules.put(r, 1, k, v="top", b=True)
        rules.put(r, 2, v, v="top")
        rules.ws.merge_cells(start_row=r, end_row=r, start_column=2, end_column=3)
        rules.ws.row_dimensions[r].height = 16 * (1 + len(v) // 52) + 6
    rules.widths([18, 14, 84])

    # タスク一覧
    for c, (h, _w) in enumerate(TASK_HEAD, 1):
        tasks.put(1, c, h, fill=HEAD, h="center", b=True)
    r = 1
    for row in m["rows"]:
        for t in sorted((t for c in row["cells"].values() for t in c["tasks"]), key=lambda t: float(t["no"]) if re.fullmatch(r"\d+(\.0)?", t["no"]) else 0):
            r += 1
            one = dict(zip(T, [t["flow"], t["major"], t["minor"], t["no"], t["node"], t["lane"], t["label"], t["detail"], t["system"], t["action"], t["minutes"], t["by"], None, t["source"]]))
            for c, name in enumerate(T, 1):
                if name == "属する欄の AI化の余地":
                    key = pick(f"$A{r}", f"${T['動作の種類']}{r}")
                    tasks.put(r, c, "=" + judge(f"SUMIFS({rng('処理時間（分）')},{key})"), row["cells"][t["action"]]["level"], h="center", b=True)
                else:
                    tasks.put(r, c, num(one[name]) if name == "処理時間（分）" else int(one[name]) if name == "順番" and one[name].isdigit() else one[name],
                              v="top", h="center" if name in ("順番", "処理時間（分）", "時間の根拠") else "left")
    paint(tasks.ws, f"{T['属する欄の AI化の余地']}2:{T['属する欄の AI化の余地']}{r}", f"${T['属する欄の AI化の余地']}2")
    tasks.ws.auto_filter.ref = f"A1:{col(len(TASK_HEAD))}{r}"
    tasks.ws.freeze_panes = "A2"
    tasks.widths([w for _h, w in TASK_HEAD])

    # 時間の集計（分）: ヒートマップと同じ並びの、数だけの表
    for c, h in enumerate(["フローID", "大分類", "中分類"] + acts + ["合計"], 1):
        sums.put(1, c, h, fill=HEAD, h="center", b=True)
    last, first, end = len(m["rows"]) + 1, col(4), col(3 + len(acts))
    for r, row in enumerate(m["rows"], 2):
        for c, v in enumerate((row["flow"], row["major"], row["minor"]), 1):
            sums.put(r, c, v)
        for c, a in enumerate(acts, 4):
            key, cell = pick(f"$A{r}", f"{col(c)}$1"), row["cells"].get(a)
            sums.put(r, c, f'=IF(COUNTIFS({key})=0,"",ROUND(SUMIFS({rng("処理時間（分）")},{key}),1))', cell["minutes"] if cell else "", h="center")
        sums.put(r, 4 + len(acts), f"=SUM({first}{r}:{end}{r})", row["total"], h="center", b=True)
    sums.put(last + 1, 1, "合計", fill=HEAD, b=True)
    for c in (2, 3):
        sums.put(last + 1, c, None, fill=HEAD)
    by_act = [num(sum(row["cells"][a]["minutes"] for row in m["rows"] if a in row["cells"])) for a in acts] + [m["total"]]
    for c, v in enumerate(by_act, 4):
        sums.put(last + 1, c, f"=SUM({col(c)}2:{col(c)}{last})", v, fill=HEAD, h="center", b=True)
    sums.ws.freeze_panes = "D2"
    sums.widths([9, 20, 26] + [11] * len(acts) + [10])

    # ヒートマップ
    top = 6                                                               # 見出しの2行目（中身は、この次の行から）
    heat.put(1, 1, NAME, border=False, size=16, b=True)
    heat.put(2, 1, f'="AI化の余地は、現行の作業にかかっている時間（1件あたり）で付けた。高＝"&{hi}&"分以上／中＝"&{mid}&"分以上／低＝"&{mid}&"分未満"',
             f"AI化の余地は、現行の作業にかかっている時間（1件あたり）で付けた。高＝{m['high']}分以上／中＝{m['medium']}分以上／低＝{m['medium']}分未満", border=False)
    heat.put(3, 1, f"もとの資料: {m['book']}　作成日: {m['date']}　対象の作業 {m['tasks']} 件のうち、処理時間が仮の値のもの {m['soft']} 件（「（仮）」の付く欄）", border=False, color=PALE, size=9)
    for r in (1, 2, 3):
        heat.ws.cell(r, 1).alignment = Alignment(vertical="center")
    for c, h in ((1, "大分類"), (2, "中分類"), (3 + len(acts), "合計（分）")):
        heat.put(top - 1, c, h, fill=HEAD, h="center", b=True)
        heat.put(top, c, None, fill=HEAD)
        heat.ws.merge_cells(start_row=top - 1, end_row=top, start_column=c, end_column=c)
    c = 3
    for g in m["groups"]:
        for i, a in enumerate(g["actions"]):
            heat.put(top - 1, c + i, g["name"] if i == 0 else None, fill=HEAD, h="center", b=True)
            heat.put(top, c + i, a, fill=HEAD, h="center", size=9)
        if len(g["actions"]) > 1:
            heat.ws.merge_cells(start_row=top - 1, end_row=top - 1, start_column=c, end_column=c + len(g["actions"]) - 1)
        c += len(g["actions"])
    start = top + 1
    for i, row in enumerate(m["rows"]):
        r, s = start + i, i + 2
        heat.put(r, 1, row["major"], b=True)
        heat.put(r, 2, row["minor"])
        for c, a in enumerate(acts, 3):
            cell, at = row["cells"].get(a), f"'{SUMS}'!{col(c + 1)}{s}"
            if not cell:
                heat.put(r, c, None).fill = PatternFill("lightUp", fgColor=RULE)
                continue
            key = pick(f"'{SUMS}'!$A{s}", f"'{SUMS}'!{col(c + 1)}$1")
            soft = f'COUNTIFS({key},{rng("時間の根拠")},"<>人")>0'
            heat.put(r, c, f'={judge(at)}&CHAR(10)&{at}&"分"&IF({soft},"（仮）","")', f"{cell['level']}\n{cell['minutes']}分{'（仮）' if cell['soft'] else ''}", h="center", b=True)
        heat.put(r, 3 + len(acts), f"='{SUMS}'!{col(4 + len(acts))}{s}", row["total"], h="center", b=True)
        heat.ws.row_dimensions[r].height = 36
    for i, row in enumerate(m["rows"]):                                   # 同じ大分類は、1つのセルにまとめる
        if i and m["rows"][i - 1]["major"] == row["major"]:
            continue
        span = next((k for k, x in enumerate(m["rows"][i:]) if x["major"] != row["major"]), len(m["rows"]) - i)
        if span > 1:
            heat.ws.merge_cells(start_row=start + i, end_row=start + i + span - 1, start_column=1, end_column=1)
    end_row = start + len(m["rows"])
    heat.put(end_row, 1, "合計（分）", fill=HEAD, b=True)
    heat.put(end_row, 2, None, fill=HEAD)
    for c, v in enumerate(by_act, 3):
        heat.put(end_row, c, f"='{SUMS}'!{col(c + 1)}{last + 1}", v, fill=HEAD, h="center", b=True)
    paint(heat.ws, f"C{start}:{col(2 + len(acts))}{end_row - 1}", f"C{start}")
    heat.ws.freeze_panes = f"C{start}"
    heat.ws.row_dimensions[1].height = 28
    heat.widths([20, 26] + [16 if len(g["actions"]) == 1 and len(g["name"]) > 5 else 14 if len(a) > 5 else 12 for g in m["groups"] for a in g["actions"]] + [11])

    # AI化候補の順
    for c, h in enumerate(["順位", "大分類", "中分類", "動作の種類", "AI化の余地", "処理時間（分）", "全体に占める割合", "作業（時間の長い順）", "担当"], 1):
        rank.put(1, c, h, fill=HEAD, h="center", b=True)
    for r, x in enumerate(m["rank"], 2):
        row = m["rows"][x["row"]]
        ts = row["cells"][x["action"]]["tasks"]
        at = f"'{SUMS}'!{col(acts.index(x['action']) + 4)}{x['row'] + 2}"
        for c, v in ((1, r - 1), (2, row["major"]), (3, row["minor"]), (4, x["action"]), (8, "\n".join("・" + t["label"] for t in ts)), (9, "、".join(dict.fromkeys(t["lane"] for t in ts)))):
            rank.put(r, c, v, h="center" if c == 1 else "left")
        rank.put(r, 5, "=" + judge(f"F{r}"), x["level"], h="center", b=True)
        rank.put(r, 6, f"={at}", x["minutes"], h="center")
        whole = f"'{SUMS}'!${col(4 + len(acts))}${last + 1}"
        rank.put(r, 7, f"=IF({whole}=0,0,F{r}/{whole})", x["share"], h="center", fmt="0%")
        rank.ws.row_dimensions[r].height = max(20, 16 * sum(1 + len(t["label"]) // 30 for t in ts) + 4)
    paint(rank.ws, f"E2:E{len(m['rank']) + 1}", "$E2")
    rank.ws.auto_filter.ref = f"A1:I{len(m['rank']) + 1}"
    rank.ws.freeze_panes = "A2"
    rank.widths([6, 20, 26, 15, 13, 15, 17, 56, 24])

    for s, rows in ((heat, f"{top - 1}:{top}"), (rank, "1:1"), (tasks, "1:1"), (sums, "1:1"), (rules, None)):
        page(s.ws, rows)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    keep_results(path, results)


CELL = re.compile(r'<c r="([A-Z]+[0-9]+)"((?: [A-Za-z:]+="[^"]*")*)>(<f>[^<]*</f>)<v ?(?:/>|></v>)</c>')   # 式だけで、値の無いセル（openpyxl の書き方）


def keep_results(path, results):
    """式のセルに、計算の結果も書き足す（openpyxl は、式しか書かない）"""
    with zipfile.ZipFile(path) as z:
        data = {i.filename: z.read(i.filename) for i in z.infolist()}
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    names = [s.get("name") for s in ElementTree.fromstring(data["xl/workbook.xml"]).iterfind("m:sheets/m:sheet", ns)]
    for i, title in enumerate(names, 1):                                  # 新しく作ったブックなので、シートの並び＝ファイルの番号
        part, done = f"xl/worksheets/sheet{i}.xml", []

        def one(hit):
            at, attrs, f = hit.groups()
            v = results[title][at]
            done.append(at)
            attrs = re.sub(r' t="[^"]*"', "", attrs)
            return f'<c r="{at}"{attrs} t="str">{f}<v>{escape(v)}</v></c>' if isinstance(v, str) else f'<c r="{at}"{attrs}>{f}<v>{v}</v></c>'
        data[part] = CELL.sub(one, data[part].decode("utf-8")).encode("utf-8")
        if len(done) != len(results[title]):
            raise RuntimeError(f"{title}: 計算の結果を書けなかった式のセルが {len(results[title]) - len(done)} 個ある（openpyxl の書き方が変わった）")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, body in data.items():
            z.writestr(name, body)


# ---------- HTML ----------

def write_html(m, path):
    body = json.dumps(m, ensure_ascii=False).replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    page_ = (HERE / "assets" / "heatmap.html").read_text(encoding="utf-8")
    path.write_text(page_.replace("/*DATA*/null", body), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("book", help="業務マトリクス一覧.xlsx か、それの入ったフォルダ（asis-flow-skill の出力先）")
    ap.add_argument("--to", required=True, help="出力先のフォルダ（無ければ作る）")
    ap.add_argument("--high", type=float, help="「高」の境（分。--medium と一緒に指定する）")
    ap.add_argument("--medium", type=float, help="「中」の境（分）")
    a = ap.parse_args()
    try:
        if (a.high is None) != (a.medium is None) or a.high is not None and not 0 < a.medium < a.high:
            raise Stop("境は、--high と --medium の両方を、0 ＜ 中 ＜ 高 になるように指定する")
        book = find_book(a.book)
        m = make(*read_book(book), a.high, a.medium, book)
    except Stop as e:
        sys.exit(f"FAIL  {e}")
    out = pathlib.Path(a.to).expanduser()
    out.mkdir(parents=True, exist_ok=True)
    write_xlsx(m, out / f"{NAME}.xlsx")
    write_html(m, out / f"{NAME}.html")
    print(f"読んだブック: {book}\n書き出し: {out / NAME}.xlsx・.html")
    print(f"業務 {len(m['rows'])}・作業 {m['tasks']} 件・合計 {m['total']}分（1件あたり）。対象外の箱 {m['other']} 件" + (f"（{m['other_minutes']}分）" if m["other_minutes"] else ""))
    for lv, rule in ((HIGH, f"{m['high']}分以上"), (MEDIUM, f"{m['medium']}分以上"), (LOW, f"{m['medium']}分未満")):
        xs = [x for x in m["rank"] if x["level"] == lv]
        print(f"  {lv}（{rule}）: {len(xs)} 欄・{num(sum(x['minutes'] for x in xs))}分（{sum(x['share'] for x in xs):.0%}）")
    print("時間のかかっている順:")
    for i, x in enumerate(m["rank"][:5], 1):
        r = m["rows"][x["row"]]
        print(f"  {i}. {r['major']}／{r['minor']}「{x['action']}」 {x['level']} {x['minutes']}分（{x['share']:.0%}）")
    if m["soft"]:
        print(f"注意: 処理時間 {m['tasks']} 件のうち {m['soft']} 件は仮の値。実際の時間を業務マトリクス一覧に入れて作り直すと、判定が変わる")


if __name__ == "__main__":
    main()
