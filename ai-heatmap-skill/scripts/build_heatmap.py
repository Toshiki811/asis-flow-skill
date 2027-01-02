#!/usr/bin/env python3
"""build_heatmap.py — 業務マトリクス一覧（asis-flow-skill の納品物）から、AI化ヒートマップ（xlsx・html）を作る。

  python3 scripts/build_heatmap.py <業務マトリクス一覧.xlsx か、それの入ったフォルダ> --to <出力先>
      --count 月                  件数込みの版: 処理時間に、業務ごとの件数を掛けて判定する（件数の期間を 日・週・月・年 で書く）。別のファイルに出る
      --high 30 --medium 10      「高」「中」の境を、分で決める（その数以上。書かなければ、時間の偏りから決める。--count のときは、期間あたりの分）

読むのは、シート「業務フローのノード一覧」（1行＝1ノード。担当・作業・動作の種類・処理時間）と、業務ごとの件数（シート「業務マトリクス」の、件数のセル。コメントの札で引く）。
行＝業務（1フロー）、列＝動作の種類。1つの欄＝その業務の、その動作の作業すべて。
AI化の余地（高・中・低）は、欄の作業の処理時間（1件あたり・分）の合計だけで決める。数字も判定も、LLM は作らない。
境の既定は、時間の長い欄から足していって、全体の約半分に届く所までが「高」、約8割に届く所までが「中」（ABC 分析）。
分で固定すると、短い作業ばかりの資料では「高」が無く、長い作業ばかりの資料では大半が「高」になり、どこから始めるかが分からない。

件数込みの版は、件数の入っていない業務を判定しない（0 件とも 1 件とも見ない）。判断で分かれた先の作業にも件数の全部を掛けるので、
判断の結果によっては通らない作業に「分岐による」の印を付ける。割合の数は資料に無いので、作らない。

止まるとき（FAIL。何も書き出さない）: ブックが無い・読めない／要る列が無い／処理時間が空・数でない作業がある／境が正しくない／
件数込みの版で、件数がどの業務にも無い・数でない。
列の順・見出しを変えた様式で出したブックは、となりの <ブックの名前>.columns.json（作業フォルダの out/ にある）を通して読む。
要るもの: openpyxl だけ（asis-flow-skill の部品は使わない）。
"""
import argparse
import datetime
import json
import pathlib
import re
import sys
import unicodedata
import zipfile
from decimal import ROUND_HALF_UP, Decimal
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
ALSO = ["順番", "ノード番号", "補足", "システム", "出典", "量", "行き先"]              # 無くても作れる列
GROUPS = [("受付・情報収集", ["受け取る", "調べる"]), ("計算・作成", ["計算する", "作成する"]), ("確認・承認", ["確認する", "判断する", "承認する"]),
          ("入力", ["入力する"]), ("出力・連絡・保管", ["出力する", "提出・回付する", "連絡する", "保管する"]), ("その他", ["その他"])]
KNOWN = {a for _g, actions in GROUPS for a in actions}
NOT_HUMAN = {"システムが処理する", "別のフローへ進む"}                       # 人の作業でない箱（時間は、ふつう 0 分）
TAG_COUNT = re.compile(r"^件数 (\S+)｜")                                # 件数のセルのコメントの 1 行目（業務マトリクス一覧が付ける札）
EXIT = re.compile(r"^(「.*?」)?→(?:（推定）|（システム連携）|（データ）)* ?(\S+)")   # 「行き先」の1行: 「ラベル」→（推定）行き先のノード番号 …
PERIODS = ["日", "週", "月", "年"]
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


def read_counts(wb):
    """業務ごとの件数: {フローID: セルの値}（空は None）"""
    got = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                tag = TAG_COUNT.match(c.comment.text) if c.comment else None
                if tag:
                    got[tag.group(1)] = c.value if text(c.value) else None
    return got


def number(v):
    """人がセルに入れた件数を、数として読む（120・「１２０」・「1,200件」）。読めなければ None"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v if v >= 0 else None
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(?:件|回)?", unicodedata.normalize("NFKC", str(v)).strip().replace(",", ""))
    return float(m.group(1)) if m else None


def by_branch(exits, choices):
    """分岐による作業（判断の結果によっては、通らずに終わる箱）の番号。exits: {番号: [行き先]}、choices: 行き先のどれか1つに進む箱（判断）。
    判断でない箱から線が2本出ていれば、両方に進むと見る。start から終わりまでたどれなければ None"""
    def ends(without):
        done, grew = set(), True                                          # without を通らずに終われる箱。終わりの側から、増えなくなるまで足す
        while grew:
            more = {n for n, to in exits.items() if n not in done and n != without
                    and (not to or (any if n in choices else all)(t in done or t not in exits for t in to))}
            done, grew = done | more, bool(more)
        return "start" in done
    return {n for n in exits if n != "start" and ends(n)} if ends(None) else None


def read_book(book):
    """{"tasks": 人の作業, "other": 対象外の箱, "counts": 業務ごとの件数のセル}"""
    try:
        wb = load_workbook(book, data_only=True)
    except Exception as e:                                                # 壊れている・暗号化されている・xlsx でない
        raise Stop(f"{book} を読めない（{type(e).__name__}）")
    ws, at, head = node_sheet(wb, book)
    lost = [n for n in NEED if n not in at]
    if lost:
        raise Stop(f"{book.name} のシート「{ws.title}」に、列 {'・'.join(lost)} が無い。処理時間の入る版の asis-flow-skill で書き出し直す。"
                   "見出しを変えた様式なら、作業フォルダの out/ にあるブックを指す（となりの .columns.json で、列の対応が分かる）")
    table, tasks, other, blank, exits = base_table(wb), [], [], [], {}
    choices = {}
    for row in ws.iter_rows(min_row=head + 1, values_only=True):
        t = {n: text(row[at[n]]) if n in at and at[n] < len(row) else "" for n in NEED + ALSO}
        minutes = row[at["処理時間（分）"]] if at["処理時間（分）"] < len(row) else None
        if t["ノード番号"]:
            outs = [x for x in map(EXIT.match, t["行き先"].split("\n")) if x]
            exits.setdefault(t["フローID"], {})[t["ノード番号"]] = [x.group(2) for x in outs]
            if t["ノード番号"].startswith("D-") or any(x.group(1) for x in outs):
                choices.setdefault(t["フローID"], set()).add(t["ノード番号"])
        if not t["動作の種類"] and minutes is None:                        # 開始・終了・帳票の行
            continue
        if isinstance(minutes, bool) or not isinstance(minutes, (int, float)) or minutes < 0:
            blank.append(f"{t['中分類']} の「{t['作業']}」（{text(minutes) or '空'}）")
            continue
        words = t["動作の種類"] or "その他"
        task = {"flow": t["フローID"], "major": t["大分類"], "minor": t["中分類"], "no": t["順番"], "node": t["ノード番号"], "lane": t["担当"], "label": t["作業"],
                "detail": t["補足"], "system": t["システム"], "source": t["出典"], "words": words, "minutes": num(minutes), "by": t["時間の根拠"]}
        if words in NOT_HUMAN:
            other.append(task)
        else:
            tasks.append({**task, "action": main_action(words, t["量"], table)})
    if blank:
        raise Stop(f"{book.name}: 処理時間の数が読めない作業が {len(blank)} 件: " + "、".join(blank[:5]) + ("…" if len(blank) > 5 else "") +
                   "。Excel で開いて保存し直すか（計算の結果が残る）、数を入れてから、やり直す")
    if not any(t["minutes"] for t in tasks):
        raise Stop(f"{book.name}: 時間のかかる人の作業が1件も無い")
    branch = {f: by_branch(x, choices.get(f, ())) for f, x in exits.items()}
    for t in tasks:                                                       # True＝判断の結果による／False＝全件で起きる／None＝線をたどれない
        t["branch"] = None if branch.get(t["flow"]) is None else t["node"] in branch[t["flow"]]
    return {"tasks": tasks, "other": other, "counts": read_counts(wb)}


def check_counts(got, book):
    """件数込みの版で使う {フローID: 件数}（入っていない業務は None）"""
    flows = dict.fromkeys(t["flow"] for t in got["tasks"])
    cells = {f: got["counts"].get(f) for f in flows}
    bad = [f"{f}（{v}）" for f, v in cells.items() if v is not None and number(v) is None]
    if bad:
        raise Stop(f"{book.name}: 件数を数として読めない業務がある: {'、'.join(bad)}。数だけを入れて、やり直す")
    counts = {f: None if v is None else num(number(v)) for f, v in cells.items()}
    if not any(counts.values()):
        raise Stop(f"{book.name}: 件数が、どの業務にも入っていない（または、どれも 0）。" + ("シート「業務マトリクス」の「件数」の欄（処理時間の行）に、業務ごとの件数を入れて保存してから、やり直す"
                   if got["counts"] else "件数の欄が見つからない（セルのコメントの札「件数 F01｜…」で探している。asis-flow-skill で書き出し直したブックに、件数を入れる）"))
    return counts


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
    """小数第1位まで（四捨五入。Excel の ROUND と同じ）。15.0 → 15、2.5 → 2.5"""
    v = float(Decimal(str(v)).quantize(Decimal("0.1"), ROUND_HALF_UP))
    return int(v) if v.is_integer() else v


def span(v, period):
    """画面に出す時間。件数込みは数が大きいので、60分から上は「時間」にする"""
    return f"{num(v / 60)}時間" if period and v >= 60 else f"{num(v)}分"


def make(got, high, medium, book, period=None):
    """ヒートマップの中身（xlsx も html も、ここからだけ作る）。period があれば、件数込みの版。
    minutes は判定に使う時間（件数込みなら、件数を掛けたもの）、each は1件あたりの時間。どちらも分"""
    tasks, other = got["tasks"], got["other"]
    counts = check_counts(got, book) if period else {}
    seen = [t["action"] for t in tasks]
    groups = [[g, [a for a in actions if a in seen]] for g, actions in GROUPS]
    groups[-1][1] += sorted({a for a in seen if a not in KNOWN})           # asis-flow-skill が動作の語を足したとき
    groups = [{"name": g, "actions": actions} for g, actions in groups if actions]
    rows = {}
    for t in tasks:
        n = counts[t["flow"]] if period else 1
        r = rows.setdefault(t["flow"], {"flow": t["flow"], "major": t["major"], "minor": t["minor"], "count": n if period else None, "judged": n is not None, "cells": {}})
        r["cells"].setdefault(t["action"], []).append({**t, "each": t["minutes"], "minutes": None if n is None else num(t["minutes"] * n)})
    for r in rows.values():
        add = lambda xs, key: num(sum(x[key] for x in xs)) if r["judged"] or key == "each" else None
        for a, ts in r["cells"].items():
            r["cells"][a] = {"minutes": add(ts, "minutes"), "each": add(ts, "each"), "soft": any(t["by"] != "人" for t in ts), "level": None,
                             "tasks": sorted(ts, key=lambda t: -t["each"])}
        r["total"] = add(r["cells"].values(), "minutes")
    rows = sorted(rows.values(), key=lambda r: [x["major"] for x in rows.values()].index(r["major"]))   # 同じ大分類を続ける（中の順は、もとのまま）
    cells = [c for r in rows if r["judged"] for c in r["cells"].values()]
    total = num(sum(c["minutes"] for c in cells))
    if not total:
        raise Stop(f"{book.name}: 件数を掛けた時間が、どれも 0 になる（件数の入っている業務の処理時間が 0）")
    auto = high is None
    if auto:
        high, medium = borders([c["minutes"] for c in cells])
    for c in cells:
        c["level"] = level(c["minutes"], high, medium)
    rank = sorted(({"row": i, "action": a, "minutes": c["minutes"], "level": c["level"], "share": c["minutes"] / total}
                   for i, r in enumerate(rows) if r["judged"] for a, c in r["cells"].items()), key=lambda x: -x["minutes"])
    model = {"book": book.name, "date": datetime.date.today().isoformat(), "title": f"{NAME}（件数込み・{period}あたり）" if period else NAME,
             "period": period, "per": f"{period}あたり" if period else "1件あたり", "high": num(high), "medium": num(medium), "auto": auto, "groups": groups, "rows": rows,
             "total": total, "rank": rank, "tasks": len(tasks), "soft": sum(t["by"] != "人" for t in tasks), "branch": sum(bool(t["branch"]) for t in tasks),
             "nocount": [name_of(r) for r in rows if not r["judged"]], "other": len(other), "other_minutes": num(sum(t["minutes"] for t in other))}
    # 件数込みの版で、いつも上に出す断り（分岐の無い業務だけなら、要らない）
    model["forks"] = ("判断で分かれた先の作業にも、件数の全部を掛けている。差し戻し・エラー対応のように起きる件の少ない作業は、実際より大きく出る。"
                      if period and any(t["branch"] is not False for t in tasks) else "")
    model["notes"] = notes(model)
    return model


def name_of(r):
    return r["major"] if r["minor"] in ("", "—") else r["minor"]


def notes(m):
    p = m["period"]
    out = [
        ["行と列", "行＝業務（業務マトリクス一覧の1フロー）、列＝動作の種類。1つの欄は、その業務の、その動作の作業すべて。斜線は、当たる作業が無い欄。"],
        ["AI化の余地", (f"欄の作業の、現行の処理時間（1件あたり）に件数を掛けた、{p}あたりの時間だけで決めている。" if p else "欄の作業の、現行の処理時間（1件あたり・分）の合計だけで決めている。")
                  + "時間のかかっている所ほど「高」。"
                  + ("境は、この資料の中の偏りから決めた（時間の長い欄から足して、全体の約半分に届く所までが「高」、約8割に届く所までが「中」）。" if m["auto"] else "")],
    ]
    if p:
        out += [
            ["件数", f"業務マトリクス一覧の「件数」の欄の値を、どの業務も「{p}の件数」として読んでいる。期間の違う数が混じっていると、比べられない。"
                   + (f"件数の入っていない業務 {len(m['nocount'])} 件（{'、'.join(m['nocount'])}）は判定せず、合計にも入れていない。" if m["nocount"] else "")],
            ["分岐の先の作業", "判断で分かれた先の作業にも、件数の全部を掛けている（それぞれの道へ進む割合が、資料に無いため）。差し戻し・エラー対応のように、起きる件の少ない作業ほど、実際より大きく出る。"
                         + (f"対象の作業 {m['tasks']} 件のうち {m['branch']} 件は、判断の結果によっては通らない作業で、作業の一覧に「分岐による」と出る。" if m["branch"] else "")],
        ]
    out += [
        ["見ていないこと", ("" if p else "件数・頻度と、") + "AI に向く作業か（責任の重さ・判断の難しさ・データの有無）は、判定に入れていない。"
                     "承認・判断の欄が「高」「中」のときは、AI に任せる所と人に残す所を、別に決める。"],
        ["処理時間", f"「{m['book']}」の値。「（仮）」は、仮の値（動作の種類と量から引いた目安）を含む欄。対象の作業 {m['tasks']} 件のうち、仮の値は {m['soft']} 件。"
                 "実際の時間を業務マトリクス一覧に入れて作り直すと、判定が変わる。"],
        ["足し方", ("" if p else "判断で分かれた先の作業も、全部足している（業務マトリクス一覧の「処理時間の合計」と同じ）。")
                + "2つの動きのある作業は、目安の時間が長いほうの列に入れ、2回は数えない。"],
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
EACH, SHOWN = "処理時間（分）", "属する欄の AI化の余地"
COUNT_HEAD = [("件数", 9), ("件数込みの時間（分）", 15), ("起きる件", 11)]          # 件数込みの版だけの列（時間の根拠の次に入る）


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
    p = m["period"]
    at_ = [n for n, _w in TASK_HEAD].index(SHOWN)
    head = TASK_HEAD[:at_] + (COUNT_HEAD if p else []) + TASK_HEAD[at_:]
    T = {name: col(i) for i, (name, _w) in enumerate(head, 1)}
    judged = COUNT_HEAD[1][0] if p else EACH                              # 判定に使う時間の列
    big = "#,##0" if p else None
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
    show = lambda x: f'IF({x}>=60,ROUND({x}/60,1)&"時間",{x}&"分")' if p else f'{x}&"分"'   # span と同じ
    text_ = lambda v: span(v, p)

    # 判定の基準（境は、ここの2つのセルだけ）
    rules.put(1, 1, "AI化の余地の境（黄色のセルを変えると、このブックの判定と色が変わる。HTML は、作り直すと変わる）", border=False, b=True, size=11).alignment = Alignment(vertical="center")
    for i, h in enumerate(["AI化の余地", "境（分）", "意味"], 1):
        rules.put(2, i, h, fill=HEAD, b=True)
    for r, lv, v, why in ((3, HIGH, m["high"], m["per"] + "、この分以上" + ("（時間の長い欄から足して、全体の約半分に届く所）" if m["auto"] else "")),
                          (4, MEDIUM, m["medium"], m["per"] + "、この分以上" + ("（同じく、約8割に届く所）" if m["auto"] else "") + "。「高」の境より小さい数にする"), (5, LOW, "—", "「中」の境に届かない")):
        rules.put(r, 1, lv, h="center", b=True)
        rules.put(r, 2, v, h="center", fill="FFF9C4" if r < 5 else None, color="0000FF" if r < 5 else INK, fmt=big if r < 5 else None)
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
    for c, (h, _w) in enumerate(head, 1):
        tasks.put(1, c, h, fill=HEAD, h="center", b=True)
    r = 1
    for s, row in enumerate(m["rows"], 2):                                # s: シート「時間の集計」での行
        for t in sorted((t for c in row["cells"].values() for t in c["tasks"]), key=lambda t: float(t["no"]) if re.fullmatch(r"\d+(\.0)?", t["no"]) else 0):
            r += 1
            one = {"フローID": t["flow"], "大分類": t["major"], "中分類": t["minor"], "順番": int(t["no"]) if t["no"].isdigit() else t["no"], "ノード番号": t["node"], "担当": t["lane"],
                   "作業": t["label"], "補足": t["detail"], "システム": t["system"], "動作の種類": t["action"], EACH: t["each"], "時間の根拠": t["by"], "出典": t["source"],
                   "件数": None, "起きる件": {True: "分岐による", False: "全件", None: "—"}[t["branch"]]}
            for c, name in enumerate(T, 1):
                if name == SHOWN and row["judged"]:
                    key = pick(f"$A{r}", f"${T['動作の種類']}{r}")
                    tasks.put(r, c, "=" + judge(f"SUMIFS({rng(judged)},{key})"), row["cells"][t["action"]]["level"], h="center", b=True)
                elif name == SHOWN:
                    tasks.put(r, c, "—", h="center")
                elif name == judged and p:
                    tasks.put(r, c, f"=ROUND({T[EACH]}{r}*{T['件数']}{r},1)" if row["judged"] else None, t["minutes"], v="top", h="center", fmt=big)
                elif name == "件数" and row["judged"]:
                    tasks.put(r, c, f"='{SUMS}'!$D{s}", row["count"], v="top", h="center", fmt=big)
                else:
                    tasks.put(r, c, one[name], v="top", h="center" if name in ("順番", EACH, "時間の根拠", "起きる件") else "left")
    paint(tasks.ws, f"{T[SHOWN]}2:{T[SHOWN]}{r}", f"${T[SHOWN]}2")
    tasks.ws.auto_filter.ref = f"A1:{col(len(head))}{r}"
    tasks.ws.freeze_panes = "A2"
    tasks.widths([w for _h, w in head])

    # 時間の集計（分）: ヒートマップと同じ並びの、数だけの表
    lead = ["フローID", "大分類", "中分類"] + (["件数"] if p else [])
    c0 = len(lead) + 1                                                    # 動作の列の始まり
    for c, h in enumerate(lead + acts + ["合計"], 1):
        sums.put(1, c, h, fill=HEAD, h="center", b=True)
    last, first, end = len(m["rows"]) + 1, col(c0), col(c0 + len(acts) - 1)
    for r, row in enumerate(m["rows"], 2):
        for c, v in enumerate([row["flow"], row["major"], row["minor"]] + ([row["count"]] if p else []), 1):
            sums.put(r, c, v, h="center" if c == 4 else "left", fmt=big if c == 4 else None)
        for c, a in enumerate(acts, c0):
            key, cell = pick(f"$A{r}", f"{col(c)}$1"), row["cells"].get(a)
            if row["judged"]:
                sums.put(r, c, f'=IF(COUNTIFS({key})=0,"",ROUND(SUMIFS({rng(judged)},{key}),1))', cell["minutes"] if cell else "", h="center", fmt=big)
            else:
                sums.put(r, c, None)
        sums.put(r, c0 + len(acts), f"=SUM({first}{r}:{end}{r})" if row["judged"] else "件数未入力", row["total"], h="center", b=True, fmt=big)
    sums.put(last + 1, 1, "合計", fill=HEAD, b=True)
    for c in range(2, c0):
        sums.put(last + 1, c, None, fill=HEAD)
    by_act = [num(sum(row["cells"][a]["minutes"] for row in m["rows"] if row["judged"] and a in row["cells"])) for a in acts] + [m["total"]]
    for c, v in enumerate(by_act, c0):
        sums.put(last + 1, c, f"=SUM({col(c)}2:{col(c)}{last})", v, fill=HEAD, h="center", b=True, fmt=big)
    sums.ws.freeze_panes = f"{col(c0)}2"
    sums.widths([9, 20, 26] + ([9] if p else []) + [11] * len(acts) + [12])

    # ヒートマップ
    top = 6                                                               # 見出しの2行目（中身は、この次の行から）
    h0 = 4 if p else 3                                                    # 動作の列の始まり（件数込みは、件数の列が入る）
    heat.put(1, 1, m["title"], border=False, size=16, b=True)
    says = "AI化の余地は、現行の作業にかかっている時間（" + ("1件あたりの時間 × 件数。" if p else "") + m["per"] + "）で付けた。"
    heat.put(2, 1, f'="{says}高＝"&{show(hi)}&"以上／中＝"&{show(mid)}&"以上／低＝"&{show(mid)}&"未満"',
             f"{says}高＝{text_(m['high'])}以上／中＝{text_(m['medium'])}以上／低＝{text_(m['medium'])}未満", border=False)
    heat.put(3, 1, f"もとの資料: {m['book']}　作成日: {m['date']}　対象の作業 {m['tasks']} 件のうち、処理時間が仮の値のもの {m['soft']} 件（「（仮）」の付く欄）"
             + (f"　件数の入っていない業務 {len(m['nocount'])} 件は、判定していない" if m["nocount"] else ""), border=False, color=PALE, size=9)
    if m["forks"]:
        heat.put(4, 1, m["forks"].rstrip("。") + "（シート「タスク一覧」の「起きる件」）", border=False, color=PALE, size=9)
    for r in (1, 2, 3, 4):
        heat.ws.cell(r, 1).alignment = Alignment(vertical="center")
    for c, h in ((1, "大分類"), (2, "中分類"), *([(3, f"件数（{p}）")] if p else []), (h0 + len(acts), "合計" if p else "合計（分）")):
        heat.put(top - 1, c, h, fill=HEAD, h="center", b=True)
        heat.put(top, c, None, fill=HEAD)
        heat.ws.merge_cells(start_row=top - 1, end_row=top, start_column=c, end_column=c)
    c = h0
    for g in m["groups"]:
        for i, a in enumerate(g["actions"]):
            heat.put(top - 1, c + i, g["name"] if i == 0 else None, fill=HEAD, h="center", b=True)
            heat.put(top, c + i, a, fill=HEAD, h="center", size=9)
        if len(g["actions"]) > 1:
            heat.ws.merge_cells(start_row=top - 1, end_row=top - 1, start_column=c, end_column=c + len(g["actions"]) - 1)
        c += len(g["actions"])
    start = top + 1
    whole_ = lambda at, v: (f"={show(at)}", text_(v)) if p else (f"={at}", v)   # 合計の欄
    for i, row in enumerate(m["rows"]):
        r, s = start + i, i + 2
        heat.put(r, 1, row["major"], b=True)
        heat.put(r, 2, row["minor"])
        if p and row["judged"]:
            heat.put(r, 3, f"='{SUMS}'!$D{s}", row["count"], h="center", fmt=big)
        elif p:
            heat.put(r, 3, "未入力", h="center", color=PALE)
        for k, a in enumerate(acts):
            c, cell, at = h0 + k, row["cells"].get(a), f"'{SUMS}'!{col(c0 + k)}{s}"
            if not cell:
                heat.put(r, c, None).fill = PatternFill("lightUp", fgColor=RULE)
                continue
            if not row["judged"]:
                heat.put(r, c, f"—\n1件 {cell['each']}分{'（仮）' if cell['soft'] else ''}", h="center", color=PALE)
                continue
            key = pick(f"'{SUMS}'!$A{s}", f"'{SUMS}'!{col(c0 + k)}$1")
            soft = f'COUNTIFS({key},{rng("時間の根拠")},"<>人")>0'
            heat.put(r, c, f'={judge(at)}&CHAR(10)&{show(at)}&IF({soft},"（仮）","")', f"{cell['level']}\n{text_(cell['minutes'])}{'（仮）' if cell['soft'] else ''}", h="center", b=True)
        if row["judged"]:
            heat.put(r, h0 + len(acts), *whole_(f"'{SUMS}'!{col(c0 + len(acts))}{s}", row["total"]), h="center", b=True)
        else:
            heat.put(r, h0 + len(acts), "—", h="center", color=PALE)
        heat.ws.row_dimensions[r].height = 36
    for i, row in enumerate(m["rows"]):                                   # 同じ大分類は、1つのセルにまとめる
        if i and m["rows"][i - 1]["major"] == row["major"]:
            continue
        span_ = next((k for k, x in enumerate(m["rows"][i:]) if x["major"] != row["major"]), len(m["rows"]) - i)
        if span_ > 1:
            heat.ws.merge_cells(start_row=start + i, end_row=start + i + span_ - 1, start_column=1, end_column=1)
    end_row = start + len(m["rows"])
    heat.put(end_row, 1, "合計" if p else "合計（分）", fill=HEAD, b=True)
    for c in range(2, h0):
        heat.put(end_row, c, None, fill=HEAD)
    for k, v in enumerate(by_act):
        heat.put(end_row, h0 + k, *whole_(f"'{SUMS}'!{col(c0 + k)}{last + 1}", v), fill=HEAD, h="center", b=True)
    paint(heat.ws, f"{col(h0)}{start}:{col(h0 + len(acts) - 1)}{end_row - 1}", f"{col(h0)}{start}")
    heat.ws.freeze_panes = f"{col(h0)}{start}"
    heat.ws.row_dimensions[1].height = 28
    heat.widths([20, 26] + ([10] if p else []) + [17 if p else 16 if len(g["actions"]) == 1 and len(g["name"]) > 5 else 14 if len(a) > 5 else 12 for g in m["groups"] for a in g["actions"]] + [11])

    # AI化候補の順
    names = ["順位", "大分類", "中分類", "動作の種類", "AI化の余地", f"処理時間（時間・{m['per']}）" if p else "処理時間（分）", "全体に占める割合"] + \
        (["1件あたり（分）", "件数"] if p else []) + ["作業（時間の長い順）", "担当"]
    for c, h in enumerate(names, 1):
        rank.put(1, c, h, fill=HEAD, h="center", b=True)
    whole = f"'{SUMS}'!${col(c0 + len(acts))}${last + 1}"
    for r, x in enumerate(m["rank"], 2):
        row, s = m["rows"][x["row"]], x["row"] + 2
        cell = row["cells"][x["action"]]
        ts, at = cell["tasks"], f"'{SUMS}'!{col(c0 + acts.index(x['action']))}{s}"
        for c, v in enumerate((r - 1, row["major"], row["minor"], x["action"]), 1):
            rank.put(r, c, v, h="center" if c == 1 else "left")
        rank.put(r, 5, "=" + judge(at), x["level"], h="center", b=True)
        if p:
            rank.put(r, 6, f"=ROUND({at}/60,1)", num(x["minutes"] / 60), h="center", fmt="#,##0.0")
            rank.put(r, 8, f"=SUMIFS({rng(EACH)},{pick(chr(39) + SUMS + chr(39) + '!$A' + str(s), '$D' + str(r))})", cell["each"], h="center")
            rank.put(r, 9, f"='{SUMS}'!$D{s}", row["count"], h="center", fmt=big)
        else:
            rank.put(r, 6, f"={at}", x["minutes"], h="center")
        rank.put(r, 7, f"=IF({whole}=0,0,{at}/{whole})", x["share"], h="center", fmt="0%")
        rank.put(r, len(names) - 1, "\n".join("・" + t["label"] + ("（分岐による）" if p and t["branch"] else "") for t in ts))
        rank.put(r, len(names), "、".join(dict.fromkeys(t["lane"] for t in ts)))
        rank.ws.row_dimensions[r].height = max(20, 16 * sum(1 + len(t["label"]) // 30 for t in ts) + 4)
    paint(rank.ws, f"E2:E{len(m['rank']) + 1}", "$E2")
    rank.ws.auto_filter.ref = f"A1:{col(len(names))}{len(m['rank']) + 1}"
    rank.ws.freeze_panes = "A2"
    rank.widths([6, 20, 26, 15, 13, 15, 17] + ([16, 9] if p else []) + [56, 24])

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
    page_ = (HERE / "assets" / "heatmap.html").read_text(encoding="utf-8").replace("<!--TITLE-->", escape(m["title"]))
    path.write_text(page_.replace("/*DATA*/null", body), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("book", help="業務マトリクス一覧.xlsx か、それの入ったフォルダ（asis-flow-skill の出力先）")
    ap.add_argument("--to", required=True, help="出力先のフォルダ（無ければ作る）")
    ap.add_argument("--count", choices=PERIODS, metavar="期間", help="件数込みの版を作る。業務マトリクス一覧の「件数」が、どの期間の件数か（日・週・月・年）")
    ap.add_argument("--high", type=float, help="「高」の境（分。--medium と一緒に指定する）")
    ap.add_argument("--medium", type=float, help="「中」の境（分）")
    a = ap.parse_args()
    try:
        if (a.high is None) != (a.medium is None) or a.high is not None and not 0 < a.medium < a.high:
            raise Stop("境は、--high と --medium の両方を、0 ＜ 中 ＜ 高 になるように指定する")
        book = find_book(a.book)
        got = read_book(book)
        m = make(got, a.high, a.medium, book, a.count)
    except Stop as e:
        sys.exit(f"FAIL  {e}")
    out = pathlib.Path(a.to).expanduser()
    out.mkdir(parents=True, exist_ok=True)
    stem = NAME + ("_件数込み" if a.count else "")
    write_xlsx(m, out / f"{stem}.xlsx")
    write_html(m, out / f"{stem}.html")
    say = lambda v: span(v, a.count)
    print(f"読んだブック: {book}\n書き出し: {out / stem}.xlsx・.html")
    print(f"業務 {len(m['rows'])}・作業 {m['tasks']} 件・合計 {say(m['total'])}（{m['per']}）。対象外の箱 {m['other']} 件" + (f"（{m['other_minutes']}分）" if m["other_minutes"] else ""))
    for lv, rule in ((HIGH, say(m["high"]) + "以上"), (MEDIUM, say(m["medium"]) + "以上"), (LOW, say(m["medium"]) + "未満")):
        xs = [x for x in m["rank"] if x["level"] == lv]
        print(f"  {lv}（{rule}）: {len(xs)} 欄・{say(sum(x['minutes'] for x in xs))}（{sum(x['share'] for x in xs):.0%}）")
    print("時間のかかっている順:")
    for i, x in enumerate(m["rank"][:5], 1):
        r = m["rows"][x["row"]]
        print(f"  {i}. {r['major']}／{r['minor']}「{x['action']}」 {x['level']} {say(x['minutes'])}（{x['share']:.0%}）" + (f" ＝ 1件 {r['cells'][x['action']]['each']}分 × {r['count']}件" if a.count else ""))
    if m["soft"]:
        print(f"注意: 処理時間 {m['tasks']} 件のうち {m['soft']} 件は仮の値。実際の時間を業務マトリクス一覧に入れて作り直すと、判定が変わる")
    if a.count:
        print(f"注意: 件数は、どの業務も「{a.count}の件数」として読んだ。期間の違う数が混じっていないかを確かめる")
        if m["branch"]:
            print(f"注意: 作業 {m['tasks']} 件のうち {m['branch']} 件は、判断の結果によっては通らない（分岐による）。件数の全部を掛けたので、起きる件の少ない作業ほど、実際より大きく出る")
        if m["nocount"]:
            print(f"注意: 件数の入っていない業務 {len(m['nocount'])} 件は、判定していない: {'、'.join(m['nocount'])}")
    elif any(v is not None for v in got["counts"].values()):
        print("案内: 業務マトリクス一覧に件数が入っている。--count <日・週・月・年> を付けると、件数込みの版も作れる")


if __name__ == "__main__":
    main()
