#!/usr/bin/env python3
"""flow_layout.py — 図の配置と、線の通し方（業務フロー・アクティビティ図に共通。build_drawio.py・build_activity.py が使う）。

配置（どの箱を、レーンの中の何列目・上から何行目に置くか）
  assign_spread  業務フロー: 本流（ふつうの終了に着く道）をまっすぐ下に、分かれた道は横の列に出す。レーンは、その分だけ横に広がる
  assign_cols    アクティビティ図: 同じく横に並べるが、繰り返しの中身は同じ列に置く（プログラムの並びのまま）
  assign_rows    縦一列（横に並べると線・箱が重なるときの、控え）
線の通し方（Router）
  箱の間の通り道（縦・横の格子）の上で、曲がり・交わり・長さのいちばん少ない道を探す。箱・出典・帳票は通らない。
  ・同じ箱へ入る線は、手前で合流する。1 つの判断から同じ側へ出る線は、頂点から 1 本で出て、行き先の上で分かれる
  ・行き先も出どころも違う線とは、重ねない・角で触れない。交わるときは、またぐ（draw.io の jumpStyle=arc。向きは jump_order）
  ・線のラベルは、その線だけが通る所に置く（ほかの線・箱・字と重ならない所を選ぶ）
余白の詰め（Squeeze）: 何も無い縦・横の帯を詰める。レーンの幅・行の間は、中身の分だけになる。
どれも、同じデータからは、いつも同じ結果になる（乱数・時間で打ち切る処理は使わない）。
"""
import bisect
import collections
import heapq

SIDE_MAX = 3                                                         # 条件に当たったときだけ行う処理が、箱いくつまでなら、当たらない側を本流とみるか


def back_edges(roots, adj):
    """戻りの線（たどっている途中のノードへ戻る線）の番号。roots の順に、深さ優先でたどって見つける"""
    color, back = {}, set()
    for r in roots:
        if color.get(r):
            continue
        color[r] = 1
        stack = [(r, iter(adj[r]))]
        while stack:
            u, it = stack[-1]
            for v, k in it:
                if color.get(v) == 1:
                    back.add(k)
                elif not color.get(v):
                    color[v] = 1
                    stack.append((v, iter(adj[v])))
                    break
            else:
                color[u] = 2
                stack.pop()
    return back


def flow_order(main, edges, after=None):
    """戻りの線を除いた向きに、ノードを並べる（前のノードがすべて並んだものから、flow.json に書かれた順）。
    戻り値は、(並び, 戻りの線の番号, ノード → 前のノード)。after は、線が無くても先に並べる相手（ノード → [相手]）"""
    mids = [n["id"] for n in main]
    idx = {i: k for k, i in enumerate(mids)}
    adj = {i: [] for i in mids}
    for k, e in enumerate(edges):
        adj[e["from"]].append((e["to"], k))
    back = back_edges([n["id"] for n in main if n["type"] == "start"] + mids, adj)
    indeg, preds, more = {i: 0 for i in mids}, {i: [] for i in mids}, {i: [] for i in mids}
    for k, e in enumerate(edges):
        if k not in back:
            indeg[e["to"]] += 1
            preds[e["to"]].append(e["from"])
    for v, ps in (after or {}).items():
        for p in ps:
            indeg[v] += 1
            preds[v].append(p)
            more[p].append(v)
    ready, order = [i for i in mids if indeg[i] == 0], []
    while ready:
        ready.sort(key=idx.get)
        u = ready.pop(0)
        order.append(u)
        for v in [v for v, k in adj[u] if k not in back] + more[u]:
            indeg[v] -= 1
            if indeg[v] == 0:
                ready.append(v)
    order += [i for i in mids if i not in order]
    return order, back, preds


def assign_rows(main, edges):
    """行（時系列）を決める: 戻りの線を除いた向きで、前のノードより下。同じレーンの同じ行には置かない。{ノード: 行}"""
    lane = {n["id"]: n["lane"] for n in main}
    order, _back, preds = flow_order(main, edges)
    row, taken = {}, set()
    for u in order:
        r = max([row[p] + 1 for p in preds[u] if p in row] or [0])
        while (lane[u], r) in taken:
            r += 1
        row[u] = r
        taken.add((lane[u], r))
    return row


def assign_cols(main, edges, cap):
    """分岐の先を横に並べる配置: レーンの中の列と、行を決める。戻り値は、({ノード: 列}, {ノード: 行})。
      ・長い方の道（ふつうの終了に着く道）は、同じ列をまっすぐ下。ほかの出口の先は、右の列へ順に
      ・条件に当たったときだけ行う短い処理（箱 SIDE_MAX 個まで）は右の列に出し、当たらない側を、まっすぐ下に
      ・右の列に出した先は、その先の全部（合流の手前まで）が入る列を取る。先に入った枝とぶつかれば、もう1つ右の列
      ・繰り返しは、中身も、抜けた先も、同じ列（抜けた先は、中身の全部より下）
      ・合流するノードは、入ってくる道のうち、いちばん左の列
    列は、1レーンに cap 個まで（超える分は、いちばん右の列に縦に並ぶ）"""
    first, back, _preds = flow_order(main, edges)
    mids = [n["id"] for n in main]
    lane = {n["id"]: n["lane"] for n in main}
    kind = {n["id"]: n["type"] for n in main}
    succ, pred = {i: [] for i in mids}, {i: [] for i in mids}
    for k, e in enumerate(edges):
        if k not in back and e["to"] not in succ[e["from"]]:
            succ[e["from"]].append(e["to"])
            pred[e["to"]].append(e["from"])
    goal = {i for i in mids if kind[i] == "end" and i == "end"} or {i for i in mids if kind[i] == "end"}
    height, good, below = {}, {}, {}
    for u in reversed(first):
        height[u] = 1 + max([height.get(v, 0) for v in succ[u]] or [0])
        good[u] = u in goal or any(good.get(v) for v in succ[u])
        below[u] = {u}.union(*[below.get(v, {v}) for v in succ[u]])  # そこからたどれるノード
    loops = {}                                                       # 繰り返しの頭 → 中身のノード
    for k in sorted(back):
        tail, head = edges[k]["from"], edges[k]["to"]
        body, todo = loops.setdefault(head, set()), [tail]
        while todo:
            x = todo.pop()
            if x != head and x not in body:
                body.add(x)
                todo += pred[x]
    after = {}
    for head, body in loops.items():                                 # 繰り返しを抜けた先（頭から抜けた先と、中から抜けて、ふつうの終了へ続く先）は、中身の全部より下。
        for x in [head] + sorted(body, key=mids.index):              # 中から抜けて、そのまま終わる枝（途中で終わる）は、抜ける判断の横に置ける
            for v in succ[x]:
                if v != head and v not in body and not (kind[v] == "end" and len(pred[v]) == 1) and not below[v] & body and (x == head or good[v]):
                    after[v] = [b for b in mids if b in body or b in after.get(v, [])]
    order, _back, preds = flow_order(main, edges, after)

    def main_way(vs):
        """同じ列をまっすぐ下へ進む先"""
        if len(vs) == 2:
            for f, v in (vs, vs[::-1]):                              # f へ飛ばす線と、f に合流する短い処理 v
                if f in below[v] and len([x for x in below[v] - below[f] if kind[x] != "end"]) <= SIDE_MAX:
                    return f
        return max(vs, key=lambda v: (good[v], height[v], -vs.index(v)))

    def depth(h, arm):
        """枝（h から先の、合流の手前まで）の、いちばん長い道のノードの数"""
        d = {}
        for x in reversed(order):
            if x in arm:
                d[x] = 1 + max([d.get(v, 0) for v in succ[x] if v in arm] or [0])
        return d.get(h, 1)

    col, row, want, taken, held, arms = {}, {}, {}, set(), {}, {}
    for u in order:
        c, base, arm, right = min(want.get(u) or [(0, {}, None, False)], key=lambda p: p[0])
        c, r = min(c, cap - 1), max([row[p] + 1 for p in preds[u] if p in row] or [0])
        busy = lambda c, r: ((lane[u], c), r) in taken or u not in arms.get(held.get(((lane[u], c), r)), {u})
        if arm is not None:                                          # 分かれた先の先頭: その先の全部（合流の手前まで）が入る所を取る
            arms[u], n = arm, depth(u, arm if right else {x for x in arm if lane[x] == lane[u]})
            while right and c < cap - 1 and any(busy(c, r + i) for i in range(n)):   # 右の列に出した先: ぶつかれば、もう1つ右の列
                c += 1
            while not right and any(busy(c, r + i) for i in range(n)) and r < len(mids) * 2:   # ほかのレーンへ出た先: ぶつかれば、下へ
                r += 1
            if not any(busy(c, r + i) for i in range(n)):
                held.update({((lane[u], c), r + i): u for i in range(n)})
        elif kind[u] == "end" and len(pred[u]) == 1:                 # 抜ける所ごとの終了の丸: 真下が埋まっていれば、右の列
            while c < cap - 1 and busy(c, r):
                c += 1
        while busy(c, r):
            r += 1
        col[u], row[u] = c, r
        taken.add(((lane[u], c), r))
        here, vs = dict(base, **{lane[u]: c}), succ[u]
        if not vs:
            continue
        keep = set(vs) if u in loops else {main_way(vs)}
        used = {lane[v]: 0 for v in vs if v in keep}                 # レーン → そのレーンで、右へいくつ出したか
        straight = set().union(*[below[m] for m in keep])
        for v in vs:
            off, arm, ctx = 0, None, here
            if v in keep or any(v in below[w] for w in vs if w != v):    # まっすぐ進む先・合流する先は、列を変えない
                if v in keep and lane[v] != lane[u] and len(vs) > 1:     # まっすぐ進む先が、ほかのレーン: そのレーンに、その先の分の場所を取る
                    arm = below[v] - set().union(*[below[w] for w in vs if w != v])
            elif lane[v] not in used:                                # そのレーンへ進む、はじめの枝: 列は変えない（u と同じレーンなら、そのまま下へ続く）
                used[lane[v]] = 0
                arm = below[v] - straight if lane[v] != lane[u] else None
            else:
                used[lane[v]] += 1
                off, arm = used[lane[v]], below[v] - straight
            home = [x for x in order if x in below[v] - straight and lane[x] == lane[u]] if lane[v] != lane[u] and v not in keep else []
            if home:                                                 # ほかのレーンへ出て、もとのレーンへ戻ってくる枝: 戻った所から先は、右の列
                used[lane[u]] = used.get(lane[u], 0) + 1
                ctx = dict(here, **{lane[u]: c + used[lane[u]]})
                want.setdefault(home[0], []).append((c + used[lane[u]], ctx, (below[v] - straight) & below[home[0]], True))
            want.setdefault(v, []).append((here.get(lane[v], 0) + off, ctx, arm, off > 0))
    return col, row


def assign_spread(main, edges, lanes):
    """業務フローの配置: レーンの中の列（本流を 0、左は負、右は正のあとで、左端を 0 にそろえる）と、行。戻り値は、({ノード: 列}, {ノード: 行})。lanes はレーンの id（左から）
      ・本流は、分かれるたびに、ふつうの終了に着く長い方の道をたどる。条件に当たったときだけ行う短い処理（箱 SIDE_MAX 個まで）は、本流にしない
      ・分かれた道は、ひと続きの道（枝）ごとに 1 列。空いている、いちばん近い列に置く。その先が左のレーンへ進む枝は左、ほかは右
      ・分かれた所の真下が空いている（本流がほかのレーンへ進んだ）ときは、枝も同じ列をまっすぐ下
      ・行は、前の箱がすべて済んだ次の行。戻りの線は数えない"""
    order, back, preds = flow_order(main, edges)
    mids = [n["id"] for n in main]
    lane = {n["id"]: n["lane"] for n in main}
    kind = {n["id"]: n["type"] for n in main}
    at = {l: i for i, l in enumerate(lanes)}
    succ = {i: [] for i in mids}
    for k, e in enumerate(edges):
        if k not in back and e["to"] not in succ[e["from"]] and e["to"] != e["from"]:
            succ[e["from"]].append(e["to"])
    goal = {i for i in mids if kind[i] == "end" and i == "end"} or {i for i in mids if kind[i] == "end"}
    row, height, good, below = {}, {}, {}, {}
    for u in order:
        row[u] = max([row[p] + 1 for p in preds[u] if p in row] or [0])
    for u in reversed(order):
        height[u] = 1 + max([height.get(v, 0) for v in succ[u]] or [0])
        good[u] = u in goal or any(good.get(v) for v in succ[u])
        below[u] = {u}.union(*[below.get(v, {v}) for v in succ[u]])

    def main_way(vs):
        if len(vs) == 2:
            for f, v in (vs, vs[::-1]):                              # f へ飛ばす線と、f に合流する短い処理 v
                if f in below[v] and len([x for x in below[v] - below[f] if kind[x] != "end"]) <= SIDE_MAX:
                    return f
        return max(vs, key=lambda v: (good[v], height[v], -vs.index(v)))

    done, chains = set(), []                                         # ひと続きの道: (分かれた所, [ノード])

    def walk(fork, u):
        chain = []
        while u is not None:
            chain.append(u)
            done.add(u)
            vs = succ[u]
            way = main_way(vs) if vs else None
            if way in done:                                          # 合流した: まだ通っていない先があれば、そちらへ続ける（合流する線は、横から入る）
                rest = [v for v in vs if v not in done]
                way = main_way(rest) if rest else None
            u = way
        chains.append((fork, chain))

    roots = [i for i in order if kind[i] == "start"] + order
    for r in roots:
        if r in done:
            continue
        k = len(chains)
        walk(None, r)
        while k < len(chains):
            for u in chains[k][1]:
                for v in succ[u]:
                    if v not in done:
                        walk(u, v)
            k += 1

    col, busy = {}, collections.defaultdict(list)                    # (レーン, 列) → 使っている行の範囲
    free = lambda l, c, a, b: all(b < a2 or b2 < a for a2, b2 in busy[(l, c)])
    for k, (fork, chain) in enumerate(chains):
        parts = []                                                   # レーンごとの、続いた部分: [レーン, 最初の行, 最後の行, ノード]
        for u in chain:
            if parts and parts[-1][0] == lane[u]:
                parts[-1][2] = row[u]
                parts[-1][3].append(u)
            else:
                parts.append([lane[u], row[u], row[u], [u]])
        last = {}                                                    # この枝が、そのレーンで前に使った列
        for l, a, b, us in parts:
            if fork is not None and l == lane[fork]:
                away = next((at[lane[x]] - at[l] for x in chain if lane[x] != l), 1)
                c0, step = last.get(l, col[fork]), -1 if away < 0 else 1
            else:
                toward = at[lane[fork]] - at[l] if fork is not None else 1
                c0, step = last.get(l, 0), -1 if toward < 0 else 1
            c = c0
            while not free(l, c, a, b):
                c += step
            busy[(l, c)].append((a, b))
            last[l] = c
            for u in us:
                col[u] = c
    for l in lanes:                                                  # 使っていない列を詰める
        used = sorted({col[i] for i in mids if lane[i] == l})
        for i in mids:
            if lane[i] == l:
                col[i] = used.index(col[i])
    return col, row


# ---- 線の通し方 ----

BEND, CROSS, TOUCH, OVER = 50, 130, 1500, 4000                       # 曲がり 1 回・交わり 1 か所・別の線に角で触れる・別の線に重なる
SIDE_OUT, SIDE_IN, TOP_BACK, SHARE, WRONG_DOWN, CLASH = 70, 80, 45, 90, 220, 900
TURN_BACK, RIDE, FORK_JOIN = 2, 0.4, 400                             # 進む向きと逆（ふつうの線の上向き）の長さ・合流したあとの長さに掛ける数／同じ判断の別の枝がまたぐ所での合流
CAPTION, LABEL = 2500, 500                                           # 出典の字・ほかの線のラベルを通る
NEAR, END_PAD = 7, 12                                                # これより近い平行な線は、重なって見える／端どうしがこれより近いと、つながって見える
DIRS = ((1, 0), (-1, 0), (0, 1), (0, -1))                            # 右・左・下・上
RIGHT, LEFT, DOWN, UP = range(4)
OUT_DIR = {"bottom": DOWN, "left": LEFT, "right": RIGHT}
IN_DIR = {"top": DOWN, "left": RIGHT, "right": LEFT}
TRACK_MIN = 6                                                        # 通り道どうしの、いちばん狭い間
LAB_H = 14                                                           # 線のラベルの高さ


def hits(a, b, pad=0):
    """2 つの四角 [x, y, 幅, 高さ] が重なるか"""
    return a[0] < b[0] + b[2] + pad and b[0] < a[0] + a[2] + pad and a[1] < b[1] + b[3] + pad and b[1] < a[1] + a[3] + pad


def simplify(pts):
    """同じ所・一直線に並ぶ中の点を除く"""
    out = []
    for p in pts:
        if out and abs(out[-1][0] - p[0]) < 0.01 and abs(out[-1][1] - p[1]) < 0.01:
            continue
        while len(out) > 1 and ((abs(out[-2][0] - out[-1][0]) < 0.01 and abs(out[-1][0] - p[0]) < 0.01) or (abs(out[-2][1] - out[-1][1]) < 0.01 and abs(out[-1][1] - p[1]) < 0.01)):
            out.pop()
        out.append(p)
    return out


class Router:
    """線を引く。box: {ノード: [x, y, 幅, 高さ]}・row: {ノード: 行}・kind: {ノード: 種別}・edges: [{"from","to"}]・texts: 線ごとのラベルの (文字, 幅)・
    xs / ys: 縦・横の通り道の候補・solid: 通れない四角・soft: 字（通らないほうがよい四角）・back: 戻りの線の番号・shut: {(ノード, 辺)} 使わない辺・down: {判断: 下から出す線の番号}"""

    def __init__(self, box, row, kind, edges, texts, xs, ys, solid, soft, back, shut, down):
        self.box, self.row, self.kind, self.edges, self.texts = box, row, kind, edges, texts
        self.back, self.shut, self.down = back, shut, down
        centers = [(x + w / 2, y + h / 2) for x, y, w, h in box.values()]
        self.xs, self.ys = self.tracks(xs, {c[0] for c in centers}), self.tracks(ys, {c[1] for c in centers})
        self.nx, self.ny = len(self.xs), len(self.ys)
        self.ix = {x: i for i, x in enumerate(self.xs)}
        self.iy = {y: j for j, y in enumerate(self.ys)}
        self.solid, self.soft = solid, soft
        self.hwall, self.vwall = set(), set()                        # 通れない、格子の 1 区間
        self.hcost, self.vcost = collections.defaultdict(float), collections.defaultdict(float)
        for r in solid:
            self.cover(r, 5, lambda d, key: (self.hwall if d == "h" else self.vwall).add(key))
        for r in soft:
            self.cover(r, 2, lambda d, key: (self.hcost if d == "h" else self.vcost).__setitem__(key, CAPTION))
        self.hocc, self.vocc = collections.defaultdict(list), collections.defaultdict(list)   # 区間 → そこを通る線
        self.hnear, self.vnear = collections.defaultdict(list), collections.defaultdict(list)   # 区間 → すぐ隣・すぐ先を通る線
        self.pts = collections.defaultdict(list)                     # 格子の点 → [(線, "h"・"v"・"c"（角）)]
        self.out_use, self.in_use = collections.defaultdict(list), collections.defaultdict(list)   # (ノード, 辺) → 出る線・入る線
        self.paths, self.ends, self.straight = {}, {}, {}            # 線 → 格子の点の並び／(出る辺, 入る辺)／まっすぐな部分（runs）
        self.side = None                                             # いま道を探している線の、出る辺
        self.labels = {}                                             # 線 → ラベルの四角
        self.lab_cells = {}

    @staticmethod
    def tracks(vs, must):
        """通り道の並び。must（箱の真ん中）は必ず入れ、ほかは、近すぎるもの（線が小さく折れて見える）を除く"""
        out = []
        for v in sorted(must):
            if not out or v - out[-1] > 0.01:
                out.append(v)
        for v in sorted(vs):
            i = bisect.bisect_left(out, v)
            if all(abs(v - o) >= TRACK_MIN for o in out[max(0, i - 1):i + 1]):
                out.insert(i, v)
        return out

    def cover(self, r, pad, mark):
        """四角 r（pad だけ広げる）にかかる、格子の区間に印を付ける"""
        x0, y0, x1, y1 = r[0] - pad, r[1] - pad, r[0] + r[2] + pad, r[1] + r[3] + pad
        for j in range(bisect.bisect_right(self.ys, y0), bisect.bisect_left(self.ys, y1)):
            for i in range(max(0, bisect.bisect_right(self.xs, x0) - 1), min(self.nx - 1, bisect.bisect_left(self.xs, x1))):
                mark("h", (i, j))
        for i in range(bisect.bisect_right(self.xs, x0), bisect.bisect_left(self.xs, x1)):
            for j in range(max(0, bisect.bisect_right(self.ys, y0) - 1), min(self.ny - 1, bisect.bisect_left(self.ys, y1))):
                mark("v", (i, j))

    def other(self, k, o):
        """線 k と o が、重なってはいけない 2 本か。重なってよいのは、同じ箱へ入る線（合流）と、同じ箱の同じ辺から出る線（分かれるまで）だけ"""
        a, b = self.edges[k], self.edges[o]
        if a["from"] == b["from"]:
            return a["to"] == b["to"] or self.ends[o][0] != self.side
        return a["to"] != b["to"]

    # ---- 出る所・入る所 ----

    def port(self, u, side):
        x, y, w, h = self.box[u]
        return {"bottom": (x + w / 2, y + h), "top": (x + w / 2, y), "left": (x, y + h / 2), "right": (x + w, y + h / 2)}[side]

    def stub(self, u, side):
        """辺から、いちばん近い通り道の点: (格子の点, 長さ)。箱・帳票に当たって出られなければ None"""
        if (u, side) in self.shut:
            return None
        x, y = self.port(u, side)
        if side in ("bottom", "top"):
            i = self.ix.get(x)
            j = bisect.bisect_right(self.ys, y + 1) if side == "bottom" else bisect.bisect_left(self.ys, y - 1) - 1
            if i is None or not 0 <= j < self.ny:
                return None
            seg = [x - 1, min(y, self.ys[j]), 2, abs(self.ys[j] - y)]
            far = abs(self.ys[j] - y)
        else:
            j = self.iy.get(y)
            i = bisect.bisect_right(self.xs, x + 1) if side == "right" else bisect.bisect_left(self.xs, x - 1) - 1
            if j is None or not 0 <= i < self.nx:
                return None
            seg = [min(x, self.xs[i]), y - 1, abs(self.xs[i] - x), 2]
            far = abs(self.xs[i] - x)
        own = self.box[u]
        if any(hits(seg, r) for r in self.solid if r is not own):
            return None
        return (i, j), far

    def starts(self, k):
        e, out = self.edges[k], []
        u, back, dec = e["from"], k in self.back, self.kind[e["from"]] == "decision"
        for side in ("bottom", "right", "left"):
            st = self.stub(u, side)
            if st is None:
                continue
            cost = st[1]
            if side == "bottom":
                cost += SIDE_OUT if back else WRONG_DOWN if dec and self.down.get(u) not in (None, k) else 0
            elif not back and not dec:
                cost += SIDE_OUT
            if self.in_use[(u, side)]:
                cost += CLASH
            if dec and self.out_use[(u, side)]:
                cost += SHARE
            out.append((side, st[0], cost))
        return out

    def goals(self, k):
        e, out = self.edges[k], {}
        v, back = e["to"], k in self.back
        for side in ("top", "left", "right"):
            st = self.stub(v, side)
            if st is None:
                continue
            cost = st[1] + (TOP_BACK if side == "top" and back else SIDE_IN if side != "top" and not back else 0)
            if self.out_use[(v, side)]:
                cost += CLASH
            out.setdefault((st[0], IN_DIR[side]), (side, cost))
        return out

    # ---- 探す ----

    def joins(self, k):
        """同じ箱へ入る線に合流できる点: {格子の点: (合流する線, その線の何番目の点か, そこから先の向き, 合流したあとの長さ)}"""
        out = {}
        for o, path in self.paths.items():
            if o == k or self.edges[o]["to"] != self.edges[k]["to"]:
                continue
            x0, y0 = self.port(self.edges[o]["from"], self.ends[o][0])
            far = self.port(self.edges[o]["to"], self.ends[o][1])
            rest = [0] * len(path)                                   # そこから箱までの長さ
            for n in range(len(path) - 1, -1, -1):
                x, y = self.xs[path[n][0]], self.ys[path[n][1]]
                rest[n] = abs(far[0] - x) + abs(far[1] - y) + (rest[n + 1] if n + 1 < len(path) else 0)
                far = (x, y)
            for n in range(len(path)):
                p = path[n]
                d = self.step_dir(p, path[n + 1]) if n + 1 < len(path) else IN_DIR[self.ends[o][1]]
                if abs(self.xs[p[0]] - x0) + abs(self.ys[p[1]] - y0) < 26:    # 出てすぐの所（ラベルのある所）では、合流しない
                    continue
                if n + 1 < len(path) and any(self.edges[q]["to"] != self.edges[k]["to"] for q in self.occ(p, d)):   # 途中で分かれる線の、分かれる前
                    continue
                if p not in out:
                    out[p] = (o, n, d, rest[n])
        return out

    @staticmethod
    def step_dir(p, q):
        return RIGHT if q[0] > p[0] else LEFT if q[0] < p[0] else DOWN if q[1] > p[1] else UP

    def occ(self, p, d, near=False):
        i, j = p
        h, v = (self.hnear, self.vnear) if near else (self.hocc, self.vocc)
        return h.get((i if d == RIGHT else i - 1, j), ()) if d in (RIGHT, LEFT) else v.get((i, j if d == DOWN else j - 1), ())

    def step_cost(self, k, p, d):
        """点 p から向き d へ、格子の 1 区間進むときの (費用, 次の点)。通れなければ None"""
        i, j = p
        if d in (RIGHT, LEFT):
            key = (i if d == RIGHT else i - 1, j)
            if not 0 <= key[0] < self.nx - 1 or key in self.hwall:
                return None
            cost, q = self.xs[key[0] + 1] - self.xs[key[0]] + self.hcost.get(key, 0), (i + (1 if d == RIGHT else -1), j)
        else:
            key = (i, j if d == DOWN else j - 1)
            if not 0 <= key[1] < self.ny - 1 or key in self.vwall:
                return None
            n = self.ys[key[1] + 1] - self.ys[key[1]]
            cost, q = n + self.vcost.get(key, 0) + (TURN_BACK * n if d == UP and k not in self.back else 0), (i, j + (1 if d == DOWN else -1))
        if any(self.other(k, o) for o in self.occ(p, d)) or any(self.other(k, o) for o in self.occ(p, d, near=True)):
            cost += OVER
        return cost, q

    def point_cost(self, k, p, d, d2):
        """点 p に向き d で入り、向き d2 で出るときの費用: 曲がり・ほかの線との交わり・角で触れる"""
        cost, here = 0 if d == d2 else BEND, self.pts.get(p)
        if here:
            along = "h" if d in (RIGHT, LEFT) else "v"
            for o, t in here:
                mine = self.edges[o]["from"] == self.edges[k]["from"] and not self.other(k, o)
                if d == d2:
                    if t == "c":
                        cost += 0 if mine else TOUCH if self.other(k, o) else CROSS
                    elif t != along:
                        cost += CROSS
                elif self.other(k, o):
                    cost += TOUCH
        return cost

    def find(self, k):
        """線 k の道: (格子の点の並び, 出る辺, 入る辺)。見つからなければ None。出る辺ごとに探して、いちばん安いもの"""
        goals, joins = self.goals(k), self.joins(k)
        best = None
        for start in sorted(self.starts(k), key=lambda s: s[2]) if goals or joins else []:
            got = self.find_from(k, start, goals, joins, best[0] if best else 1e18)
            if got and (best is None or got[0] < best[0]):
                best = got
        return best[1:] if best else None

    def find_from(self, k, start, goals, joins, limit):
        """start（出る辺, 格子の点, 費用）から出る道: (費用, 格子の点の並び, 出る辺, 入る辺)。limit より安い道が無ければ None"""
        self.side = start[0]
        spots = [(self.xs[p[0]], self.ys[p[1]]) for p, _d in goals]
        boxes = [(x, y, x, y) for x, y in spots]
        for o in {j[0] for j in joins.values()}:
            px = [self.xs[p[0]] for p in self.paths[o]]
            py = [self.ys[p[1]] for p in self.paths[o]]
            boxes.append((min(px), min(py), max(px), max(py)))

        def guess(p):
            x, y = self.xs[p[0]], self.ys[p[1]]
            return min(max(a - x, 0, x - c) + max(b - y, 0, y - d) for a, b, c, d in boxes)
        heap, best, prev, n = [], {}, {}, 0
        side, p, cost = start
        s = (p, OUT_DIR[side])
        best[s], prev[s] = cost, None
        heapq.heappush(heap, (cost + guess(p), n, cost, s))
        end = None                                                   # (費用, 最後の状態, ("port", 辺) か ("join", 線, 何番目))
        while heap:
            f, _n, cost, s = heapq.heappop(heap)
            if f >= (end[0] if end else limit):
                break
            if cost > best.get(s, 1e18):
                continue
            p, d = s
            for d2 in range(4):                                      # 入る所に着いた: 向きを変えて入ってもよい（上の通り道を横に来て、下へ）
                g = goals.get((p, d2))
                if g and d2 != d ^ 1:
                    total = cost + g[1] + self.point_cost(k, p, d, d2)
                    if end is None or total < end[0]:
                        end = (total, s, ("port", g[0]))
            j = joins.get(p)
            if j and j[2] != d ^ 1:
                bad = sum(TOUCH if self.other(k, o) else FORK_JOIN for o, _t in self.pts[p] if self.edges[o]["to"] != self.edges[k]["to"])
                total = cost + bad + 1 + RIDE * j[3]
                if end is None or total < end[0]:
                    end = (total, s, ("join", j[0], j[1]))
            for d2 in range(4):
                if d2 == d ^ 1:
                    continue
                st = self.step_cost(k, p, d2)
                if st is None:
                    continue
                c2 = cost + st[0] + self.point_cost(k, p, d, d2)
                s2 = (st[1], d2)
                if c2 < best.get(s2, 1e18) - 1e-9:
                    best[s2] = c2
                    prev[s2] = s
                    heapq.heappush(heap, (c2 + guess(st[1]), n, c2, s2))
                    n += 1
        if end is None:
            return None
        path, s = [], end[1]
        while s is not None:
            path.append(s[0])
            s = prev[s]
        path.reverse()
        if end[2][0] == "join":
            _j, o, n = end[2]
            return end[0], path + self.paths[o][n + 1:], side, self.ends[o][1]
        return end[0], path, side, end[2][1]

    # ---- 置く・外す ----

    def put(self, k, path, out_side, in_side, sign=1):
        """線 k の道を、格子の記録に足す（sign=-1 なら外す）"""
        e = self.edges[k]
        act = (lambda box, v: box.append(v)) if sign > 0 else (lambda box, v: box.remove(v))
        act(self.out_use[(e["from"], out_side)], k)
        act(self.in_use[(e["to"], in_side)], k)
        ds = [OUT_DIR[out_side]] + [self.step_dir(a, b) for a, b in zip(path, path[1:])] + [IN_DIR[in_side]]
        for n, p in enumerate(path):
            a, b = ds[n], ds[n + 1]
            act(self.pts[p], (k, "c" if a != b else "h" if a in (RIGHT, LEFT) else "v"))
        for a, b in zip(path, path[1:]):
            if a[1] == b[1]:
                act(self.hocc[(min(a[0], b[0]), a[1])], k)
            else:
                act(self.vocc[(a[0], min(a[1], b[1]))], k)
        runs = list(self.runs(path, out_side, in_side, e))
        for kind, c, lo, hi in runs:
            track, cells, near = (self.ys, self.xs, self.hnear) if kind == "h" else (self.xs, self.ys, self.vnear)
            for t in range(bisect.bisect_right(track, c - NEAR), bisect.bisect_left(track, c + NEAR)):
                pad = END_PAD
                for m in range(max(0, bisect.bisect_right(cells, lo - pad) - 1), min(len(cells) - 1, bisect.bisect_left(cells, hi + pad))):
                    if cells[m + 1] > lo - pad and cells[m] < hi + pad:
                        act(near[(m, t) if kind == "h" else (t, m)], k)
        if sign > 0:
            self.paths[k], self.ends[k], self.straight[k] = path, (out_side, in_side), runs
        else:
            del self.paths[k], self.ends[k], self.straight[k]

    def runs(self, path, out_side, in_side, e):
        """道の、まっすぐな部分: ("h"・"v", その y か x, 端, 端)。箱につながる端まで含む"""
        pts = self.points(path, out_side, in_side, e)
        for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
            yield ("h", y0, min(x0, x1), max(x0, x1)) if abs(y0 - y1) < 0.01 else ("v", x0, min(y0, y1), max(y0, y1))

    def points(self, path, out_side, in_side, e):
        return simplify([self.port(e["from"], out_side)] + [(self.xs[i], self.ys[j]) for i, j in path] + [self.port(e["to"], in_side)])

    def line(self, k):
        return self.points(self.paths[k], *self.ends[k], self.edges[k])

    def run(self):
        """全部の線を引く。まっすぐな線・短い線から引き、そのあと 1 本ずつ引き直す（あとから引いた線を見て、もっとよい道があれば移る）"""
        def key(k):
            e = self.edges[k]
            a, b = self.box[e["from"]], self.box[e["to"]]
            dx, dy = abs(a[0] + a[2] / 2 - b[0] - b[2] / 2), abs(self.row[e["to"]] - self.row[e["from"]])
            return (k in self.back, dx > 1 or dy > 1, dx > 1, dx + 100 * dy, k)
        todo = sorted(range(len(self.edges)), key=key)
        for k in todo:
            self.draw(k)
        for _ in range(4):
            moved = 0
            for k in todo:
                if k not in self.paths:
                    continue
                old = (self.paths[k], *self.ends[k])
                self.put(k, *old, sign=-1)
                self.drop_label(k)
                moved += self.draw(k) != old
            if not moved:
                break
        for k in todo:                                               # 線がそろってから、ラベルを置き直す
            self.drop_label(k)
        for k in sorted(self.paths):
            self.add_label(k)

    def draw(self, k):
        got = self.find(k)
        if got is None:
            return None
        self.put(k, *got)
        self.add_label(k)
        return got

    # ---- ラベル ----

    def drop_label(self, k):
        if self.labels.pop(k, None) is not None:
            for d, key in self.lab_cells.pop(k):
                (self.hcost if d == "h" else self.vcost)[key] -= LABEL

    def add_label(self, k):
        text, w = self.texts[k]
        if not text:
            return
        best = None
        for n, (cx, cy, on) in enumerate(self.label_spots(k, w)):
            r = [cx - w / 2, cy - LAB_H / 2, w, LAB_H]
            cost = n * 3 + sum(100 for b in self.solid if hits(r, b)) + sum(60 for b in self.soft if hits(r, b)) + sum(100 for o, b in self.labels.items() if hits(r, b))
            for o, runs in self.straight.items():
                for kind, c, lo, hi in runs:
                    seg = [lo, c - 1, hi - lo, 2] if kind == "h" else [c - 1, lo, 2, hi - lo]
                    if hits(r, seg) and not (on and (o == k or self.edges[o]["to"] == self.edges[k]["to"])):
                        cost += 50 if o != k else 20
            if best is None or cost < best[0]:
                best = (cost, r)
        self.labels[k] = best[1]
        cells = self.lab_cells.setdefault(k, [])
        self.cover(best[1], 1, lambda d, key: cells.append((d, key)))
        for d, key in cells:
            (self.hcost if d == "h" else self.vcost)[key] += LABEL

    def label_spots(self, k, w):
        """ラベルを置く所の候補（よい順）: (中心の x, y, 自分の線の上に乗せるか)。ほかの線と分かれたあとの、その線だけが通る所から選ぶ"""
        e, path, (out_side, in_side) = self.edges[k], self.paths[k], self.ends[k]
        mates = [o for o in self.paths if o != k and self.edges[o]["from"] == e["from"] and self.ends[o][0] == out_side]
        n = 0
        if mates:
            while n + 1 < len(path) and any(o in mates for o in self.occ(path[n], self.step_dir(path[n], path[n + 1]))):
                n += 1
            if not n and not any(o in mates for o in [q for q, _t in self.pts[path[0]]]):
                mates = []
        pts = [(self.xs[i], self.ys[j]) for i, j in path[n:]] + [self.port(e["to"], in_side)]
        if not mates:
            pts = [self.port(e["from"], out_side)] + pts
        pts = simplify(pts)
        runs = list(enumerate(zip(pts, pts[1:])))[:3]
        if mates:                                                    # 分かれたあとの線は、行き先の上の、縦の所に書く（ほかの枝の線から離れる）
            runs.sort(key=lambda r: abs(r[1][0][0] - r[1][1][0]) > 0.01)
        for m, ((x0, y0), (x1, y1)) in runs:
            if abs(x0 - x1) < 0.01:                                  # 縦の線: 出てすぐなら線の上、分かれた所なら線の右
                s = 1 if y1 > y0 else -1
                for off in (8, 16, 32, 48) if mates else (0, 16, 32, 48):
                    if abs(y1 - y0) < off + 18:
                        break
                    if m == 0 and not mates:
                        yield x0, y0 + s * (13 + off), True
                    yield x0 + 5 + w / 2, y0 + s * (13 + off), False
                    yield x0 - 5 - w / 2, y0 + s * (13 + off), False
            else:                                                    # 横の線: 線の上側（無理なら下側）
                s = 1 if x1 > x0 else -1
                for off in (0, 20, 40):
                    yield x0 + s * (5 + off + w / 2), y0 - 9, False
                    yield x0 + s * (5 + off + w / 2), y0 + 10, False
        x, y = pts[0]
        yield x, y + 13, True


def crossings(lines):
    """線どうしが交わる所: [(縦の線, 横の線, x, y)]。lines は {線: 折れ点}。端・角で触れるだけの所は数えない"""
    vs, hs, out = [], [], []
    for k, pts in lines.items():
        for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
            if abs(x0 - x1) < 0.01:
                vs.append((k, x0, min(y0, y1), max(y0, y1)))
            else:
                hs.append((k, y0, min(x0, x1), max(x0, x1)))
    for a, x, y0, y1 in vs:
        for b, y, x0, x1 in hs:
            if a != b and x0 + 1 < x < x1 - 1 and y0 + 1 < y < y1 - 1 and (a, b, x, y) not in out:
                out.append((a, b, x, y))
    return out


def joints(lines, edges):
    """合流の矢印を置く所: {線: [(x, y, 進む向きの x, y)]}。同じ箱へ入る線に、横から合流する所（まっすぐ続く線には付けない）。同じ所に同じ向きから来る線は、1 つだけ"""
    sign = lambda v: (v > 0.01) - (v < -0.01)

    def cells(pts):
        return [((x0, y0), (x1, y1), (sign(x1 - x0), sign(y1 - y0))) for (x0, y0), (x1, y1) in zip(pts, pts[1:])]
    out, seen = {}, set()
    for k in sorted(lines):
        segs = cells(lines[k])
        for (_a, p, d), (_p, _q, d2) in zip(segs, segs[1:]):        # 折れ点 p: 向き d で来て、d2 へ曲がる
            if d == d2:
                continue
            for o in lines:
                if o == k or edges[o]["to"] != edges[k]["to"] or (edges[o]["from"] == edges[k]["from"]):
                    continue
                on = [s for s in cells(lines[o]) if s[2] == d2 and min(s[0][0], s[1][0]) - 0.01 <= p[0] <= max(s[0][0], s[1][0]) + 0.01
                      and min(s[0][1], s[1][1]) - 0.01 <= p[1] <= max(s[0][1], s[1][1]) + 0.01 and (abs(s[1][0] - p[0]) > 0.01 or abs(s[1][1] - p[1]) > 0.01)]
                came = [s for s in cells(lines[o]) if s[2] == d and abs(s[1][0] - p[0]) < 0.01 and abs(s[1][1] - p[1]) < 0.01]
                if on and not came and (round(p[0], 1), round(p[1], 1), d) not in seen:
                    seen.add((round(p[0], 1), round(p[1], 1), d))
                    out.setdefault(k, []).append((p[0], p[1], *d))
    return out


def jump_order(lines, under=()):
    """線を書く順。draw.io は、あとに書いた線が、先に書いた線をまたぐ。縦の線がまたぐように、縦で交わる線を後ろに書く（互いにまたぐときは、先の番号から）。
    under は、ほかの線の下に敷く線（色の違う線。合流して重なる所は、ふつうの線の色に見せる）"""
    after = collections.defaultdict(set)
    for v, h, _x, _y in crossings(lines):
        after[v].add(h)
    out, left = [], sorted(lines, key=lambda k: (k not in under, k))
    while left:
        k = next((k for k in left if not after[k] & set(left) - {k}), left[0])
        out.append(k)
        left.remove(k)
    return out


# ---- 余白の詰め ----

class Widen:
    """幅を足す、座標の写し替え。gaps: [(ここから先を, これだけ先へ)]。同じ所は、大きいほうだけ"""

    def __init__(self, gaps):
        self.gaps = {}
        for at, w in gaps:
            self.gaps[at] = max(self.gaps.get(at, 0), w)

    def __call__(self, v):
        return v + sum(w for at, w in self.gaps.items() if v >= at)


class Squeeze:
    """中身のない帯を詰める、座標の写し替え。spans: 中身のある範囲 [(始め, 終わり)]・keep: 残す幅・only: この範囲の中だけ詰める [(始め, 終わり)]（None ならどこでも）"""

    def __init__(self, spans, keep, only=None):
        self.cuts = []                                               # (ここから先を, これだけ手前へ)
        end = None
        for a, b in sorted(spans):
            if end is not None and a - end > keep:
                for lo, hi in only if only is not None else [(end, a)]:
                    lo, hi = max(lo, end), min(hi, a)
                    if hi - lo > 0.5 and a - end - keep > 0.5:
                        cut = min(hi - lo, a - end - keep)
                        self.cuts.append((hi, cut))
                        break
            end = b if end is None else max(end, b)
        self.cuts.sort()

    def __call__(self, v):
        return v - sum(c for at, c in self.cuts if v >= at - 0.01)
