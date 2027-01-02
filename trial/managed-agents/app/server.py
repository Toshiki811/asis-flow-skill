#!/usr/bin/env python3
"""server.py — 画面（static/）と Managed Agents の間に立つ、薄いサーバー。

  python3 server.py                      # 手元で動かす（http://localhost:8000。この機械からしか開けない）
  APP_PASSWORD=… python3 server.py       # 公開する（合言葉を入れた人だけが使える。Dockerfile はこの形）

サーバーがすること: API キーを隠す・入力を zip にして渡す・出来事を画面の言葉に直す・費用の合計を守る。
サーバーがしないこと: 考える・道具を動かす・覚えておく。履歴も成果物も Anthropic の側にあるので、データベースは無く、いつ再起動してもよい。

環境変数:
  ANTHROPIC_API_KEY        公開するときに要る（手元では `ant auth login` のサインインでもよい）
  AGENT_ID・ENVIRONMENT_ID  agents.py が登録した ID（手元では .agents.json を読む）
  APP_PASSWORD             合言葉。無ければ、この機械の中だけで開く
  TOTAL_LIMIT_USD          全部の仕事を合わせた費用の上限（既定 5.00）
"""
import asyncio
import collections
import contextlib
import hashlib
import hmac
import json
import os
import pathlib
import re
import tempfile
import time
import unicodedata
import urllib.parse
import zipfile

import anthropic
import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles

HERE = pathlib.Path(__file__).resolve().parent
_ids = HERE / ".agents.json"
IDS = {**(json.loads(_ids.read_text(encoding="utf-8")) if _ids.exists() else {}),
       **{k: os.environ[k] for k in ("AGENT_ID", "ENVIRONMENT_ID") if os.environ.get(k)}}
PASSWORD = os.environ.get("APP_PASSWORD", "")
TOTAL = round(float(os.environ.get("TOTAL_LIMIT_USD", "5.00")) * 100)        # セント
MAX_UPLOAD = 30 * 1024 * 1024
KINDS = {"pptx", "ppt", "pdf", "xlsx", "xls", "xlsm", "docx", "doc", "png", "jpg", "jpeg", "csv", "txt", "md", "bas", "cls", "frm", "sql", "py", "vbs", "js", "ps1", "bat", "sh"}
BETA = "managed-agents-2026-04-01"
COOKIE = "asis_flow"

client = anthropic.AsyncAnthropic()
app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
money = asyncio.Lock()                                                       # 費用の枠を見てから使うまでを、1人ずつにする
misses = collections.deque(maxlen=50)                                        # 合言葉を間違えた時刻


# ---------------------------------------------------------------- 入口: 合言葉と、よその画面からの呼び出しを防ぐ
def sign(until):
    return hmac.new(hashlib.sha256(f"asis-flow:{PASSWORD}".encode()).digest(), str(until).encode(), "sha256").hexdigest()


def signed_in(request):
    if not PASSWORD:
        return True
    until, _, mark = request.cookies.get(COOKIE, "").partition(".")
    return until.isdigit() and int(until) > time.time() and hmac.compare_digest(mark, sign(until))


@app.middleware("http")
async def gate(request: Request, call_next):
    path = request.url.path
    if not PASSWORD and request.url.hostname not in ("localhost", "127.0.0.1"):
        return JSONResponse({"error": "合言葉が無いので、この機械の中からしか開けない"}, 403)
    if path.startswith("/api/") and path not in ("/api/login", "/api/health"):
        if not signed_in(request):
            return JSONResponse({"error": "合言葉を入れてください"}, 401)
    if request.method not in ("GET", "HEAD") and request.headers.get("x-app") != "asis-flow":
        return JSONResponse({"error": "この画面からの操作ではありません"}, 403)   # 独自の見出しは、よその画面からは付けられない
    size = request.headers.get("content-length", "")                         # 大きすぎる本文は、読み始める前に断る
    if request.method == "POST" and (not size.isdigit() or int(size) > (MAX_UPLOAD + (1 << 20) if path == "/api/jobs" else 64 * 1024)):
        return JSONResponse({"error": "合わせて 30MB までにしてください"}, 413)
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"
    return response


@app.exception_handler(anthropic.APIStatusError)
async def api_error(request, err):
    if err.status_code in (401, 403):
        return JSONResponse({"error": "Anthropic の認証が通りません。サーバーのキーか、サインインの期限を確かめてください"}, 502)
    said = (err.body or {}).get("error", {}).get("message", "") if isinstance(err.body, dict) else ""
    return JSONResponse({"error": f"Anthropic の API がエラーを返しました（{err.status_code}）{said}"}, 502)


@app.exception_handler(anthropic.APIConnectionError)
async def api_lost(request, err):
    return JSONResponse({"error": "Anthropic につながりません。少し待って、もう一度"}, 502)


@app.exception_handler(HTTPException)
async def http_error(request, err):
    return JSONResponse({"error": err.detail}, err.status_code)


@app.get("/api/health")
async def health():
    return {"ok": True}


@app.post("/api/login")
async def login(request: Request):
    now = time.time()
    if sum(t > now - 60 for t in misses) >= 10:
        raise HTTPException(429, "間違いが続いています。1分待ってください")
    body = await request.json()
    if not PASSWORD or not hmac.compare_digest(str(body.get("password", "")).encode(), PASSWORD.encode()):
        misses.append(now)
        raise HTTPException(401, "合言葉が違います")
    until = int(now) + 12 * 3600
    response = JSONResponse({"ok": True})
    https = request.headers.get("x-forwarded-proto", request.url.scheme) == "https"
    response.set_cookie(COOKIE, f"{until}.{sign(until)}", max_age=12 * 3600, httponly=True, samesite="strict", secure=https)
    return response


# ---------------------------------------------------------------- 費用: 仕事の上限の合計が、全体の上限を超えないようにする
def cost(s):
    return int(s.usage.list_cost.amount) if s.usage and s.usage.list_cost else 0


def cap(s):
    return int(s.budget.max_list_cost.amount) if s.budget else 0


def closed(s):
    return bool(s.archived_at) or s.status == "terminated"


async def jobs():
    return [s async for s in client.beta.sessions.list(agent_id=IDS["AGENT_ID"], include_archived=True, limit=100)]


async def ledger(all_jobs, without=None):
    """もう使った分と、まだ使われうる分の合計（セント）。続けられる仕事は上限の額、閉じた仕事は使った額、消した仕事は環境に控えた額"""
    env = await client.beta.environments.retrieve(IDS["ENVIRONMENT_ID"])
    gone = int((env.metadata or {}).get("deleted_cents", "0"))
    return gone + sum(cost(s) if closed(s) else max(cap(s), cost(s)) for s in all_jobs if s.id != without)


def view(s):
    return {"id": s.id, "title": s.title or "名前なし", "status": "closed" if closed(s) else s.status, "cost": cost(s) / 100, "cap": cap(s) / 100,
            "seconds": (s.usage.active_seconds or 0) if s.usage else 0, "created": s.created_at.isoformat()}


async def job(sid):
    """この仕事が、このアプリのものであることを確かめて返す（キーは、同じワークスペースのほかのセッションも読めてしまうため）"""
    if not re.fullmatch(r"sesn_[A-Za-z0-9]{1,64}", sid):
        raise HTTPException(404, "その仕事はありません")
    try:
        s = await client.beta.sessions.retrieve(sid)
    except anthropic.NotFoundError:
        raise HTTPException(404, "その仕事はありません")
    if s.agent.id != IDS["AGENT_ID"]:
        raise HTTPException(404, "その仕事はありません")
    return s


@app.get("/api/jobs")
async def list_jobs():
    every = await jobs()
    used = await ledger(every)
    return {"jobs": [view(s) for s in every], "total": TOTAL / 100, "free": max(0, TOTAL - used) / 100}


# ---------------------------------------------------------------- 仕事を始める・答える・止める・閉じる
KICKOFF = """入力は /mnt/session/uploads/input.zip です。次のとおり、工程1から工程9まで進めてください。

1. `python3 -m zipfile -e /mnt/session/uploads/input.zip /workspace/input` で取り出す。
2. 工程1〜3を行い、確認点①を ask_user で聞く。
3. 工程4・5を行い、確認点②を ask_user で聞く。
4. 工程6〜9を行い、納品候補を /mnt/session/outputs/ に置く。"""


def clean(name):
    """利用者のファイル名から、フォルダと危ない字を落とす"""
    name = unicodedata.normalize("NFC", pathlib.PurePosixPath((name or "").replace("\\", "/")).name)
    return re.sub(r'[\x00-\x1f<>:"|?*]', "_", name).strip(". ")[:120]


async def bundle(files, out):
    """受け取った資料を zip にまとめる（大きさと種類を見る）"""
    size, names = 0, set()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            name = clean(f.filename)
            ext = name.rpartition(".")[2].lower()
            if not name or ext not in KINDS:
                raise HTTPException(400, f"読めない種類のファイルです: {name or '名前なし'}")
            while name in names:
                name = "_" + name
            names.add(name)
            with z.open(name, "w") as dest:
                while chunk := await f.read(1 << 20):
                    size += len(chunk)
                    if size > MAX_UPLOAD:
                        raise HTTPException(413, "合わせて 30MB までにしてください")
                    dest.write(chunk)
    return names


@app.post("/api/jobs")
async def start(files: list[UploadFile] = File(default=[]), sample: bool = Form(False), note: str = Form(""), budget: float = Form(...)):
    cents = round(budget * 100)
    if cents < 50:
        raise HTTPException(400, "費用の上限は 0.50 ドル以上にしてください")
    if not sample and not files:
        raise HTTPException(400, "資料を選んでください")
    with tempfile.TemporaryFile() as tmp:
        if sample:
            tmp.write((HERE / "sample.zip").read_bytes())
            title = "架空の資料（経費精算）"
        else:
            names = sorted(await bundle(files, tmp))
            title = names[0].rpartition(".")[0] + (f" ほか{len(names) - 1}件" if len(names) > 1 else "")
        tmp.seek(0)
        async with money:
            free = TOTAL - await ledger(await jobs())
            if cents > free:
                raise HTTPException(400, f"全体の残りは {max(0, free) / 100:.2f} ドルです。上限を下げるか、済んだ仕事を閉じてください")
            given = await client.beta.files.upload(file=("input.zip", tmp, "application/zip"))
            s = await client.beta.sessions.create(
                agent=IDS["AGENT_ID"], environment_id=IDS["ENVIRONMENT_ID"], title=title[:200],
                resources=[{"type": "file", "file_id": given.id, "mount_path": "/input.zip"}],
                metadata={"input_file": given.id},
                budget={"type": "limit", "max_list_cost": {"amount": str(cents), "currency": "USD"}},
            )
    text = KICKOFF + (f"\n\n利用者からの伝言:\n{note.strip()[:2000]}" if note.strip() else "")
    await say(s.id, {"type": "user.message", "content": [{"type": "text", "text": text}]})
    return view(s)


async def say(sid, event):
    await client.beta.sessions.events.send(sid, events=[event])


@app.get("/api/jobs/{sid}")
async def show(sid: str):
    return view(await job(sid))


@app.post("/api/jobs/{sid}/answer")
async def answer(sid: str, request: Request):
    """確認点の答え（ask_user の結果）を返す"""
    await job(sid)
    body = await request.json()
    reply = {"answers": [{k: str(x.get(k, ""))[:1000] for k in ("id", "answer")} for x in body.get("answers", [])[:10]], "message": str(body.get("message", ""))[:2000]}
    await say(sid, {"type": "user.custom_tool_result", "custom_tool_use_id": str(body["ask"]), "content": [{"type": "text", "text": json.dumps(reply, ensure_ascii=False)}]})
    return {"ok": True}


@app.post("/api/jobs/{sid}/permit")
async def permit(sid: str, request: Request):
    """auto の判断がつかなかった操作を、人が許す・断る"""
    await job(sid)
    body = await request.json()
    await say(sid, {"type": "user.tool_confirmation", "tool_use_id": str(body["ask"]), "result": "allow" if body.get("allow") is True else "deny"})
    return {"ok": True}


@app.post("/api/jobs/{sid}/message")
async def message(sid: str, request: Request):
    await job(sid)
    text = str((await request.json()).get("text", "")).strip()[:4000]
    if not text:
        raise HTTPException(400, "文を入れてください")
    await say(sid, {"type": "user.message", "content": [{"type": "text", "text": text}]})
    return {"ok": True}


@app.post("/api/jobs/{sid}/stop")
async def stop(sid: str):
    await job(sid)
    await say(sid, {"type": "user.interrupt"})
    return {"ok": True}


@app.post("/api/jobs/{sid}/budget")
async def budget(sid: str, request: Request):
    """上限を変える。上限で止まっていた仕事は、上げると自動で続く"""
    s = await job(sid)
    cents = round(float((await request.json())["budget"]) * 100)
    async with money:
        free = TOTAL - await ledger(await jobs(), without=sid)
        if not cost(s) < cents <= free:
            raise HTTPException(400, f"{cost(s) / 100:.2f} ドルより多く、{max(0, free) / 100:.2f} ドルまでにしてください")
        return view(await client.beta.sessions.update(sid, budget={"type": "limit", "max_list_cost": {"amount": str(cents), "currency": "USD"}}))


@app.post("/api/jobs/{sid}/close")
async def close(sid: str):
    """仕事を閉じる。履歴と成果物は残り、使わなかった上限が空く"""
    s = await job(sid)
    if s.status not in ("idle", "terminated"):
        raise HTTPException(409, "動いています。先に止めてください")
    return view(await client.beta.sessions.archive(sid))


@app.delete("/api/jobs/{sid}")
async def delete(sid: str):
    """資料・履歴・成果物を、Anthropic の側から消す。使った額だけは控えておく"""
    s = await job(sid)
    if s.status not in ("idle", "terminated"):
        raise HTTPException(409, "動いています。先に止めてください")
    async with money:
        env = await client.beta.environments.retrieve(IDS["ENVIRONMENT_ID"])
        gone = int((env.metadata or {}).get("deleted_cents", "0")) + cost(s)
        await client.beta.environments.update(IDS["ENVIRONMENT_ID"], metadata={"deleted_cents": str(gone)})
        await client.beta.sessions.delete(sid)
    if given := (s.metadata or {}).get("input_file"):
        with contextlib.suppress(anthropic.NotFoundError):
            await client.beta.files.delete(given)
    return {"ok": True}


# ---------------------------------------------------------------- 成果物
async def outputs(s):
    given = {r.file_id for r in s.resources if r.type == "file"}             # 入力の写しも一覧に並ぶので、除く
    newest = {}
    async for f in client.beta.files.list(scope_id=s.id, betas=[BETA]):
        if f.downloadable and f.id not in given and (f.filename not in newest or newest[f.filename].created_at < f.created_at):
            newest[f.filename] = f
    return sorted(newest.values(), key=lambda f: f.filename)


@app.get("/api/jobs/{sid}/files")
async def list_files(sid: str):
    return [{"id": f.id, "name": f.filename, "size": f.size_bytes, "image": f.filename.lower().endswith(".png")} for f in await outputs(await job(sid))]


@app.get("/api/jobs/{sid}/files/{fid}")
async def get_file(sid: str, fid: str):
    f = next((x for x in await outputs(await job(sid)) if x.id == fid), None)
    if f is None:
        raise HTTPException(404, "そのファイルはありません")
    data = await (await client.beta.files.download(fid)).read()
    image = f.filename.lower().endswith(".png") and data.startswith(b"\x89PNG")
    name = urllib.parse.quote(pathlib.PurePosixPath(f.filename).name)
    return Response(data, media_type="image/png" if image else "application/octet-stream",
                    headers={"Content-Disposition": f"{'inline' if image else 'attachment'}; filename*=UTF-8''{name}", "Cache-Control": "private, max-age=3600"})


# ---------------------------------------------------------------- 出来事を、画面の言葉に直す
# スクリプトの名前・書いたファイルから、いまの工程と、していることを読む（エージェントに報告させると、その分の費用がかかる）
SCRIPTS = [(r"inventory\.py", 1, "資料を数える"), (r"render_pages\.py", 2, "ページを画像にする"), (r"detect_structure\.py", 3, "目次から階層を探す"),
           (r"--stage hierarchy", 3, "階層を点検する"), (r"pages\.py (batches|lines)|check_extract\.py", 4, "読み取った内容を確かめる"),
           (r"pages\.py (outline|digest|pagemap|terms|links|taxonomy|orphans)|--stage structure", 5, "用語と業務分類を整理する"),
           (r"draft_flow\.py", 6, "フローの下書きを作る"), (r"apply_edits\.py|renumber\.py|plan-flows|--stage flow", 6, "フローを組み立てる"),
           (r"build_drawio\.py|build_excel_flow\.py|check_layout\.py|build_matrix\.py|run\.py", 7, "図と一覧表に書き出す"),
           (r"make_compare\.py|review\.py|--stage review", 8, "原典との照合を整理する"),
           (r"build_reports\.py|deliver\.py|--stage (reports|deliverables)", 9, "報告書をまとめる"), (r"/mnt/session/outputs", 0, "成果物を置く")]
WRITES = [(r"hierarchy\.json", 3, "階層の判定を書く"), (r"cards/([^/]+)/p(\d+)", 4, "ページを書き起こす"), (r"glossary\.json", 5, "用語をそろえる"),
          (r"taxonomy\.json", 5, "業務分類を書く"), (r"flows/([^/.]+)\.", 6, "フローを直す"), (r"review/", 8, "指摘の採否を決める")]


def work(name, i):
    """道具の呼び出しを (工程, していること) に直す。工程が分からなければ 0"""
    if name == "bash":
        cmd = str(i.get("command", ""))
        hits = [(n, label) for rx, n, label in SCRIPTS + WRITES if re.search(rx, cmd)]
        if hits:
            return max(n for n, _ in hits), "・".join(dict.fromkeys(label for _, label in hits[:2]))
        return 0, "コマンドを動かす"
    path = str(i.get("file_path") or i.get("path") or "")
    if name in ("write", "edit"):
        for rx, n, label in WRITES:
            if m := re.search(rx, path):
                return n, label + (f"（{int(m[2])}ページ目）" if n == 4 else "")
        return 0, "作業用のファイルを書く"
    if m := re.search(r"pages/[^/]+/p(\d+)\.png", path):
        return 0, f"{int(m[1])}ページ目の画像を見る"
    if "下見" in path:
        return 7, "描いた図を目で確かめる"
    return 0, "手順書を読む" if "/skills/" in path else "ファイルを読む"


def words(content):
    return "".join(b.text for b in content or [] if b.type == "text")


def tell(e):
    """Managed Agents の出来事を、画面が要る形だけに絞る。要らない出来事は None"""
    t = e.type
    if t == "agent.message":
        out = {"kind": "say", "text": words(e.content)}
    elif t == "agent.tool_use":
        step, label = work(e.name, e.input)
        out = {"kind": "work", "step": step, "text": label, "by": "reviewer" if getattr(e, "session_thread_id", None) else ""}
        if e.evaluated_permission == "ask":
            out = {"kind": "permit", "ask": e.id, "text": f"{e.name}: {json.dumps(e.input, ensure_ascii=False)[:600]}"}
    elif t == "agent.custom_tool_use" and e.name == "ask_user":
        out = {"kind": "ask", "ask": e.id, "input": e.input}
    elif t == "user.custom_tool_result":
        out = {"kind": "answered", "ask": e.custom_tool_use_id, "text": words(e.content)}
    elif t == "user.tool_confirmation":
        out = {"kind": "answered", "ask": e.tool_use_id, "text": e.result}
    elif t == "user.message":
        out = {"kind": "you", "text": words(e.content)}
    elif t == "user.interrupt":
        out = {"kind": "stop"}
    elif t == "session.thread_created":
        out = {"kind": "work", "step": 8 if e.agent_name == "source-reviewer" else 0, "text": "照合の担当に渡す" if e.agent_name == "source-reviewer" else "手分けして読む", "by": ""}
    elif t == "agent.thread_message_received":
        out = {"kind": "work", "step": 8 if e.from_agent_name == "source-reviewer" else 0, "text": "照合の報告が届いた" if e.from_agent_name == "source-reviewer" else "分担の報告が届いた", "by": ""}
    elif t == "span.model_request_end":
        out = {"kind": "cost"}
    elif t == "session.status_running":
        out = {"kind": "state", "state": "running"}
    elif t == "session.status_idle":
        out = {"kind": "state", "state": e.stop_reason.type}                 # requires_action・end_turn・budget_reached・retries_exhausted・refusal
    elif t in ("session.status_terminated", "session.deleted"):
        out = {"kind": "state", "state": "terminated"}
    elif t == "session.error":
        out = {"kind": "error", "text": getattr(e.error, "message", "") or e.error.type}
    else:
        return None
    return {"id": e.id, "at": e.processed_at.isoformat() if getattr(e, "processed_at", None) else "", **out}


async def follow(sid, put, live):
    """履歴を全部送ってから、新しい出来事を送り続ける。線が切れたら、つなぎ直して、抜けた分を履歴から拾う"""
    seen, failures = set(), 0

    async def emit(e):
        if getattr(e, "id", None) and e.id not in seen and getattr(e, "processed_at", None):
            seen.add(e.id)
            if out := tell(e):
                await put(out)

    while True:
        began = time.monotonic()
        try:
            if not live:                                                     # 閉じた仕事は、履歴だけ
                async for e in client.beta.sessions.events.list(sid, order="asc", limit=100):
                    await emit(e)
                return await put({"kind": "ready"})
            async with await client.beta.sessions.events.stream(sid) as stream:   # 先に線を開いてから、履歴を読む（逆だと、間の出来事を落とす）
                async for e in client.beta.sessions.events.list(sid, order="asc", limit=100):
                    await emit(e)
                await put({"kind": "ready"})
                async for e in stream:
                    await emit(e)
        except anthropic.APIStatusError as err:
            if 400 <= err.status_code < 500 and err.status_code not in (408, 409, 429):
                return await put({"kind": "lost", "text": f"出来事を受け取れません（{err.status_code}）"})
        except (anthropic.APIError, ConnectionError, OSError):
            pass
        failures = 1 if time.monotonic() - began > 30 else failures + 1      # しばらくつながっていたなら、失敗の続きとは数えない
        if failures > 8:
            return await put({"kind": "lost", "text": "Anthropic との線が切れました。画面を開き直してください"})
        await asyncio.sleep(min(2 ** failures, 20))


@app.get("/api/jobs/{sid}/events")
async def events(sid: str):
    s = await job(sid)

    async def body():
        queue = asyncio.Queue()
        task = asyncio.create_task(follow(sid, queue.put, not closed(s)))
        try:
            while True:
                try:
                    out = await asyncio.wait_for(queue.get(), 15)
                    yield f"data: {json.dumps(out, ensure_ascii=False)}\n\n"
                except asyncio.TimeoutError:
                    yield ": まだつながっている\n\n"                           # 途中の機械に、黙っている線を切らせない
        finally:
            task.cancel()

    return StreamingResponse(body(), media_type="text/event-stream", headers={"Cache-Control": "no-store", "X-Accel-Buffering": "no"})


# ---------------------------------------------------------------- 画面
@app.get("/")
async def index():
    return FileResponse(HERE / "static" / "index.html", headers={"Cache-Control": "no-cache"})


app.mount("/static", StaticFiles(directory=HERE / "static"), name="static")


if __name__ == "__main__":
    if not {"AGENT_ID", "ENVIRONMENT_ID"} <= IDS.keys():
        raise SystemExit("先に python3 agents.py で登録する（公開するときは、AGENT_ID と ENVIRONMENT_ID を環境変数で渡す）")
    print("合言葉あり。外からも開ける" if PASSWORD else "合言葉（APP_PASSWORD）が無いので、この機械の中だけで開く", flush=True)
    uvicorn.run(app, host="0.0.0.0" if PASSWORD else "127.0.0.1", port=int(os.environ.get("PORT", "8000")), timeout_graceful_shutdown=3)
