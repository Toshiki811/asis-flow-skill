#!/usr/bin/env python3
"""ma_trial.py — このスキルを Managed Agents（Anthropic が動かすエージェント）で、小さく試す。

  python3 ma_trial.py check              # 無料  認証が通るか・どのモデルを使うか
  python3 ma_trial.py setup              # 無料  スキル・環境・エージェントを登録する（1回だけ）
  python3 ma_trial.py run --budget 1.00  # 有料  架空の資料2つで、工程1〜3（階層の確認）まで動かして止まる
  python3 ma_trial.py reply "はい。…"    # 有料  確認の問いに答えて続ける（同じ上限の残りの中で）
  python3 ma_trial.py more --budget 1.50 # 有料  上限に達して止まった仕事を、上限を上げて続ける
  python3 ma_trial.py stop               # 無料  動いているセッションを止める（別の端末から）
  python3 ma_trial.py status             # 無料  いまの状態と、かかった費用
  python3 ma_trial.py fetch              # 無料  できたファイルを 出力/ に取ってくる
  python3 ma_trial.py cleanup            # 無料  登録したものを片付ける（セッションの履歴も消える）

費用を抑える仕掛けは3つ:
  1. 上限   --budget の額に達すると、Anthropic の側で止まる（手元のプログラムが落ちても効く。最後の1回分は超えることがある）
  2. 中断   run・reply の途中で Ctrl+C。中断を送り、止まったのを見届けてから終わる
  3. 範囲   工程3の確認点で止まるように頼み、読む資料も絞る

要るもの: Python 3.10 以上、`pip install anthropic`（架空の資料を作るのに、スキルと同じ pymupdf・python-pptx・openpyxl・pillow も）。
認証: `ant auth login`、または環境変数 ANTHROPIC_API_KEY。キーをこのファイルやリポジトリに書かない。
"""
import argparse
import io
import json
import pathlib
import subprocess
import sys
import tempfile
import time
import unicodedata
import zipfile

try:
    import anthropic
except ImportError:
    sys.exit("anthropic が入っていない。Python 3.10 以上で: pip install anthropic")

HERE = pathlib.Path(__file__).resolve().parent
SKILL_ROOT = HERE.parents[1]
STATE = HERE / ".state.json"          # 登録したものの ID の控え（リポジトリには入れない）
OUT = HERE / "出力"
BETA = "managed-agents-2026-04-01"    # files.list をセッションで絞るときだけ、自分で渡す（ほかは SDK が付ける）
NAME = "asis-flow-trial"

# エージェントの「人格」。アプリでは、利用者ごとに変えない部分をここに置く（変えない部分はキャッシュが効いて安い）
SYSTEM = """あなたは、業務マニュアルから as-is の業務フローを起こす担当者です。asis-flow-skill の手順に従います。
- 作業フォルダ（<WORK>）は /workspace/asis-flow-work。利用者に渡すファイルは /mnt/session/outputs/ に置く。
- この環境のスキルには、試験用に evals/ と、納品物のテンプレート（assets の xlsx・drawio）を入れていない。
- 利用者に確かめることがあるときは、問いを書いて、そこで手を止める。返事を推測して先へ進まない。
- 返事は日本語で、短く書く。"""

# 最初の依頼。範囲を工程3までに絞り、読む量も絞る（規約を全文読むと、それだけで費用の大半になる）
KICKOFF = """入力は /mnt/session/uploads/input.zip です（架空の「経費精算」の資料2つ）。次のとおり進めてください。

1. `python3 -m zipfile -e /mnt/session/uploads/input.zip /workspace/input` で取り出す。
2. asis-flow-skill の工程1（棚卸し）・工程2（ページ化）・工程3（階層の事前チェック）だけを行う。
3. 確認点①（階層の解釈と、縦軸の案）を示して、手を止める。工程4より先には進まない。サブエージェントは使わない。

これは費用を抑えた試験なので、読むのは次だけにしてください。
- `references/flow-rules.md` は「0. 大原則」と「2. 階層と業務分類」の章だけ（全文は読まない）
- `references/structure-guide.md` は「工程3」まで
- `references/schemas.md` は「階層の判定」の節だけ
- ページの画像は、表紙・目次と、判定に要る 3 枚まで

`check_flow.py --stage hierarchy` が FAIL 0 になったら、`manifest.json` と `structure/hierarchy.json`、確認点①の内容を書いた `確認点1.md` を /mnt/session/outputs/ に写してください。"""


# ---------------------------------------------------------------- 控え
def load():
    return json.loads(STATE.read_text(encoding="utf-8")) if STATE.exists() else {}


def save(state):
    STATE.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")


def need(state, key, hint):
    if key not in state:
        sys.exit(f"まだ無い: {key}。先に {hint}")
    return state[key]


# ---------------------------------------------------------------- 0. check
def pick_model(client, want):
    """want が系列の名前（opus・sonnet・haiku）なら、その系列の一番新しいモデルを API に聞いて選ぶ。モデルの ID ならそのまま使う"""
    if "-" in want:
        return want
    found = [m for m in client.models.list(limit=100) if m.id.startswith(f"claude-{want}-")]
    if not found:
        sys.exit(f"{want} のモデルが見つからない")
    return max(found, key=lambda m: m.created_at).id


def cmd_check(client, a):
    model = pick_model(client, a.model)
    next(iter(client.models.list(limit=1)), None)      # モデルの ID を渡されたときも、認証が通ることを確かめる
    print("認証: OK（モデルの一覧が取れた。ここまで費用はかからない）")
    print("使うモデル:", model)
    print("クレジットの残りは、この確認では分からない。足りないと、run の始めに billing のエラーが出る")


# ---------------------------------------------------------------- 1. setup（1回だけ。無料）
def pack_skill(templates=False):
    """スキルを zip にする。評価用の evals/ は入れない（試験の資料の正解が入っているため）。名前が日本語のテンプレートは、templates のときだけ入れる（工程1〜3では使わない）"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(SKILL_ROOT / "SKILL.md", "asis-flow-skill/SKILL.md")
        for top in ("scripts", "references", "assets"):
            for p in sorted((SKILL_ROOT / top).rglob("*")):
                rel = p.relative_to(SKILL_ROOT).as_posix()
                if p.is_file() and "__pycache__" not in rel and p.name != ".DS_Store" and (templates or rel.isascii()):
                    z.write(p, "asis-flow-skill/" + unicodedata.normalize("NFC", rel))
    return buf.getvalue()


def cmd_setup(client, a):
    state = load()
    if "skill_id" not in state:
        # (1) スキル: 業務の手順書。Claude Code で使っているものと同じファイルを渡す
        skill = client.skills.create(files=[("asis-flow-skill.zip", pack_skill(), "application/zip")])
        state["skill_id"] = skill.id
        save(state)
    print("スキル      ", state["skill_id"])

    if "environment_id" not in state:
        # (2) 環境: セッションごとに作られるコンテナの型。LibreOffice・python-pptx・openpyxl は最初から入っているので、足りない物だけ足す
        env = client.beta.environments.create(
            name=NAME,
            config={
                "type": "cloud",
                "packages": {"type": "packages", "apt": ["fonts-noto-cjk"], "pip": ["pymupdf", "oletools", "pillow"]},
                # 外へ出られる先を絞る。資料の中身が、知らない相手に送られないようにする
                "networking": {"type": "limited", "allow_package_managers": True},
            },
        )
        state["environment_id"] = env.id
        save(state)
    print("環境        ", state["environment_id"])

    if "agent_id" not in state:
        # (3) エージェント: モデル＋指示＋道具＋スキル。版がつくので、アプリは版を固定して使える
        model = pick_model(client, a.model)
        agent = client.beta.agents.create(
            name=NAME,
            model={"id": model, "effort": "medium"},
            system=SYSTEM,
            skills=[{"type": "custom", "skill_id": state["skill_id"]}],
            tools=[{
                "type": "agent_toolset_20260401",                         # bash・read・write・edit・glob・grep
                "default_config": {"permission_policy": {"type": "auto"}},  # 危ない操作は、サーバーが止めるか、人に聞く
                "configs": [{"name": "web_search", "enabled": False}, {"name": "web_fetch", "enabled": False}],
            }],
        )
        state.update(agent_id=agent.id, agent_version=agent.version, model=model)
        save(state)
    print("エージェント", state["agent_id"], f"（版 {state['agent_version']}・{state['model']}）")
    print("\n登録できた。ここまで費用はかからない。次: python3 ma_trial.py run --budget 1.00")


# ---------------------------------------------------------------- 2. run（有料）
def sample_zip():
    """架空の「経費精算」の資料から、全体マニュアル（pptx 8ページ）と手順書（pdf 2ページ）だけを zip にする"""
    with tempfile.TemporaryDirectory() as tmp:
        made = subprocess.run([sys.executable, str(SKILL_ROOT / "evals" / "make_fixture.py"), tmp], capture_output=True, text=True)
        if made.returncode:
            sys.exit("架空の資料を作れない（pip install pymupdf python-pptx openpyxl pillow）\n" + made.stderr[-800:])
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for rel in ("00_全体/経費精算業務マニュアル.pptx", "01_手順書/支払処理手順.pdf"):
                z.write(pathlib.Path(tmp) / rel, unicodedata.normalize("NFC", rel))
        return buf.getvalue()


def limit(usd):
    """費用の上限。額は、セントの整数を文字で渡す（"100" が 1 ドル）"""
    n = round(float(usd) * 100)
    if n < 1:
        sys.exit("--budget は 0.01 以上")
    return {"type": "limit", "max_list_cost": {"amount": str(n), "currency": "USD"}}


def cmd_run(client, a):
    state = load()
    agent_id, env_id = need(state, "agent_id", "setup"), need(state, "environment_id", "setup")
    if "session_id" in state:
        sys.exit("前のセッションが残っている。続けるなら reply、やり直すなら cleanup --session-only のあとで run")
    if "file_id" not in state:
        state["file_id"] = client.beta.files.upload(file=("input.zip", sample_zip(), "application/zip")).id
        save(state)
    # (4) セッション: 1件の仕事。アプリでは「利用者が資料を1回アップロードする」ごとに1つ作る
    session = client.beta.sessions.create(
        agent={"type": "agent", "id": agent_id, "version": state["agent_version"]},
        environment_id=env_id,
        title="工程1〜3の試験（架空の経費精算）",
        resources=[{"type": "file", "file_id": state["file_id"], "mount_path": "/input.zip"}],   # /mnt/session/uploads/input.zip に読み取り専用で入る
        budget=limit(a.budget),                    # 上限は、作るときにだけ付けられる（あとから変えることはできる）
    )
    state["session_id"] = session.id
    save(state)
    print("セッション", session.id, f"（上限 ${float(a.budget):.2f}）")
    print(f"画面で見る: https://platform.claude.com/workspaces/default/agents/sessions/{session.id}")
    print("止めるとき: Ctrl+C\n")
    follow(client, session.id, lambda: say(client, session.id, KICKOFF))


def cmd_reply(client, a):
    sid = need(load(), "session_id", "run")
    follow(client, sid, lambda: say(client, sid, a.text))


def cmd_more(client, a):
    sid = need(load(), "session_id", "run")
    # 上限で止まったセッションは、依頼を送っても動かない。上限を上げると、止まった所から自動で続く
    follow(client, sid, lambda: client.beta.sessions.update(sid, budget=limit(a.budget)))


def say(client, sid, text):
    client.beta.sessions.events.send(sid, events=[{"type": "user.message", "content": [{"type": "text", "text": text}]}])


# ---------------------------------------------------------------- 出来事（イベント）を受け取る
def show_cost(client, sid, head=""):
    u = client.beta.sessions.retrieve(sid).usage
    print(head + (f"累計 ${int(u.list_cost.amount) / 100:.2f}" if u and u.list_cost else "累計は集計中"))


def confirm(client, sid, event):
    """auto の判断がつかない操作は、ここに回ってくる。アプリでは、承認のダイアログになる所"""
    print(f"\n❓ 承認が要る操作: {event.name} {json.dumps(event.input, ensure_ascii=False)[:600]}")
    ok = sys.stdin.isatty() and input("   許可する？ [y/N] ").strip().lower() == "y"
    client.beta.sessions.events.send(sid, events=[{"type": "user.tool_confirmation", "tool_use_id": event.id, "result": "allow" if ok else "deny"}])


def brief(event):
    i = event.input
    text = i.get("command") or i.get("file_path") or i.get("path") or i.get("pattern") or json.dumps(i, ensure_ascii=False)
    lines = str(text).strip().splitlines() or [""]
    return lines[0][:110] + (" …" if len(lines) > 1 or len(lines[0]) > 110 else "")


def handle(client, sid, e, calls):
    """1つの出来事を画面に出す。終わりを告げる出来事なら、その理由を返す"""
    if e.type == "agent.message":
        print("\n💬 " + "".join(b.text for b in e.content if b.type == "text") + "\n")
    elif e.type == "agent.tool_use":
        print(f"🔧 {e.name}: {brief(e)}")
        if e.evaluated_permission == "ask":
            confirm(client, sid, e)
    elif e.type == "agent.tool_result" and e.is_error:
        print("   ⚠ 道具がエラー:", "".join(b.text for b in e.content or [] if b.type == "text")[:300])
    elif e.type == "span.model_request_end":
        calls.append(e)
        u = e.model_usage
        new = u.input_tokens + u.cache_creation_input_tokens
        show_cost(client, sid, f"   [{len(calls)}回目の呼び出し] 新しく読んだ {new:,}・使い回し {u.cache_read_input_tokens:,}・書いた {u.output_tokens:,} トークン／")
    elif e.type == "session.error":
        print(f"   ⚠ {e.error.type}: {getattr(e.error, 'message', '')}")
    elif e.type == "session.status_idle" and e.stop_reason.type != "requires_action":
        return e.stop_reason.type
    elif e.type in ("session.status_terminated", "session.deleted"):
        return "terminated"
    return None


def follow(client, sid, start):
    """start（依頼を送る・上限を上げる）を行い、手番が終わるまで出来事を受け取る。線が切れたら、履歴を読み直して、抜けた分を拾ってから続ける"""
    events = client.beta.sessions.events
    seen = {e.id for e in events.list(sid)}     # 前の手番までの出来事（reply・more のとき）
    calls, started, stopping, failures = [], False, False, 0
    interrupted = False                         # 中断の知らせを受けたか（別の端末の stop で止めたときも分かる）
    why = None
    while why is None:
        try:
            with events.stream(sid) as stream:   # 先に線を開いてから送る（逆だと、始めの出来事を取りこぼす）
                if not started:
                    start()
                    started = True
                else:
                    for e in events.list(sid, order="asc"):
                        if why is None and e.processed_at and e.id not in seen:
                            seen.add(e.id)
                            interrupted |= e.type == "user.interrupt"
                            why = handle(client, sid, e, calls)
                while why is None:
                    e = next(stream, None)
                    if e is None:
                        time.sleep(1)            # 静かに閉じた。つなぎ直す
                        break
                    failures = 0
                    if getattr(e, "id", None) in seen or not getattr(e, "processed_at", None):
                        continue
                    seen.add(e.id)
                    interrupted |= e.type == "user.interrupt"
                    why = handle(client, sid, e, calls)
        except KeyboardInterrupt:
            if stopping or not started:
                print("\n手元だけを終える。セッションはまだ動いているかもしれない（status で確かめる。上限は効いている）")
                return
            stopping = True
            print("\n⏸ 中断を送った。区切りまで待つ（もう一度 Ctrl+C で、待たずに手元を終える）")
            events.send(sid, events=[{"type": "user.interrupt"}])
        except anthropic.APIStatusError as err:
            # 送った内容がおかしいなどの 4xx は、やり直しても同じ。混雑・一時的な失敗だけ、つなぎ直す
            if 400 <= err.status_code < 500 and err.status_code not in (408, 409, 429):
                raise
            failures = retry(failures, err)
        except (anthropic.APIConnectionError, anthropic.APIError, ConnectionError) as err:
            failures = retry(failures, err)
    reasons = {
        "end_turn": "中断で止まった" if stopping or interrupted else "手番が終わった（返事を待っている）",
        "budget_reached": "費用の上限に達して止まった",
        "retries_exhausted": "やり直しても失敗が続いて止まった",
        "refusal": "安全の仕組みが、応答を断った",
        "terminated": "セッションが終わった",
    }
    print(f"\n■ {reasons.get(why, why)}")
    show_cost(client, sid, "■ ")
    print("次: fetch（できたファイルを取る）／" + ("more --budget <新しい上限>（続ける）" if why == "budget_reached" else 'reply "…"（答えて続ける）') + "／cleanup（片付ける）")


def retry(failures, err):
    if failures >= 5:
        raise err
    print(f"   （線が切れた。つなぎ直す: {type(err).__name__}）")
    time.sleep(2 ** failures)
    return failures + 1


# ---------------------------------------------------------------- 止める・見る・受け取る・片付ける
def cmd_stop(client, a):
    client.beta.sessions.events.send(need(load(), "session_id", "run"), events=[{"type": "user.interrupt"}])
    print("中断を送った。status で idle になったことを確かめる")


def cmd_status(client, a):
    s = client.beta.sessions.retrieve(need(load(), "session_id", "run"))
    print("状態:", {"idle": "idle（止まっている。時間の費用もかからない）", "running": "running（動いている）"}.get(s.status, s.status))
    u = s.usage
    if u:
        if u.list_cost:
            cap = f"／上限 ${int(s.budget.max_list_cost.amount) / 100:.2f}" if s.budget else ""
            print(f"費用: ${int(u.list_cost.amount) / 100:.2f}{cap}（定価での計算。トークン代＋動いた時間）")
        print(f"動いた時間: {(u.active_seconds or 0) / 60:.1f} 分・書いた {u.output_tokens or 0:,} トークン・使い回して読んだ {u.cache_read_input_tokens or 0:,} トークン")


def cmd_fetch(client, a):
    sid = need(load(), "session_id", "run")
    # 入力のファイルも、セッションの側に（別の ID の）写しができて一覧に並ぶので、除く
    given = {r.file_id for r in client.beta.sessions.retrieve(sid).resources if r.type == "file"}
    got = []
    for wait in (0, 2, 4):                        # 止まってから一覧に出るまで、数秒かかることがある
        time.sleep(wait)
        got = [f for f in client.beta.files.list(scope_id=sid, betas=[BETA]) if f.downloadable and f.id not in given]
        if got:
            break
    if not got:
        sys.exit("受け取れるファイルが無い（/mnt/session/outputs/ に書く前に止まった）")
    OUT.mkdir(exist_ok=True)
    for f in got:
        dest = OUT / (pathlib.PurePosixPath(f.filename).name or f.id)    # 名前は相手が決めたものなので、フォルダの部分は捨てる
        client.beta.files.download(f.id).write_to_file(dest)
        print("受け取った:", dest)


def cmd_cleanup(client, a):
    state = load()
    sid = state.get("session_id")
    if sid:
        for _ in range(30):                        # 動いている間は消せない。中断して、止まるのを待つ
            if client.beta.sessions.retrieve(sid).status not in ("running", "rescheduling"):
                break
            client.beta.sessions.events.send(sid, events=[{"type": "user.interrupt"}])
            time.sleep(2)
    steps = [
        ("session_id", "セッション（履歴・コンテナ・できたファイル）を消した", client.beta.sessions.delete),
        ("file_id", "入力のファイルを消した", client.beta.files.delete),
    ]
    if not a.session_only:
        steps += [
            ("agent_id", "エージェントをしまった（archive。消す操作は無い）", client.beta.agents.archive),
            ("environment_id", "環境を消した", client.beta.environments.delete),
            ("skill_id", "スキルを消した（版も一緒に消える）", client.skills.delete),
        ]
    for key, label, act in steps:
        if key in state:
            try:
                act(state[key])
            except anthropic.NotFoundError:
                label += "（すでに無かった）"
            state.pop(key)
            save(state)
            print(label)
    if not a.session_only:
        STATE.unlink(missing_ok=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name, fn in (("check", cmd_check), ("setup", cmd_setup)):
        p = sub.add_parser(name)
        p.add_argument("--model", default="opus", help="opus（既定）・sonnet・haiku、またはモデルの ID")
        p.set_defaults(fn=fn)
    p = sub.add_parser("run")
    p.add_argument("--budget", default="1.00", help="費用の上限（米ドル。既定 1.00）")
    p.set_defaults(fn=cmd_run)
    p = sub.add_parser("more")
    p.add_argument("--budget", required=True, help="新しい上限（米ドル。これまでの分を含む合計）")
    p.set_defaults(fn=cmd_more)
    p = sub.add_parser("reply")
    p.add_argument("text")
    p.set_defaults(fn=cmd_reply)
    for name, fn in (("stop", cmd_stop), ("status", cmd_status), ("fetch", cmd_fetch)):
        sub.add_parser(name).set_defaults(fn=fn)
    p = sub.add_parser("cleanup")
    p.add_argument("--session-only", action="store_true", help="セッションと入力のファイルだけを消す（スキル・環境・エージェントは残す）")
    p.set_defaults(fn=cmd_cleanup)
    a = ap.parse_args()
    try:
        a.fn(anthropic.Anthropic(), a)
    except KeyboardInterrupt:
        sys.exit("\n手元を終えた。セッションが動いているかは status、止めるのは stop")
    except anthropic.AuthenticationError:
        sys.exit("認証が通らない。`ant auth login` をやり直すか、ANTHROPIC_API_KEY を確かめる")
    except anthropic.APIStatusError as err:
        hint = "\n（費用の上限で止まっているときは、reply でなく more --budget <新しい上限>）" if a.cmd == "reply" and err.status_code == 400 else ""
        sys.exit(f"API のエラー {err.status_code}: {err.message}{hint}")
    except anthropic.AnthropicError as err:
        sys.exit(f"エラー: {err}\n認証がまだなら: ant auth login（または環境変数 ANTHROPIC_API_KEY）")


if __name__ == "__main__":
    main()
