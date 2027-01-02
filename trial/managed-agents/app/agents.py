#!/usr/bin/env python3
"""agents.py — アプリで使うエージェントを、Anthropic に登録する（最初の1回と、直したときだけ。無料）。

  python3 agents.py            # 登録して、ID を .agents.json に控える（2回目からは、変えた所だけを新しい版にする）
  python3 agents.py --delete   # 片付ける（エージェントは消せないので、しまう）

登録するのは4つ。サーバー（server.py）が使うのは、進行役のエージェントと環境の ID だけ:
  スキル      業務の手順書（このリポジトリの SKILL.md・scripts・references・assets）
  環境        コンテナの型
  照合担当    作り方を知らずに、図と原典を突き合わせるエージェント
  進行役      利用者と話し、工程を進めるエージェント。確認点では、道具 ask_user で画面に問いを出す
"""
import argparse
import json
import pathlib
import sys

import anthropic

HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from ma_trial import pack_skill, pick_model  # noqa: E402

STATE = HERE / ".agents.json"

LEAD = """あなたは、業務マニュアルから as-is（現状）の業務フローを起こす進行役です。asis-flow-skill の手順と決まりに従います。利用者は、Web の画面であなたの仕事を見ています。

# 場所
- スキル（<SKILL>）: /workspace/skills/asis-flow-skill
- 作業フォルダ（<WORK>）: /workspace/asis-flow-work
- 利用者に渡すファイル: /mnt/session/outputs/ の直下（フォルダを作らない）
- この環境に draw.io デスクトップは無い。図の目視は、下見の画像（<WORK>/out/下見/）で行う。evals/ は入れていない。

# 利用者に確かめる
- 確認点①（階層）と確認点②（業務分類）は、必ず道具 ask_user で聞く。文章で問いを書いて手番を終えない。縦軸の案は rows に、問いは questions に入れる。
- questions は、答えで図が変わるものだけを 4 つまで。選べる答えを options に並べ、仮に置いた答えを default に書く。利用者は業務部門の人なので、資料は題名で呼び、内部の番号・ファイル名・スクリプトの名前は書かない。
- 確認点のほかでは聞かない。決まりと原典で決め、決まらないことは、確認事項として残す。

# 費用を抑える（1件ごとに費用の上限がある）
- SKILL.md の「始める前に全文」ではなく、その工程に来たときに、下の所だけを、行の範囲を指定して1回で読む。
  - 工程3: flow-rules.md の 0・2 章、structure-guide.md の考え方と工程3、schemas.md の「階層の判定」「確認事項の書き方」
  - 工程4: flow-rules.md の 1 章、extraction-guide.md の指示文、schemas.md の「番号の2種類」「ページカード」
  - 工程5: structure-guide.md の工程5、schemas.md の「用語の正本」「業務分類」
  - 工程6: flow-rules.md の 3・5 章、flow-edits-guide.md の指示文、schemas.md の「直しの一覧」
  - 工程8: source-review-prompt.md、schemas.md の「報告と採否表」のうち、採否表の項目
  - 入力にプログラムがあるときだけ: flow-rules.md の 6 章、code-guide.md
  - flow-rules.md の 7 章は読まない。点検の FAIL・WARN の文が、直し方を言う。
- 章の行番号は、はじめに `grep -n '^## '` で一度に調べる。
- 道具は、互いに待たないものを1回にまとめて並べて呼ぶ。コマンドは && でつなぐ。複数のカードは、1回の返事で並べて書く。読んだものを読み直さない。
- 途中の経過を文章で長く書かない。工程の変わり目に1文だけ。

# サブエージェント
- 読むページが 20 までなら、読取（工程4）とフロー化（工程6）は自分でやる。超えるときは、`pages.py batches` の束・業務分類ごとに、自分の写しに渡す。
- 原典照合（工程8）は、必ず source-reviewer に渡す。source-review-prompt.md の指示文の {…} を置き換えて、そのまま送る。スキルの名前・作り方・カードのことは伝えない。フローが 4 本までなら、1 体に全部をまとめて渡す。報告を待ってから採否を決める。

# 終わり方
- 工程9（報告書）と `check_flow.py --stage reports`・`--stage deliverables` が FAIL 0 になったら、`deliver.py -w <WORK> --check` を実行する。納品の門は、draw.io の PNG の所だけは、この環境では通らない。ほかに残りがあれば直す。
- 工程7が終わったときと、最後に、次を実行する（前のものは上書きする）:
  `cp <WORK>/out/業務フロー_as-is.xlsx <WORK>/out/業務フロー_as-is.drawio <WORK>/out/業務マトリクス一覧.xlsx <WORK>/out/下見/*.png /mnt/session/outputs/`
  最後は、これに加えて `<WORK>/out/確認事項一覧.xlsx <WORK>/out/出典対応表.csv <WORK>/out/階層と業務分類.md` も。
- 最後の返事は、フローの数・確認事項の数（重要度 高 は中身も）・照合の結果・できなかったことを、10 行までで。機械の点検が通ったことを、正しいことの証明として書かない。"""

REVIEWER = """あなたは、業務フロー図が原典のとおりかを確かめる担当です。図がどう作られたかは知りません。渡された指示文に従い、原典のページと図を1つずつ突き合わせます。
- 推測で支持しない。原典に書かれていないことは、書かれていないと報告する。
- 照合シートの PDF がそのまま読めなければ、`pdftoppm -r 90 -png` で画像にして見る。
- 報告は、指示された JSON のファイルに書く。返事は、書いた場所と、支持・一部支持・不支持の件数だけにする。"""

ASK_USER = {
    "type": "custom",
    "name": "ask_user",
    "description": "利用者の画面に確認の問いを出し、答えを待つ。確認点①（階層の解釈と縦軸の案）と確認点②（業務分類の確定）で、必ず使う。答えは JSON で返る。answers の answer が空なら、default のとおりでよいという意味。",
    "input_schema": {
        "type": "object",
        "properties": {
            "checkpoint": {"type": "string", "enum": ["1", "2"], "description": "確認点の番号"},
            "title": {"type": "string", "description": "見出し。20 字まで"},
            "summary": {"type": "string", "description": "何を、どう読んだか。利用者の言葉で 3 文まで"},
            "rows": {
                "type": "array",
                "description": "縦軸（業務の並び）の案。1 行＝業務フロー 1 枚",
                "items": {
                    "type": "object",
                    "properties": {
                        "group": {"type": "string", "description": "大分類"},
                        "name": {"type": "string", "description": "業務の名前（番号つき）"},
                        "source": {"type": "string", "description": "原典（資料の題名とページ）"},
                    },
                    "required": ["group", "name", "source"],
                },
            },
            "questions": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "id": {"type": "string"},
                        "question": {"type": "string"},
                        "options": {"type": "array", "items": {"type": "string"}, "description": "選べる答え。2〜4 つ"},
                        "default": {"type": "string", "description": "仮に置いた答え。options のどれか"},
                    },
                    "required": ["id", "question", "options", "default"],
                },
            },
        },
        "required": ["checkpoint", "title", "summary", "rows", "questions"],
    },
    "permission_policy": {"type": "always_allow"},   # 問いを出すだけで、何も変えない
}


def toolset():
    return {
        "type": "agent_toolset_20260401",
        "default_config": {"permission_policy": {"type": "auto"}},      # 危ない操作は、サーバーが止めるか、画面で人に聞く
        "configs": [{"name": "web_search", "enabled": False}, {"name": "web_fetch", "enabled": False}],
    }


def environment():
    return {
        "type": "cloud",
        "packages": {
            "type": "packages",
            "apt": ["fonts-noto-cjk"],
            "pip": ["pymupdf", "oletools", "pillow"],
            "npm": ["mxgraph@4.2.2"],                                    # 図の下見の画像を描く
        },
        "networking": {"type": "limited", "allow_package_managers": True},
    }


def put(client, state, key, **body):
    """エージェントを作る。もう在れば、新しい版にする（中身が同じなら、版は増えない）"""
    if key in state:
        now = client.beta.agents.retrieve(state[key])
        a = client.beta.agents.update(state[key], version=now.version, **body)
    else:
        a = client.beta.agents.create(**body)
    state[key] = a.id
    STATE.write_text(json.dumps(state, indent=1), encoding="utf-8")
    print(f"{key:<15}", a.id, f"（版 {a.version}）")
    return a


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--model", default="opus", help="opus（既定）・sonnet・haiku、またはモデルの ID")
    ap.add_argument("--delete", action="store_true")
    a = ap.parse_args()
    client = anthropic.Anthropic()
    state = json.loads(STATE.read_text(encoding="utf-8")) if STATE.exists() else {}
    if a.delete:
        for key, act in (("AGENT_ID", client.beta.agents.archive), ("REVIEWER_ID", client.beta.agents.archive),
                         ("ENVIRONMENT_ID", client.beta.environments.delete), ("SKILL_ID", client.skills.delete)):
            if key in state:
                act(state.pop(key))
                STATE.write_text(json.dumps(state, indent=1), encoding="utf-8")
                print("片付けた:", key)
        return

    bundle = ("asis-flow-skill.zip", pack_skill(templates=True), "application/zip")
    if "SKILL_ID" in state:
        client.skills.versions.create(state["SKILL_ID"], files=[bundle])
    else:
        state["SKILL_ID"] = client.skills.create(files=[bundle], display_name="asis-flow-app").id
        STATE.write_text(json.dumps(state, indent=1), encoding="utf-8")
    print(f"{'SKILL_ID':<15}", state["SKILL_ID"])
    if "ENVIRONMENT_ID" not in state:
        state["ENVIRONMENT_ID"] = client.beta.environments.create(name="asis-flow-app", config=environment()).id
        STATE.write_text(json.dumps(state, indent=1), encoding="utf-8")
    print(f"{'ENVIRONMENT_ID':<15}", state["ENVIRONMENT_ID"])

    model = {"id": pick_model(client, a.model), "effort": "medium"}
    reviewer = put(client, state, "REVIEWER_ID", name="source-reviewer", model=model, system=REVIEWER, tools=[toolset()],
                   description="業務フロー図を、原典のページと突き合わせて確かめる。照合の指示文（照合シート・ページ画像・フローの JSON・報告の置き場）を、そのまま渡す。")
    put(client, state, "AGENT_ID", name="asis-flow-lead", model=model, system=LEAD, tools=[toolset(), ASK_USER],
        description="業務マニュアルから as-is の業務フローを起こす進行役。写しには、読取の束か業務分類を1つずつ渡す。",
        skills=[{"type": "custom", "skill_id": state["SKILL_ID"], "version": "latest"}],
        multiagent={
            "type": "multiagent_20261001",
            "subagents": {"type": "enabled", "predefined_agents": [reviewer.id, {"type": "self"}], "inline_agents": {"type": "disabled"}},
            "workflows": {"type": "disabled"},                           # 大量の並列は使わない（費用を読めるようにする）
        })
    print("\nサーバーに渡すのは、AGENT_ID と ENVIRONMENT_ID（手元で動かすなら、.agents.json を自分で読む）")


if __name__ == "__main__":
    main()
