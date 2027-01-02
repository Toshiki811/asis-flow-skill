# ai-heatmap-skill（AI化ヒートマップ）

[asis-flow-skill](../README.md) が出した「業務マトリクス一覧.xlsx」から、現行業務のどこを AI化したらよいかを、高・中・低で色分けしたヒートマップにする Claude Code スキル。Excel と HTML で出す。[ai-business-analysis-heatmap](https://github.com/Toshiki811/ai-business-analysis-heatmap) のヒートマップ機能を切り出したもの。

```bash
pip3 install openpyxl
python3 scripts/build_heatmap.py <業務マトリクス一覧.xlsx か、asis-flow-skill の出力先> --to <出力先>
python3 scripts/build_heatmap.py <同じ> --to <出力先> --count 月      # 時間 × 件数で判定する版（件数が入っているとき）
python3 evals/selftest.py                # 自己点検
```

使い方・判定の決まりは [SKILL.md](SKILL.md)。

## もとのヒートマップとの違い

| | ai-business-analysis-heatmap | このスキル |
| --- | --- | --- |
| 入力 | マニュアルから LLM が作る分析 JSON | asis-flow-skill の業務マトリクス一覧（原典照合を通した作業と、処理時間） |
| 横軸 | LLM が抽象化した工程（2 段） | 動作の種類（asis-flow-skill の決まった語）と、そのまとまり（2 段） |
| 判定 | 5 つの軸の点数（時間 40%・頻度 20%・実装の容易さ 15%・品質 10%・AI 適合度 15%）。AI 適合度のほかの点数は LLM が付ける | 現行の処理時間だけ（1 件あたり。業務ごとの件数を掛けた版も作れる）。機械が集計する |
| 出力 | HTML | Excel と HTML（外のファイルを読まない 1 ファイル） |
| 入れていないもの | — | TOP3 の To-Be フロー・自動化手段の判定・As-Is のフロー図・ヒアリングの回答の書き出し |

asis-flow-skill の部品は使わない（読むのはブックだけ）ので、このフォルダだけを別の場所に写しても動く。

**まだ確かめられていないこと**: Microsoft Excel の実物での表示（LibreOffice で、式の計算と見た目を確かめた）。
