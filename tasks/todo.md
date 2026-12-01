# Pass1 P2: ISO 8601週形式duration対応

## 調査結果

- Pass1 report/evidenceのP2を現行`41dde94a3c3dbfc227052683a5d65affd6e40eb5`で照合した。`coerce_patch_scalar("P1W", "duration")`は`ValueError`、`TypeAdapter(timedelta)`は7日を返し、ADR-0017もduration hintの入力契約をISO 8601 durationとしているため、所見は有効。
- Pydantic adapterは月・年・週との複合形式もtimedeltaへ変換する。adapterへ渡す前の字句制限を維持し、週形式だけをISO週表記の形で追加する。

## 実施計画

1. `types.py`のISO duration gateへ週形式`PnW`を追加し、既存の固定長日・時分秒形式と週形式を排他的にする。adapter自体の追加受理（`PnM`/`PnY`、複合週形式など）は許可しない。
2. 回帰テストで両PatchOpモデルの`value_type`/`expected_type`が`P1W`を7日へ変換すること、週形式のvalueとconditional expectedが実動作すること、`auto`文字列維持、既存duration JSON Undo、負数/端数および不許可形式を確認する。
3. focused tests、repo-required unit suite、Ruff、strict mypy、diff checkを実施し、commit hooksを通してローカルcommitする。Excel COM/render実機とremote CIの未検証状態を既存reportに区別して追記する。

## 実施結果

- 週形式`PnW`のみをISO duration gateへ追加。負数`-P1W`と小数`P1.5W`は既存のtimedelta契約どおり変換し、`PnM`/`PnY`、週複合表記、自由形式文字列は拒否する。
- 回帰で両PatchOpモデルの`value_type`と`expected_type`、`set_value`の書込み、`set_value_if`/`set_formula_if`比較、`auto`のISO文字列維持、既存日・時分秒とJSON Undoを確認した。
- focused datetime suite: 60 passed。repo unit suite: 1198 passed, 1 skipped, 12 deselected, coverage 85.01%。Ruff、strict mypy、`pre-commit run -a`、`git diff --check`成功。
- Excel COM/render実機とremote CIは未検証。報告とcommit hashは`tasks/pr-138-date-cell-patching-report.md`およびPass1 review reportへ追記する。
