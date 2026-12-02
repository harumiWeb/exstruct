# PR #138 日付セル patch / Undo follow-up 報告

## 基準と履歴

- 作業branch: `harumiWeb/pr-138-date-cell-patching`
- branch base: `origin/main` = `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`
- 元PR head: `714d774a40b27301fe4af73b29246da6fdeba860`（baseは`92bc12044984ee10ef4752460a6a3df8fa832b37`）
- 元PRの単一commitは最新mainへcherry-pickし、作者・メッセージを保ったcommit `4ff2357`として履歴に残した。
- follow-up実装commit: `a0c3a209af1d978b042d5c5c935acbc185d01021`（`fix: preserve typed date and duration patch values`）
- mainに同等実装がないことを確認した。作業開始時のworkspaceはcleanで、変更はこの専用branchに限定した。

## ADR番号衝突の解消

- 並行するmacOS側commit `e98e9fea9937e63dc20d76cfff08582f50952770`を読み、その差分が`dev-docs/adr/ADR-0016-macos-libreoffice-script-provider.md`を追加し、同commitの`index.yaml`にも`ADR-0016`として登録していることを確認した。
- このbranchの日付セルADRは別ファイル名ながら同じ`ADR-0016`番号を使っていたため、同時採用時にADR IDとindex keyが衝突する。
- 全リポジトリで`ADR-0017`および対応filenameが未使用であることを調べ、日付セル側だけを`ADR-0017-typed-date-and-duration-patch-values.md`へ改番した。macOS側branch・commitと過去の既存ADR本文は変更していない。
- README/index/decision-map、計画メモ、報告、ADR filename/title/pathを同期し、日付セル側の古い`ADR-0016`参照が残っていないことを検索で確認した。
- 改番後のレビュー対象commitは`0917c90eebe4470cb9ba3f4c8a347df43a9ef05e`、baseは`8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`。
- base以降のレビュー対象履歴: `4ff2357c1a04662d016b22b9727fbc904e321f1b`（元PR commitをcherry-pick）、`a0c3a209af1d978b042d5c5c935acbc185d01021`（実装）、`14837a16f9b6a3128562597da913d4ce6186da07`（作業報告）、`0917c90eebe4470cb9ba3f4c8a347df43a9ef05e`（ADR番号衝突解消）。
- 確認: macOS側差分がADR-0016を使うこと、ADR-0017が改番前に未使用だったこと、改番後のREADME/index/decision-mapとファイル参照、`git diff --check`、`mkdocs build`、index consistency check。commit hooks成功。docsだけの変更のためunit suiteは再実行していない。
- 続くこの報告更新commitは文書のみで、上記`0917c90...`がコードおよびADR番号調整のレビュー対象commitである。最終branch tipはworker completion recordにも記録する。

## 実装内容

- `PatchScalar`を使い、patch snapshot/valueが`datetime`、`date`、`time`、`timedelta`を扱えるようにした。
- `value_type=auto|date|duration`を`set_value`と`set_value_if`で受け付け、ISO 8601 durationのJSON往復からtimedelta Undoを復元する。`auto`は従来どおりISO風文字列を変換しない。
- `expected_type=auto|date|duration`を`set_value_if`と`set_formula_if`で受け付け、日付・日時・時刻・期間の条件比較を実装した。date-only期待値はExcel由来の深夜datetimeとも一致する。
- 未対応opに非default hintを指定した場合の拒否を両PatchOp modelで揃え、mini schema、CLI/MCP schema discovery、公開docsとinternal specsを同期した。
- ADR基準上、この公開契約の追加には記録が必要なため、ADR-0017を`proposed`で作成しREADME/index/decision-mapを同期した。`set_range_values`の型付きJSON matrixは対象外。
- 回帰テストでsnapshot、Python scalar書込み、date/time/durationのJSON Undo、number format保持、conditionalの一致/不一致/null、dry-run、unsupported hints、model/schema両方を確認した。

## 検証結果

- `uv run pytest tests/edit/test_datetime_cells.py -q`: 40 passed。
- `uv run pytest tests/edit tests/cli/test_edit_cli.py tests/mcp -q`: 459 passed。
- `uv run pytest -m "not com and not render" --maxfail=1 --disable-warnings -q --cov=exstruct --cov-report=xml --cov-fail-under=80`: 1178 passed、1 skipped、12 deselected、coverage 84.90%。
- Ruff全体と`mypy src/exstruct --strict`が成功。pre-commitのformat適用後にも対象edit/CLI/MCPテスト148件、ruff、strict mypyを再実行して成功し、その後のcommit hooksも成功した。
- `mkdocs build`は成功した。既存navが参照する未生成の`docs/generated/models.md`についてwarningが出るため、`mkdocs build --strict`はそのwarningで失敗する。生成物は今回の変更に含めていない。
- `git diff --check`は成功した。index.yaml、README、decision-map間のADR-0017 metadata整合も確認した。

## ADR確認

- `adr-suggester`基準: `required`。公開API/CLI/MCPのpatch契約と複数層の整合方針に関わるため。
- ADR lint: 必須section/status、spec/src/tests evidence、trade-off、supersede欄を確認し、未解決findingなし。
- ADR design review: `ready`。既存ADR-0006/0007と矛盾せず、API/CLI/MCP docsと実装・テストが決定を支える。未解決のhuman-owned判断なし。
- ADR reconciliation: ADR、editing specs、実装、回帰testsの間にpolicy driftなし。
- Indexer確認: `editing`, `api`, `cli`, `mcp`, `compatibility`各domainのADR-0017記載とsource metadataが一致。

## 残件とPRとの関係

- Excel COMとrender-marked実環境テストは実施していない。unit suiteではその種の12件を除外した。
- PR #138のremote checksは調査時点で11 passed / 0 failedだったが、これは旧headの結果であり今回のローカル変更のCI結果ではない。
- 元PRの実装・テスト・commit来歴を最新main上のbranchに保持した。第三者forkへのpush、GitHubコメント/review、PR close/merge、version/tag/release操作はしていない。

## Pass1 P2 follow-up: ISO 8601週形式duration

- 独立review Pass1所見を有効と判定した。frozen `41dde94a3c3dbfc227052683a5d65affd6e40eb5`で`coerce_patch_scalar("P1W", "duration")`が`ValueError`となり、`TypeAdapter(timedelta)`は7日を返すことを再現した。ADR-0017のISO 8601 duration契約に対する欠落だった。
- `_ISO_DURATION_PATTERN`に週単独形式`PnW`を追加し、既存の日・時分秒形式と排他的にした。Pydantic adapterが解釈できる月・年、週との複合表記、自由形式は正規表現gateで拒否する。既存の負数/小数固定長期間の扱いと`auto`文字列保持は維持した。
- 回帰を追加し、両PatchOpモデルの`value_type`/`expected_type`で7日へ変換する経路、`set_value`書込み、`set_value_if`/`set_formula_if`条件一致、format保持、禁止形式を確認した。既存の日・時分秒duration JSON Undoも同suiteで再検証した。
- 実装・テスト・計画のcommit: `8204159dd7e1819845bd681404e297efc75baf85`（`fix: accept ISO week durations in patch hints`）。branch baseは`8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`。baseからの履歴は元PR由来`4ff2357c1a04662d016b22b9727fbc904e321f1b`、実装`a0c3a209af1d978b042d5c5c935acbc185d01021`、報告`14837a16f9b6a3128562597da913d4ce6186da07`、ADR衝突調整`0917c90eebe4470cb9ba3f4c8a347df43a9ef05e`、履歴記録`41dde94a3c3dbfc227052683a5d65affd6e40eb5`、今回修正`8204159dd7e1819845bd681404e297efc75baf85`。
- 検証: `uv run pytest tests/edit/test_datetime_cells.py -q` — 60 passed; `uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80` — 1198 passed, 1 skipped, 12 deselected, 85.01% coverage; `uv run ruff check .`, `uv run mypy src/exstruct --strict`, `uv run pre-commit run -a`, `git diff --check` — all passed. Commit hooks also passed.
- Excel COM/render実機は実行せず、unit suiteでも該当12件を除外した。今回headのremote CIは未確認。docsは変更しておらず、MkDocsを再実行していない。従前の記録どおり`mkdocs build --strict`には未生成`docs/generated/models.md`の既存warningがある。
- Pass1所見のDisposition: **P2妥当、修正済み**。Pass2はcoordinatorがこの修正範囲に限定して実施する。
