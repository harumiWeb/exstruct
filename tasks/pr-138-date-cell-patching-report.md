# PR #138 日付セル patch / Undo follow-up 報告

## 基準と履歴

- 作業branch: `harumiWeb/pr-138-date-cell-patching`
- branch base: `origin/main` = `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`
- 元PR head: `714d774a40b27301fe4af73b29246da6fdeba860`（baseは`92bc12044984ee10ef4752460a6a3df8fa832b37`）
- 元PRの単一commitは最新mainへcherry-pickし、作者・メッセージを保ったcommit `4ff2357`として履歴に残した。
- follow-up実装commit: `a0c3a209af1d978b042d5c5c935acbc185d01021`（`fix: preserve typed date and duration patch values`）
- mainに同等実装がないことを確認した。作業開始時のworkspaceはcleanで、変更はこの専用branchに限定した。

## 実装内容

- `PatchScalar`を使い、patch snapshot/valueが`datetime`、`date`、`time`、`timedelta`を扱えるようにした。
- `value_type=auto|date|duration`を`set_value`と`set_value_if`で受け付け、ISO 8601 durationのJSON往復からtimedelta Undoを復元する。`auto`は従来どおりISO風文字列を変換しない。
- `expected_type=auto|date|duration`を`set_value_if`と`set_formula_if`で受け付け、日付・日時・時刻・期間の条件比較を実装した。date-only期待値はExcel由来の深夜datetimeとも一致する。
- 未対応opに非default hintを指定した場合の拒否を両PatchOp modelで揃え、mini schema、CLI/MCP schema discovery、公開docsとinternal specsを同期した。
- ADR基準上、この公開契約の追加には記録が必要なため、ADR-0016を`proposed`で作成しREADME/index/decision-mapを同期した。`set_range_values`の型付きJSON matrixは対象外。
- 回帰テストでsnapshot、Python scalar書込み、date/time/durationのJSON Undo、number format保持、conditionalの一致/不一致/null、dry-run、unsupported hints、model/schema両方を確認した。

## 検証結果

- `uv run pytest tests/edit/test_datetime_cells.py -q`: 40 passed。
- `uv run pytest tests/edit tests/cli/test_edit_cli.py tests/mcp -q`: 459 passed。
- `uv run pytest -m "not com and not render" --maxfail=1 --disable-warnings -q --cov=exstruct --cov-report=xml --cov-fail-under=80`: 1178 passed、1 skipped、12 deselected、coverage 84.90%。
- Ruff全体と`mypy src/exstruct --strict`が成功。pre-commitのformat適用後にも対象edit/CLI/MCPテスト148件、ruff、strict mypyを再実行して成功し、その後のcommit hooksも成功した。
- `mkdocs build`は成功した。既存navが参照する未生成の`docs/generated/models.md`についてwarningが出るため、`mkdocs build --strict`はそのwarningで失敗する。生成物は今回の変更に含めていない。
- `git diff --check`は成功した。index.yaml、README、decision-map間のADR-0016 metadata整合も確認した。

## ADR確認

- `adr-suggester`基準: `required`。公開API/CLI/MCPのpatch契約と複数層の整合方針に関わるため。
- ADR lint: 必須section/status、spec/src/tests evidence、trade-off、supersede欄を確認し、未解決findingなし。
- ADR design review: `ready`。既存ADR-0006/0007と矛盾せず、API/CLI/MCP docsと実装・テストが決定を支える。未解決のhuman-owned判断なし。
- ADR reconciliation: ADR、editing specs、実装、回帰testsの間にpolicy driftなし。
- Indexer確認: `editing`, `api`, `cli`, `mcp`, `compatibility`各domainのADR-0016記載とsource metadataが一致。

## 残件とPRとの関係

- Excel COMとrender-marked実環境テストは実施していない。unit suiteではその種の12件を除外した。
- PR #138のremote checksは調査時点で11 passed / 0 failedだったが、これは旧headの結果であり今回のローカル変更のCI結果ではない。
- 元PRの実装・テスト・commit来歴を最新main上のbranchに保持した。第三者forkへのpush、GitHubコメント/review、PR close/merge、version/tag/release操作はしていない。
