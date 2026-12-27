# Pass1 P2: ISO 8601週形式duration対応

## PR #169 release review and publication follow-up

1. Verify both CodeRabbit findings against the current release branch: identify
   the research citation in README Research Use, and retain benchmark output when
   source-tree imports succeed without installed distribution metadata.
2. Apply only these confirmed corrections; exercise benchmark version reporting
   with metadata present and absent, then run repository hooks and docs build.
3. Investigate the failed Windows LibreOffice smoke job and rerun only when the
   failure is established as environmental; require final-head checks to pass.
4. Recheck Dependabot #183 / GHSA-rr9w-vmjp-9cg9 and its patched-version status
   before tagging or publication; document the remaining optional Pillow
   advisory in the release notes. Rebuild and inspect 0.10.0 artifacts from the
   merged commit, then create the matching tag, GitHub Release and PyPI upload
   using the environment token.
   Verify remote tag SHA, published artifacts and installation before completion.

## PR #168 typed extraction review and merge follow-up

1. Validate the seven inline review threads, three architecture observations,
   Codacy annotation and failed CI against head `5e57ce0` and the approved typed
   contract; implement only confirmed defects.
2. Remove the historical commit dependency from the archive-isolation unit test;
   enforce benchmark source stability before publication and forward explicitly
   selected baseline refs for representative workloads.
3. Keep metadata-only rows sorted before hyperlink binary searches, include
   requested number formats for error cells, and replace optimizable internal
   assertions with explicit invariant guards.
4. Preserve numeric/alpha cells, links and metadata together through area export
   filtering/normalization. Apply MCP column filters to metadata and retain
   metadata-backed cell presence in A1 reads without inventing formula text.
5. Align OOXML-only uncached-formula guarantees in both READMEs and canonical
   specifications, and record reproducible source/formatting provenance. Existing
   older MCP servers cannot be retroactively made to honor new options; document
   that version boundary without changing current defaults or negotiation APIs.
6. Run regressions, full non-COM coverage and repository hooks, push the fixes,
   validate/read back the PR body, then wait for final-head CI/review results.
   Resolve only corrected threads and merge without bypassing failed checks.

Codacy's configured API returned HTTP 401. GitHub check `160656984320` supplies
the actionable assertion annotation, so no token values or analyzer thresholds
are changed. Durable verification and limitations belong in
`dev-docs/testing/typed-cell-values.md` and the typed extraction specification.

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

## PR #163 CodeRabbit Pass 1 follow-up

### 検証結果と修正方針

- PR #163のHEAD `bcc81e5a79075409015d7e7756687ba0ddc5ca0d`、base `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`、本文、14 checks、5件すべての未解決threadを再取得した。branchはoriginと一致しclean、baseとの間に未push変更はない。
- 5件とも現行ソースと契約に照らして有効。ISO durationの実装は固定長day/timeまたはstandalone week形式に制限される。openpyxlは既存date formatをtimedelta代入後も保持し、現行inverseはnumber formatを持たず、COM経路はtyped expectedとPython `time`/`timedelta`をExcel serialへ橋渡ししていない。
- 対応範囲はADR/API/CLI/MCPのduration subset明記、typed temporal値と既存書式のfamily切替え、JSON inverseで元number formatを復元するための`set_value`/`set_formula`限定メタデータ、COM explicit temporal compare/writeのExcel serial処理とする。`auto`条件比較、非temporal scalarの既存COM経路、typed matrix semanticsは変えない。

### 実施計画

1. 両PatchOpモデルとmini schemaで`number_format`を`set_value`/`set_formula`に限定して受け付け、openpyxlのinverse JSONに元の書式（`General`を含む）を含めてreplay時に復元する。
2. calendar/clock/elapsed-durationのformat familyを判定し、typed temporal valueが既存familyと異なる場合だけ安定した標準書式へ切り替える。同familyのcustom formatは維持し、明示的なinverse書式指定を優先する。
3. COMではtyped `time`/`timedelta`をExcel day serialで書き込み、elapsed-duration conditional compareは`Range.Value2`とduration serialで比較する。date/time条件は明示型のときのみ互換familyを確認して比較し、`auto`経路を変えない。`set_value_if`/`set_formula_if`双方の回帰を加える。
4. openpyxl save/reopen、inverse JSON replay、format transitions/custom preservation、モデル/schema validation、COM helper/mock、および専用Excel instanceを使うfocused COM regressionを追加する。現端末のExcel実機可否は隔離起動で再確認し、未起動なら実機未検証と明記する。
5. ADR/spec/API/CLI/MCPの契約記述を同期し、focused datetime+COM tests、required non-COM/non-render full suite、Ruff、strict mypy、pre-commit、diff checkを実行する。PR bodyをvalidator経由で更新しGitHub read-back、thread dispositionsを記録して通常pushし、remote CIは取得時点のstatusとして報告する。

### 制約

- 固定長timedeltaとExcel serial/number formatの意味に限定し、month/year/mixed-week duration、typed range matrix、無関係なschema再設計へ広げない。
- 実装/検証結果は既存Pass1 review reportと分離した新規follow-up reportへ記録する。PR merge、PR #138 close、tag/releaseはこのfollow-upでは行わない。

### 実施結果

- 5件すべてを有効と判定して修正した。duration subsetをADR/API/CLI/MCP・Pydantic/mini schemaへ同期し、typed temporal writesのformat family切替え、元の`number_format`を含むinverse JSON、両PatchOpモデルの許容範囲、COM time/duration serial書込みとexplicit expected比較を追加した。
- `uv run pytest tests/edit/test_datetime_cells.py tests/mcp/test_patch_runner.py -q`: 163 passed。固定長負数/小数、custom same-family format、General numericとformulaのUndo、value/formula双方のCOM duration condition、`auto`維持を含む。
- `uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80`: 1229 passed, 1 skipped, 16 deselected, coverage 85.19%。
- `uv run ruff check .`、`uv run mypy src/exstruct --strict`、`uv run task precommit-run`、`git -c core.whitespace=cr-at-eol diff --check`成功。初回pre-commitが2ファイルをformatした後、再実行で全hook成功。
- `uv run mkdocs build`は成功し、既存の未生成`docs/generated/models.md` nav warningあり。`mkdocs build --strict`は同じ既存warningだけで失敗。Material for MkDocsのupstream 2.0 warningも出たが、docs生成は成功。
- COM integration commandは4 passedで、専用の一時WorkbookをCOM backend経由で保存・再openして値と書式を確認した。一方、実行中にWindows RPC fatal-exception診断`0x800706be`/`0x800706ba`が出たため、実機結果はこの制限付きで記録し、終了後にExcel processが残っていないことを確認した。renderは未実行。
- 修正所見、最終commit/PR head、push後に読み取るremote checks、thread返信/resolve結果は新規follow-up reportへ記録する。Pass1 reportは変更しない。

## PR #163 CodeRabbit追加3件の検証・修正計画（fix attempt 2）

### 再確認と再現

- 独立Pass3 reportで0202646のcorrection範囲にconfirmed findingsがなく、focused 163 tests pass、remote checks 14件passと確認された後の新規3 threadsに限定する。開始時のbranchは`fix/date-cell-patching-followup`、PR headは`0202646da21495d997d2dfd69fa64cfda83c0a47`、baseは`8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`。
- openpyxl 3.1.5で`is_datetime("mmm")`と`is_datetime("hh:mm")`がともに`time`になり、実Workbookの保存再openで両方datetimeになることを再現する。月表示と分表示の文脈を分ける。
- COM比較helperでcalendar serialを持つdatetimeの時刻部だけがtime期待と一致し、日付違いを誤ってmatchすることを再現する。1900/1904 epochのtime-only serialとopenpyxl側の比較規則を照合する。
- COMセルがformulaを保持する場合、`_xlwings_cell_value`が式文字列を返す一方、durationだけ`Value2`計算結果を参照して一致扱いになる不整合を再現する。条件比較の正本は式文字列を保持する現在のPatchValue/openpyxl契約とし、計算結果を使って式を黙って置換する規則は追加しない。

### 妥当な指摘への最小修正

1. Excel month tokenをcontextで分類し、`mmm`等のmonth-only calendar書式をcalendar family、`hh:mm`/`mm:ss`をclock familyとして扱う。日付custom formatの維持と時刻値への互換format切替えを保存再open回帰で検証する。
2. COMのdatetime対time比較は、Excelのworkbook epochに依存せず、raw day serialがtime-only範囲であることと時刻部分一致を確認する。calendar serialのdate componentを無視しない。両conditional op、1900/1904 epoch、match/nonmatchをopenpyxl/COM相当経路で検証する。
3. duration期待も他のtyped temporal期待と同様にPatchValue種別を保って比較し、formula cellは計算結果でmatchさせない。date/time/duration期待と両conditional opのformula保持、match/nonmatchおよびauto/formula文字列互換を検証する。

### 検証・完了条件

- focused workbook save/reopen、openpyxlとCOM conditional tests、non-COM/non-render repository suite、Ruff、strict mypy、pre-commit hooksを実施する。COMは専用一時Workbookに限定し、RPC診断等の実機制約は成功数から分離して記録する。
- 同じPR branchへ通常pushし、PR本文はUTF-8 body file、validator、`--body-file`、GitHub decoded read-backで更新する。3 threadsに根拠付き返信し、有効な修正を確認したthreadのみresolveする。
- 最終head/base、差分、検証、remote checks、thread dispositionを既存Pass3/Pass1 reportを改変せず新規follow-up reportへ記録する。merge/close/tag/releaseは行わない。

### 着手時の観測

- 最新PR #163はOPEN/MERGEABLE、開始HEADとorigin branchは`0202646da21495d997d2dfd69fa64cfda83c0a47`で一致。baseは`8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`、main fetch後も同じ。開始時remote checksは14件すべてsuccess。
- 現lockのopenpyxl 3.1.5で`is_datetime("mmm") == "time"`、`is_datetime("hh:mm") == "time"`。別セルにserial 45659と各formatを設定しWorkbookを保存・再openすると、両方datetime(2025-01-02 00:00:00)へ復元。現classifierも両方clock family。
- current COM comparatorのfake reproductionで、45659.12783564815/`hh:mm:ss`の日付付きdatetimeが同じ時刻のtime期待へ誤match。formula `=7`を保持するcellも、current `PatchValue`が式文字列`=7`であるのにdurationのValue2 serial 7だけで誤match。
- 以上3件を再現できたためすべて有効と判定した。修正ではExcelのday serialをepoch中立に時間のみ判定へ使い、formula cellではtyped期待を式結果へ結び付けない。

### 実装・検証結果

- month-only形式は`STRIP_RE`後にExcel format tokenの文脈を見て、分/秒/時刻tokenがない`m`群をcalendarとして分類する。`mmm`はdate custom formatとして保持し、`hh:mm`/`mm:ss`はclock familyのまま。
- COM time比較は型付き`.value`が`float`、`datetime`、`time`のどれで返る場合もExcel `Value2`/`raw_value` serialが`[0,1)`であることをまず確認し、時刻をmicrosecond精度で比較する。これでExcel epochに依存せずtime-onlyだけ一致し、同じ時刻部分でも日付serialを含む値は不一致。
- xlwingsが式文字列をformula PatchValueとして認識したら、auto時は従来の式文字列比較を維持し、explicit date/time/duration期待は式結果serialへフォールバックせず不一致にする。openpyxlとCOMで両conditional opを保存再openし式保持を確認。
- `rtk uv run pytest tests/edit/test_datetime_cells.py -q`: 116 passed。month/minute family、`mmm`のtyped date保持とtyped time切替、1900/1904 epoch、date component一致/不一致、formula保持とauto formula text比較を含む。
- `rtk uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80`: 1255 passed, 1 skipped, 34 deselected, 85.16% coverage; 4 pre-existing DrawingML warnings。
- `rtk uv run pytest tests/com/test_datetime_patch.py -m com -q --tb=short`: 22 passed in 59.51s。専用Workbookのsave/reopen確認で1900/1904 epoch、month format date condition、日付違いのtime条件、typed formula結果とauto式文字列を検証。各COM runでRPC fatal diagnostic `0x800706be` 22件と`0x800706ba` 22件が出たが、最終逐次runは全件passし、Excel processは残らなかった。全COM/精度/epochの網羅を示すものではない。
- `rtk uv run ruff check .`、`rtk uv run mypy src/exstruct --strict`（90 files）、`rtk uv run task precommit-run`成功。pre-commit初回はruff-formatが1 fileを整形したため再実行し、最終runですべてpass。
- local fix attempt 2の最終commit/head、PR body validator/read-back、3 thread reply/resolve、push後remote checksはこの後確定し、新規Pass3 follow-up reportに記録する。

## PR #163 CodeRabbit fractional-time Value2 follow-up（fix attempt 3）

### 検証計画

- 最新PR #163のHEAD `18636cd163e1ca2cfc45e562676449a0cf207930`、base `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`、全check、全review threadを再取得し、対象 `discussion_r4768998671` のコード位置と現状を照合する。
- `uv.lock`のxlwings/pywin32版とMicrosoft Range.Value2、xlwings/pywin32の一次資料を確認する。fake COM rangeでValue datetimeがミリ秒丸めされ、Value2だけが`03:04:05.123456`のserialを保持する状態を作り、現在の比較が本来の期待を落とし近接値を誤matchするか再現する。可能なら専用Excel instance/workbookを作り保存再open前後のValue/Value2を計測し、既存Excelへ触れず診断を記録する。

### 実施計画

1. まず両conditional op共通のCOM time比較で、既存familyと`[0,1)` serial guardの後に、expected/Value2をExcelの15有効桁numeric表現へ正規化して厳密比較する。許容誤差は足さず、datetime/time `.value` のlossy比較とtimedeltaによる別丸め比較を通さない。
2. fractional microsecondの正確なserialが一致するpositiveと、Valueが丸めた近接時刻へ一致してもValue2が別serialならnegativeとなる回帰を`set_value_if`/`set_formula_if`双方に追加する。式保持、calendar serial拒否、auto比較および既存date/duration/epoch回帰も維持する。
3. focused tests、可能なCOM隔離実測、repo-required non-COM/non-render suite、Ruff、strict mypy、pre-commit、diff checkを実行し、COM RPC診断と未検証範囲を成功結果から分ける。
4. 同一branchで通常commit/pushし、既存PR本文をUTF-8 bodyfile + validator + decoded read-backで更新する。対象threadへ再現と根拠・commit・検証を返信し修正確認後resolve、remote checks/thread状態を新規実装reportへ記録する。
5. push後、全checks successかつ未解決threadゼロを確認できた場合に限り、承認済みの範囲でmatch-head mergeしmain取り込みを検証した後に元PR #138をcredit/後継URL付きでcloseする。pending/failedがあればmerge/closeせず観測状態を報告する。

### 調査・実装結果

- 開始時PR #163はOPEN/MERGEABLE、head/origin branch `18636cd163e1ca2cfc45e562676449a0cf207930`、base `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`、remote checks 14/14成功。対象thread `discussion_r4768998671` は未解決、対象時刻比較の分岐がdatetime/time `.value` をValue2 guard後に優先していた。
- `uv.lock`はxlwings 0.37.4 / pywin32 312。MicrosoftのRange.Value2説明はDate/Currency variantを使わずDouble値を扱う。Excelの数値精度は15桁、pywin32 b312のCOM helper sourceもVARIANT/SYSTEMTIME変換時にsubsecond解像度を失うと明記する。参照: [Microsoft Range.Value2](https://learn.microsoft.com/en-us/office/vba/api/excel.range.value2), [Microsoft Excel precision](https://support.microsoft.com/en-us/excel/change-formula-recalculation-iteration-or-precision-in-excel), [pywin32 b312 build.py](https://github.com/mhammond/pywin32/blob/b312/com/win32com/client/build.py), [xlwings 0.37.4 converters](https://docs.xlwings.org/en/0.37.4/converters.html)。
- fake COM rangeでValue datetimeを`.123000`、Value2を`.123456`とし旧実装を試すと両conditionalで正確な期待がskip、ミリ秒丸め近傍期待が誤apply（4ケース失敗）。隔離Excel instanceではtime-formatセルの`.value`/`api.Value`/`Value2`がいずれもfloatで、保存再open後もfractionを保持した。一方、datetimeを直接COMへ書くprobeはCOM変換によりsubsecondが落ち、現コードがserial floatでwriteする設計の必要性を確認した。したがって指摘のlosy datetime分岐はコード上妥当だが、現端末のtime-only Excel読み出しではdatetime型自体は観測されなかった。
- 読み出したValue2と期待serialをそれぞれ15有効桁へ正規化後、floatの完全一致で比較する。これはExcelの公開15桁数値精度へ揃えるもので、許容誤差/epsilonを導入せず、time familyと`[0,1)` serial guardを維持する。`auto`、formula、calendar date、duration、date1904、format処理の分岐は変更しない。
- unit regressionsは両conditionalで正確な`03:04:05.123456`一致、隣接`03:04:05.123455`と`03:04:05.123000`不一致を確認する。COM regressionも両conditionalで3値のmatch/nonmatchを実Excel処理し、出力再open後のValue2と書式を隔離Excel instanceで確認する。
- `rtk uv run pytest tests/edit/test_datetime_cells.py tests/mcp/test_patch_runner.py -q`: 195 passed。旧実装に対する新fake regressionは4 failedとして不具合を再現した。
- `rtk uv run pytest tests/com/test_datetime_patch.py -m com -q --tb=short`: 24 passed / 64.03s。1900/1904、date/time/duration、formula/auto、fractional-time casesを含む。実行中に`0x800706be` Windows RPC fatal diagnosticが繰返し出たため、COM通過結果とRPC診断は分けて記録する。
- `rtk uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80`: 1261 passed, 1 skipped, 36 deselected, coverage 85.19%; 4 DrawingML warnings。
- `rtk uv run ruff check .`、`rtk uv run mypy src/exstruct --strict`（90 source files）、`rtk uv run task precommit-run`、`rtk git -c core.whitespace=cr-at-eol diff --check`成功。Ruffの既存removed-rule noticesあり。docs/renderは変更対象外で、この作業では再実行していない。

---

## macOS Script Provider workstream retained from the task branch

## Plan

1. Confirm PR #139's corrected proposal, owner-approved architecture, clean checkout, current `origin/main`, existing LibreOffice session/bridge contracts, extraction fallback specification, and CI/runtime coverage.
2. Add an independent Darwin strategy that launches `soffice`, uses an isolated temporary profile with a copied Python Script Provider bridge, passes validated request/result JSON files, and performs one process invocation per workbook while preserving the existing external-Python UNO socket strategy elsewhere.
3. Add focused tests for Darwin routing, request/result validation, cleanup and timeout/failure handling, plus regression coverage for the existing strategy. Update internal specification and user-facing documentation only if needed, keeping English/Japanese parity.
4. Run focused tests, lint/type checks and the repository-required non-COM suite; inspect the final diff and commit the verified work locally. Report that actual macOS execution remains unverified if no Mac runner is available.

## Decisions and evidence

- PR #139's original Python discovery change is not the intended fix; its correction identifies a signed-parent launch constraint and demonstrates that the supported route is LibreOffice's in-process Python Script Provider.
- Owner comment `issuecomment-5844725138` approves an independent macOS strategy, isolated `user/Scripts/python` profile, `vnd.sun.star.script:` URL, `uno.getComponentContext()`, reuse of existing extraction helpers, explicit file IPC, and one soffice process per workbook. Windows/Linux keep the existing external-Python + UNO socket strategy.
- Current checkout was clean at `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`, equal to fetched `origin/main`.
- Official LibreOffice SDK/help references document ScriptProvider and `vnd.sun.star.script:` invocation. This Windows workspace has Linux and Windows LibreOffice smoke jobs but no macOS runner.
- ADR classification: `required` for the new platform-specific runtime strategy. Evidence triad: `dev-docs/specs/excel-extraction.md`; `LibreOfficeSession` and `_libreoffice_bridge.py`; tests in `test_libreoffice_macos_script_provider.py`. A proposed ADR-0016 records the rationale without changing the public extraction contract or ADR-0002 fallback policy.

## macOS successor PR integration plan

1. Merge latest `origin/main` into the reviewed macOS branch, retaining ADR-0016 and PR #163's ADR-0017, docs, code and tests.
2. Reconcile the merge diff against both parents, run focused and repository-required checks, and retain the limitation that macOS execution remains unverified.
3. Push the branch and open one successor PR after checking for an existing one; validate and read back its UTF-8 body.
4. Watch checks and reviews. Merge only after required checks are green, review threads are clear and the head matches; then verify `main` inclusion and close PR #139 as superseded.

## PR #164 Codacy and CodeRabbit follow-up (attempt 1)

### Verified findings

- Current local branch and `origin/harumiWeb/macos-script-provider` both start at `e9683c3bfc99ab7ce9122323283556ba3137d8ae`; the worktree is clean, and `origin/main` remains `fc2ca022a6a36fbef7309f1022efa070c74586ff`.
- CodeRabbit thread `discussion_r4769783039` is valid: LibreOffice's Python Script Provider stores the script URL in module `__file__`. Official LibreOffice 25.2.0.3 and current upstream `pythonscript.py` convert `file:` URLs with `uno.fileUrlToSystemPath()` when compiling the script, then set `module.__file__` to the URL; the 26.8.0.3 UNO module exposes the same conversion API. Convert only URL-form `__file__` through UNO before deriving the profile path; retain native-path handling for ordinary imports/tests. Cover an encoded-space and Unicode file URL using a conversion stub that delegates URL conversion rather than reimplementing it.
- CodeRabbit thread `discussion_r4769783051` is valid: the per-consumer startup test asserts two sessions but the Darwin implementation intentionally shares one. Pin that test to non-Darwin and retain/add a separate Darwin single-session regression.
- Codacy check `143472988739` points to `subprocess.run` at `libreoffice.py:476`. The executable comes from the explicitly configured/discovered local LibreOffice runtime; remaining argv entries are fixed flags, the temporary profile URI, and the fixed Script Provider URL. Workbook paths cross the boundary only through validated profile-local JSON, not command text or argv; use an explicit argument list and `shell=False`. If the Bandit B603 annotation remains, keep only a line-local, evidence-backed suppression consistent with adjacent trusted subprocess helpers; do not change CI thresholds or service settings.

### Implementation and verification plan

1. Convert Script Provider `file:` URLs through `uno.fileUrlToSystemPath()` before constructing the profile `Path`, and add an encoded-space/Unicode regression while preserving native-path tests.
2. Make the per-consumer startup test explicitly non-Darwin and cover Darwin's combined single-session behavior separately.
3. Make the soffice invocation's `shell=False` boundary explicit and add a narrowly justified B603 disposition only if required by the analyzer.
4. Run focused bridge/backend/session tests, the repository-required non-COM/non-render suite, Ruff, strict mypy, and pre-commit hooks; inspect diff and platform limitations.
5. Commit and normally push to PR #164, read back the resulting head/checks and both review threads, reply with test/source evidence, and resolve only the two addressed threads. Do not merge PR #164 or close PR #139 in this follow-up; actual macOS execution remains unverified.

### Implementation and local verification

- Implemented in `2a10e68dd575771eec42486a7d948347e88315df`: Script Provider `file:` URL conversion through UNO, encoded space/Unicode regression, explicit non-Darwin setup and Darwin single-session assertion, normalized soffice executable path, explicit `shell=False`, and justified line-local B603 disposition.
- Focused bridge/backend/macOS tests: 74 passed. Required non-COM/non-render suite: 1268 passed, 1 skipped, 36 deselected; coverage 85.10% (required 80%), with four existing openpyxl DrawingML warnings. Strict mypy passed for 90 files; touched-file Ruff, repository pre-commit (Ruff/format/mypy), and `git diff --check` passed.
- Follow-up report: `tasks/macos-script-provider-codacy-coderabbit-followup-report.md`. At implementation head `81f11c2015fcadce52b896915d4768e0c77a2442`, Codacy and CodeQL passed; lint, Ubuntu 3.11, both base-install jobs and Linux LibreOffice smoke passed; remaining test, Windows smoke, Analyze and CodeRabbit jobs were pending. Both addressed CodeRabbit threads were replied to and confirmed resolved. This report-only update will trigger a new check run; the worker completion message records its initial state for coordinator watch setup.
