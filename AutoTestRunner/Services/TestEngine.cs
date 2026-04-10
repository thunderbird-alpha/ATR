using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using AutoTestRunner.Models;
using Newtonsoft.Json;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【テスト実行エンジン仕様】
    //
    // ■ テストフロー種別
    //   VAL（バリデーション）: 同じ画面をリロードして複数ケース実行
    //     エントリー画面 → 値入力 → 確定 → エラー確認 → リロード → 次のケース
    //   PRF（プルーフ）: 1ケース1件で進む
    //     エントリー入力 → 確定(次へ) → ベリファイで同じ値入力 → 確定(次へ)
    //     → 全件完了後、ダッシュボードで整合性チェック → エラー一覧確認
    //
    // ■ エントリーテスト (RunEntryValidationTestAsync) の詳細仕様
    //   【入力フィールドマッピング】
    //     ・Excel InputValues の列挙順(=Excel列順) と Web フィールドの sortNo 順を
    //       1:1で対応させて値を流し込む
    //     ・Excelの項目数がWebフィールド数より多い場合がある → Webフィールド数分だけ入力
    //     ・ログの「入力完了: X/Y項目」のYはWebフィールド数を表示する（Excel列数ではない）
    //
    //   【帳票名チェック】
    //     ・Excel帳票名の先頭8文字が画面帳票名に部分一致するか検証
    //     ・不一致時はスキップして次の帳票を表示（最大50回まで）
    //
    //   【正常系/異常系の判定】
    //     ・異常系: 値入力→確定→エラー確認→フィールドクリア→同じ帳票で次のケース
    //     ・正常系: 値入力→確定→エラーなしなら帳票送信→次の帳票が自動表示
    //
    //   【エラー詳細のフォーマット (FormatFieldErrors)】
    //     ・フィールド別エラーを取得し、同一メッセージをグルーピング
    //     ・例: "CDの計算が一致しません(#1, #2); 1桁から11桁までの数値を入力してください(#5)"
    //     ・#N はsortNo順のフィールドインデックス（1始まり）
    //
    //   【CD（チェックデジット）リトライ (TryCdFieldsRetryAsync)】
    //     ・正常系でエラー発生時、CD項目（正規化名が"CD"で始まる項目）を自動検出
    //     ・後方CDから順に0-9を試行し、フィールド固有エラーが消える値を探す
    //     ・全CDの正解値が見つかったら、まとめて入力して送信を試行
    //     ・成功時: isPass=true, actualResult/errorDetailを「CDリトライで解決(...)」に更新
    //
    //   【CD書き換え (RewriteTestCasesWithCorrectCd)】
    //     ・CD正解値が判明後、残りのテストケースのInputValuesを書き換える
    //       - 異常系テストの対象CD → 正しい値以外の1桁数字に置換
    //       - 対象外のCD → 正しい値に書き換え
    //       - 正常系のCD → すべて正しい値に書き換え
    //     ・書き換え備考を _cdRewriteNotes に記録（リトライ元ケース自体にも記録する）
    //     ・備考形式: "CD書換: CD1: 8→4(正解値), CD2: 5→0(正解値)"
    //
    //   【Pass/Fail判定 (CompareValidationResult)】
    //     ・期待結果と実際の結果を比較
    //     ・CDリトライ成功時はisPass=true、errorDetailもCDリトライ結果に更新する
    //
    //   【システムエラーリカバリ (RecoverFromSystemErrorAsync)】
    //     ・「EX-999-999-001 予期しないエラーが発生しました」ページを検出
    //     ・検出方法: /error/redirect フォームの存在 or 「予期しないエラー」テキスト
    //     ・リカバリフロー:
    //       1. 「トップへ戻る」ボタンクリック
    //       2. 団体選択ページへ遷移（ログイン画面なら再ログイン）
    //       3. 団体選択 → ダッシュボード → エントリーボタン(入力仕様書で種類判定)
    //       4. 同じテストケースからリトライ
    //     ・検出タイミング: 各ケースのループ先頭 + 例外後リカバリ時
    //     ・リカバリ失敗時はテストを中止
    //
    //   【完了ダイアログ】
    //     ・「処理可能な帳票がありません」ダイアログ検出時、残りケースをスキップ
    // ============================================================================
    /// <summary>
    /// テスト実行エンジン
    /// </summary>
    public class TestEngine
    {
        private readonly BrowserController _browser;
        private readonly AppConfig _config;
        private readonly List<TestResult> _results;
        private CancellationTokenSource _cts;
        private bool _isRunning;

        /// <summary>SQLiteデータベース（nullの場合はDB保存しない）</summary>
        private TestResultDatabase _db;
        private long _currentRunId;
        private string _organization = "";

        /// <summary>CD書き換え情報（テストケース番号 → 書き換え備考文字列）</summary>
        private Dictionary<string, string> _cdRewriteNotes = new Dictionary<string, string>();

        /// <summary>入力仕様書（帳票名→エントリーボタン種別のマッピング用）</summary>
        private InputSpecReader _inputSpec;

        /// <summary>ログ出力イベント</summary>
        public event Action<LogLevel, string> OnLog;

        /// <summary>テスト結果追加イベント</summary>
        public event Action<TestResult> OnResult;

        /// <summary>進捗更新イベント (current, total)</summary>
        public event Action<int, int> OnProgress;

        public List<TestResult> Results { get { return _results; } }
        public bool IsRunning { get { return _isRunning; } }
        /// <summary>直前のテスト実行が致命エラーで中断されたか</summary>
        public bool LastRunAborted { get; set; }

        /// <summary>上書きせず実施時のスキップ対象キー (シート名|テストケースNo) のセット</summary>
        private HashSet<string> _skipKeySet;
        public void SetSkipKeySet(HashSet<string> set) { _skipKeySet = set; }

        public TestEngine(BrowserController browser, AppConfig config)
        {
            _browser = browser;
            _config = config;
            _results = new List<TestResult>();
        }

        /// <summary>
        /// SQLiteデータベースを設定する
        /// </summary>
        public void SetDatabase(TestResultDatabase db)
        {
            _db = db;
        }

        /// <summary>
        /// テスト対象の団体名を設定する
        /// </summary>
        public void SetOrganization(string organization)
        {
            _organization = organization ?? "";
        }

        /// <summary>
        /// 入力仕様書リーダーを設定する
        /// </summary>
        public void SetInputSpec(InputSpecReader spec)
        {
            _inputSpec = spec;
        }

        /// <summary>
        /// テスト実行を中断
        /// </summary>
        public void Cancel()
        {
            if (_cts != null) _cts.Cancel();
        }

        /// <summary>
        /// 指定シートのテストを実行
        /// </summary>
        public async Task RunSheetTestAsync(TestSheetData sheetData)
        {
            _isRunning = true;
            _cts = new CancellationTokenSource();

            try
            {
                Log(LogLevel.Info, string.Format("=== シート '{0}' テスト開始 ({1}ケース) ===",
                    sheetData.SheetName, sheetData.Cases.Count));

                if (sheetData.IsValidation)
                {
                    await RunValidationTestAsync(sheetData);
                }
                else if (sheetData.IsProof)
                {
                    await RunProofTestAsync(sheetData);
                }

                int passed = 0;
                int total = 0;
                foreach (var r in _results)
                {
                    if (r.SheetName == sheetData.SheetName)
                    {
                        total++;
                        if (r.IsPass) passed++;
                    }
                }
                Log(LogLevel.Info, string.Format("=== シート '{0}' 完了: {1}/{2} Pass ===",
                    sheetData.SheetName, passed, total));
            }
            catch (OperationCanceledException)
            {
                Log(LogLevel.Warn, "テストが中断されました");
            }
            catch (Exception ex)
            {
                Log(LogLevel.Error, string.Format("テスト実行エラー: {0}", ex.Message));
            }
            finally
            {
                _isRunning = false;
            }
        }

        // ================================================
        // VAL（バリデーション）テスト
        //   同じ画面をリロードして何度もテスト
        // ================================================
        private async Task RunValidationTestAsync(TestSheetData sheetData)
        {
            for (int i = 0; i < sheetData.Cases.Count; i++)
            {
                _cts.Token.ThrowIfCancellationRequested();
                RaiseProgress(i + 1, sheetData.Cases.Count);

                var tc = sheetData.Cases[i];
                var startTime = DateTime.Now;

                Log(LogLevel.Info, string.Format("[{0}/{1}] {2} ({3})",
                    i + 1, sheetData.Cases.Count, tc.TestCaseNo, tc.Category));

                try
                {
                    // ページリロード（初回以外）
                    if (i > 0)
                    {
                        await _browser.ReloadPageAsync();
                        await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                    }

                    // 全入力フィールドに値を設定
                    await _browser.FillEntryFieldsAsync(tc.InputValues);
                    await Task.Delay(500, _cts.Token);

                    // 確定ボタンクリック
                    await _browser.ClickConfirmNextAsync();
                    await Task.Delay(_config.DefaultWaitMs, _cts.Token);

                    // バリデーションエラーを取得（フィールド別）
                    var fieldErrors = await _browser.GetAllFieldValidationErrorsAsync();
                    var errors = await _browser.GetValidationErrorsAsync();

                    string actualResult = FormatFieldErrors(fieldErrors, errors);

                    // 期待結果と照合
                    bool isPass = CompareValidationResult(tc.ExpectedResult, actualResult, tc.NormalOrAbnormal);

                    var result = CreateResult(tc, sheetData.SheetName, actualResult, isPass, startTime);
                    AddResult(result);

                    Log(isPass ? LogLevel.Success : LogLevel.Error,
                        string.Format("  {0}: 期待[{1}] / 実際[{2}]",
                            isPass ? "Pass" : "FAIL", tc.ExpectedResult, actualResult));
                }
                catch (Exception ex)
                {
                    var result = CreateResult(tc, sheetData.SheetName,
                        "例外: " + ex.Message, false, startTime);
                    AddResult(result);
                    Log(LogLevel.Error, string.Format("  例外: {0}", ex.Message));
                }
            }
        }

        // ================================================
        // PRF（プルーフ）テスト
        //   1ケース1件入力 → エントリー+ベリファイ → 整合性チェック
        // ================================================
        private async Task RunProofTestAsync(TestSheetData sheetData)
        {
            // Phase 1: 全ケースについてエントリー入力
            Log(LogLevel.Info, "--- Phase 1: エントリー入力 ---");
            for (int i = 0; i < sheetData.Cases.Count; i++)
            {
                _cts.Token.ThrowIfCancellationRequested();
                var tc = sheetData.Cases[i];

                Log(LogLevel.Info, string.Format("  エントリー [{0}/{1}] {2}",
                    i + 1, sheetData.Cases.Count, tc.TestCaseNo));

                await _browser.FillEntryFieldsAsync(tc.InputValues);
                await Task.Delay(500, _cts.Token);
                await _browser.ClickConfirmNextAsync();
                await Task.Delay(_config.DefaultWaitMs, _cts.Token);
            }

            // ダッシュボードに戻る
            await _browser.ClickBackToDashboardAsync();
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            // Phase 2: 全ケースについてベリファイ入力（同じ値）
            Log(LogLevel.Info, "--- Phase 2: ベリファイ入力 ---");

            // ダッシュボードからベリファイボタンを探してクリック
            // （具体的な帳票種類は画面の状態に依存するため、
            //   ベリファイ件数 > 0 のボタンを探す）
            await ClickFirstAvailableButton("verify");
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            for (int i = 0; i < sheetData.Cases.Count; i++)
            {
                _cts.Token.ThrowIfCancellationRequested();
                var tc = sheetData.Cases[i];

                Log(LogLevel.Info, string.Format("  ベリファイ [{0}/{1}] {2}",
                    i + 1, sheetData.Cases.Count, tc.TestCaseNo));

                await _browser.FillEntryFieldsAsync(tc.InputValues);
                await Task.Delay(500, _cts.Token);
                await _browser.ClickConfirmNextAsync();
                await Task.Delay(_config.DefaultWaitMs, _cts.Token);
            }

            // ダッシュボードに戻る
            await _browser.ClickBackToDashboardAsync();
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            // Phase 3: 整合性チェック実行
            Log(LogLevel.Info, "--- Phase 3: 整合性チェック ---");
            await _browser.ClickConsistencyCheckAsync();
            await Task.Delay(_config.DefaultWaitMs * 2);

            // 整合性チェックエラー一覧を取得
            string errorList = await _browser.GetConsistencyErrorListAsync();
            string errorCount = await _browser.GetConsistencyErrorCountAsync();

            Log(LogLevel.Info, string.Format("整合性チェックエラー: {0}件", errorCount));

            // 各テストケースの結果を判定
            for (int i = 0; i < sheetData.Cases.Count; i++)
            {
                RaiseProgress(i + 1, sheetData.Cases.Count);
                var tc = sheetData.Cases[i];
                var startTime = DateTime.Now;

                // プルーフの場合、整合性チェックエラー一覧に期待するエラーが含まれるかで判定
                bool isPass = CompareProofResult(tc.ExpectedResult, errorList, errorCount);
                string actualResult = string.Format("整合性チェックエラー {0}件", errorCount);

                var result = CreateResult(tc, sheetData.SheetName, actualResult, isPass, startTime);
                AddResult(result);

                Log(isPass ? LogLevel.Success : LogLevel.Error,
                    string.Format("  {0} {1}: 期待[{2}]",
                        isPass ? "Pass" : "FAIL", tc.TestCaseNo, tc.ExpectedResult));
            }
        }

        // ================================================
        // ログイン・初期遷移
        // ================================================

        /// <summary>
        /// ログイン → 団体選択 → ダッシュボード まで遷移
        /// </summary>
        public async Task<bool> LoginAndNavigateAsync()
        {
            _cts = new CancellationTokenSource();
            Log(LogLevel.Info, "ログイン開始...");
            await _browser.NavigateAsync(_config.LoginUrl);

            await _browser.LoginAsync(_config.LoginId, _config.Password);
            bool loginOk = await _browser.WaitForUrlContainsAsync("/tp/lgselect", 120000, _cts.Token);
            if (!loginOk)
            {
                Log(LogLevel.Error, "ログイン失敗: 団体選択ページに遷移しませんでした");
                return false;
            }
            Log(LogLevel.Success, "ログイン成功 → 団体選択ページ");
            return true;
        }

        /// <summary>
        /// 団体選択でエントリー未処理 >= 1 の行を選択
        /// </summary>
        public async Task<bool> SelectOrganizationAsync(string clickType)
        {
            _cts = new CancellationTokenSource();
            Log(LogLevel.Info, string.Format("団体選択: {0} 対象の行を検索...", _config.TargetOrganization));
            bool clicked = await _browser.ClickOrganizationRowAsync(_config.TargetOrganization, clickType);

            if (!clicked)
            {
                Log(LogLevel.Error, string.Format("{0} 未処理が1件以上の行が見つかりませんでした", clickType));
                return false;
            }

            bool dashOk = await _browser.WaitForUrlContainsAsync("/tp/dashboard/", 120000, _cts.Token);
            if (!dashOk)
            {
                Log(LogLevel.Error, "ダッシュボードへの遷移に失敗しました");
                return false;
            }

            Log(LogLevel.Success, "ダッシュボードに遷移しました");
            return true;
        }

        /// <summary>
        /// 帳票判定SV確認を処理（必要な件数だけ確定）
        /// formIdPrefix: 帳票ID番号部分 ("81", "330" 等)
        /// formTypeName: 帳票種別フルネーム (部分一致用)
        /// </summary>
        public async Task<int> ProcessSvConfirmAsync(string formIdPrefix, string formTypeName, int count)
        {
            _cts = new CancellationTokenSource();
            Log(LogLevel.Info, string.Format("帳票判定SV確認: ID={0}, 名前={1}, {2}件処理",
                string.IsNullOrEmpty(formIdPrefix) ? "(自動)" : formIdPrefix,
                string.IsNullOrEmpty(formTypeName) ? "(自動)" : formTypeName,
                count));

            // ダッシュボードからSV確認画面へ遷移
            bool svClicked = await _browser.ClickSvConfirmButtonAsync();
            if (!svClicked)
            {
                Log(LogLevel.Error, "SV確認ボタンが見つからないか、0件です");
                return 0;
            }

            bool onSvPage = await _browser.WaitForUrlContainsAsync("form-decision-sv-confirm", 120000, _cts.Token);
            if (!onSvPage)
            {
                Log(LogLevel.Error, "帳票判定SV確認画面への遷移に失敗しました");
                return 0;
            }
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            int confirmed = 0;
            for (int i = 0; i < count; i++)
            {
                if (_cts != null) _cts.Token.ThrowIfCancellationRequested();

                if (!_browser.IsOnSvConfirmPage())
                {
                    Log(LogLevel.Warn, "SV確認画面から離れました。処理を終了します。");
                    break;
                }

                string result = await _browser.ProcessOneSvConfirmAsync(formIdPrefix, formTypeName);

                if (!string.IsNullOrEmpty(result))
                {
                    confirmed++;
                    Log(LogLevel.Success, string.Format("  [{0}/{1}] 確定: {2}", i + 1, count, result));
                }
                else
                {
                    Log(LogLevel.Warn, string.Format("  [{0}/{1}] スキップ", i + 1, count));
                    await _browser.ClickSkipFormAsync();
                }

                await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                RaiseProgress(i + 1, count);
            }

            // ダッシュボードに戻る
            await _browser.ClickBackToDashboardAsync();
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            Log(LogLevel.Info, string.Format("帳票判定SV確認完了: {0}/{1}件確定", confirmed, count));
            return confirmed;
        }

        // ================================================
        // エントリー VAL（バリデーション）テスト
        //   エントリー画面上で異常系→リロード、正常系→次の帳票へ
        //   正常系でCD項目エラー時は0-9を試行
        //   結果はSQLiteデータベースに記録
        // ================================================

        /// <summary>
        /// エントリー画面でバリデーションテストを実行
        /// 異常系: 値入力→確定→エラー確認→リロード（帳票はまだキューに残る）
        /// 正常系: 値入力→確定→帳票送信→次の帳票が自動表示
        ///         CD項目でエラーの場合は0-9を順に試す
        /// 完了ダイアログ表示時は残りケースをスキップ
        /// </summary>
        public async Task RunEntryValidationTestAsync(TestSheetData sheetData)
        {
            _isRunning = true;
            _cts = new CancellationTokenSource();
            _cdRewriteNotes.Clear();
            LastRunAborted = false;

            // DBにテスト実行(run)を作成
            string formName = "";
            string paymentDate = "";
            if (sheetData.Cases.Count > 0)
            {
                formName = sheetData.Cases[0].FormName;
                paymentDate = sheetData.Cases[0].PaymentDate;
            }
            if (_db != null)
            {
                _currentRunId = _db.CreateRun(
                    _organization, _config.TestDataExcelPath, sheetData.SheetName, formName, paymentDate);
            }

            int runPassed = 0;
            int runFailed = 0;
            int runSkipped = 0;

            try
            {
                Log(LogLevel.Info, string.Format("=== エントリーテスト '{0}' 開始 ({1}ケース) ===",
                    sheetData.SheetName, sheetData.Cases.Count));

                // 最初の1回だけフィールドマッピングをデバッグ出力
                if (sheetData.Cases.Count > 0 && sheetData.Cases[0].InputValues.Count > 0)
                {
                    string debugMap = await _browser.GetFieldMappingDebugAsync(sheetData.Cases[0].InputValues);
                    Log(LogLevel.Info, string.Format("フィールドマッピング:\n{0}", debugMap));
                }

                bool entryConsumed = false;
                int formSkipCount = 0;
                const int MAX_FORM_SKIPS = int.MaxValue; // 帳票スキップ上限なし（無限）

                for (int i = 0; i < sheetData.Cases.Count; i++)
                {
                    _cts.Token.ThrowIfCancellationRequested();
                    RaiseProgress(i + 1, sheetData.Cases.Count);

                    var tc = sheetData.Cases[i];
                    var startTime = DateTime.Now;
                    string actualBatchSeqNo = "";
                    string cdRetryResult = "";

                    Log(LogLevel.Info, string.Format("[{0}/{1}] {2} ({3}) 対象: {4}",
                        i + 1, sheetData.Cases.Count, tc.TestCaseNo,
                        tc.NormalOrAbnormal, tc.TargetItem));

                    // 上書きせず実施: 既に実行済みのケースはスキップ
                    if (_skipKeySet != null && _skipKeySet.Contains(sheetData.SheetName + "|" + tc.TestCaseNo))
                    {
                        Log(LogLevel.Info, "  既に実行済みのためスキップ");
                        runSkipped++;
                        continue;
                    }

                    bool needRecoveryReload = false;
                    string actualResult = "";
                    bool isPass = false;
                    string errorDetail = "";

                    try
                    {
                        // 完了ダイアログが出ていないか確認
                        bool noMore = await _browser.HasNoMoreFormsDialogAsync();
                        if (noMore)
                        {
                            Log(LogLevel.Warn, "処理可能な帳票がありません。残りのケースをスキップします。");
                            for (int j = i; j < sheetData.Cases.Count; j++)
                            {
                                var skipTc = sheetData.Cases[j];
                                var skipResult = CreateResult(skipTc, sheetData.SheetName,
                                    "スキップ: 帳票なし", false, DateTime.Now);
                                AddResult(skipResult);
                                SaveResultToDb(skipTc, sheetData.SheetName, "", "スキップ: 帳票なし",
                                    false, "", "", DateTime.Now, TimeSpan.Zero);
                                runSkipped++;
                            }
                            await _browser.ClickDialogDashboardButtonAsync();
                            await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                            break;
                        }

                        // システムエラーページの検出
                        bool isSystemError = await _browser.IsOnSystemErrorPageAsync();
                        if (isSystemError)
                        {
                            Log(LogLevel.Warn, "システムエラーページを検出しました。団体選択からリカバリします...");
                            bool recovered = await RecoverFromSystemErrorAsync(sheetData);
                            if (recovered)
                            {
                                Log(LogLevel.Success, "リカバリ成功。同じケースからリトライします。");
                                entryConsumed = false;
                                i--; // 同じケースをリトライ
                                continue;
                            }
                            else
                            {
                                Log(LogLevel.Error, "リカバリに失敗しました。テストを中止します。");
                                var errResult = CreateResult(tc, sheetData.SheetName,
                                    "エラー: システムエラーからのリカバリ失敗", false, startTime);
                                AddResult(errResult);
                                SaveResultToDb(tc, sheetData.SheetName, "", "システムエラーリカバリ失敗",
                                    false, "システムエラーリカバリ失敗", "", startTime, DateTime.Now - startTime);
                                runFailed++;
                                break;
                            }
                        }

                        // エントリー画面にいるか確認
                        if (!_browser.IsOnEntryPage())
                        {
                            Log(LogLevel.Warn, "エントリー画面から離れています。団体選択からリカバリして同ケースを再試行します...");
                            bool recovered = await RecoverFromSystemErrorAsync(sheetData);
                            if (recovered)
                            {
                                Log(LogLevel.Success, "リカバリ成功。同じケースからリトライします。");
                                entryConsumed = false;
                                i--; // 同じケースを再試行
                                continue;
                            }
                            else
                            {
                                Log(LogLevel.Error, "リカバリに失敗しました。当該ケースを失敗扱いにして次へ進みます。");
                                var errResult = CreateResult(tc, sheetData.SheetName,
                                    "エラー: エントリー画面外（リカバリ失敗）", false, startTime);
                                AddResult(errResult);
                                SaveResultToDb(tc, sheetData.SheetName, "", "エラー: エントリー画面外（リカバリ失敗）",
                                    false, "エントリー画面外", "", startTime, DateTime.Now - startTime);
                                runFailed++;
                                continue;
                            }
                        }

                        // 前回の正常系で帳票が進んだ場合、ページ読み込みを待つ
                        if (entryConsumed)
                        {
                            await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                            entryConsumed = false;
                        }

                        // エントリー画面の描画が落ち着くまで待機
                        // (スピナー消失 + 帳票名が空でない状態が安定するまで)
                        await _browser.WaitForEntryPageReadyAsync(30000, _cts.Token);
                        // ヘッダ情報取得（実際のバッチ連番を記録）
                        var pageInfo = await _browser.GetEntryPageInfoAsync();
                        actualBatchSeqNo = pageInfo.batchSeqNo ?? "";
                        if (!string.IsNullOrEmpty(actualBatchSeqNo))
                        {
                            Log(LogLevel.Info, string.Format("  バッチ連番: {0} (Excel: {1})",
                                actualBatchSeqNo, tc.BatchSeqNo));
                        }

                        // 帳票名チェック: "_ "以降の本体部分で完全一致検証
                        string webFormName = pageInfo.formName ?? "";
                        if (!IsFormNameMatch(tc.FormName, webFormName))
                        {
                            formSkipCount++;
                            Log(LogLevel.Warn, string.Format(
                                "  帳票名不一致 → スキップ [{0}/{1}] (期待: {2}, 画面: {3})",
                                formSkipCount, MAX_FORM_SKIPS, tc.FormName, webFormName));

                            if (formSkipCount >= MAX_FORM_SKIPS)
                            {
                                Log(LogLevel.Error, "帳票スキップ上限に達しました。テストを中止します。");
                                var skipResult = CreateResult(tc, sheetData.SheetName,
                                    "エラー: 帳票名不一致でスキップ上限到達", false, startTime);
                                AddResult(skipResult);
                                SaveResultToDb(tc, sheetData.SheetName, actualBatchSeqNo,
                                    "帳票名不一致スキップ上限", false,
                                    string.Format("期待={0}, 画面={1}", tc.FormName, webFormName),
                                    "", startTime, DateTime.Now - startTime);
                                runFailed++;
                                LastRunAborted = true;
                                break;
                            }

                            await _browser.ClickEntrySkipAsync();
                            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

                            // スキップ後、次の帳票が表示されるので同じケースをリトライ
                            i--;
                            continue;
                        }
                        formSkipCount = 0; // 一致したらカウンタリセット

                        // 入力前: 画面を更新し、既存の入力値・エラー表示を完全にクリア
                        await _browser.ReloadPageAsync();
                        await _browser.WaitForUrlContainsAsync("/tp/entry/", 60000, _cts.Token);
                        await _browser.WaitForEntryPageReadyAsync(30000, _cts.Token);
                        await _browser.ClearAllEntryFieldsAsync();
                        await Task.Delay(200, _cts.Token);

                        // 全入力フィールドに値を設定（順番マッチング）
                        int filledCount = await _browser.FillEntryFieldsNormalizedAsync(tc.InputValues);
                        // Webフィールド数を取得して表示（Excel列数ではなく実際の項目数）
                        int webFieldCount = await _browser.GetEntryFieldCountAsync();
                        Log(LogLevel.Info, string.Format("  入力完了: {0}/{1}項目",
                            filledCount, webFieldCount));
                        await Task.Delay(500, _cts.Token);

                        // 確定（次へ）ボタンクリック前にバッチ連番を保持
                        string preBatchSeqNo = actualBatchSeqNo;

                        // 確定（次へ）ボタンクリック
                        await _browser.ClickConfirmNextAsync();

                        // 判定ループ: 最大3分
                        //   1) バッチ連番が変化 → エラーなしで次帳票へ進んだ
                        //   2) いずれかの入力項目にエラー表示 → エラー
                        //   3) どちらでもない → 引き続き待機
                        var fieldErrors = new List<BrowserController.FieldError>();
                        var errors = new List<string>();
                        int judgeElapsed = 0;
                        const int judgeMaxMs = 180000;
                        bool advanced = false;
                        while (judgeElapsed < judgeMaxMs)
                        {
                            await Task.Delay(500, _cts.Token);
                            judgeElapsed += 500;
                            // 1) バッチ連番チェック
                            var nowInfo = await _browser.GetEntryPageInfoAsync();
                            string nowBatch = nowInfo.batchSeqNo ?? "";
                            if (!string.IsNullOrEmpty(nowBatch) && nowBatch != preBatchSeqNo)
                            {
                                advanced = true;
                                actualBatchSeqNo = nowBatch;
                                break;
                            }
                            // 2) フィールドエラーチェック
                            fieldErrors = await _browser.GetAllFieldValidationErrorsAsync();
                            if (fieldErrors != null && fieldErrors.Count > 0)
                            {
                                errors = await _browser.GetValidationErrorsAsync();
                                break;
                            }
                        }
                        if (!advanced && (fieldErrors == null || fieldErrors.Count == 0))
                        {
                            Log(LogLevel.Warn, "  判定タイムアウト (3分): バッチ連番変化もエラー表示も検出されませんでした。");
                        }
                        if (fieldErrors == null) fieldErrors = await _browser.GetAllFieldValidationErrorsAsync();
                        // 旧互換: 全体エラーリストも取得（CompareValidationResult用）
                        if (errors == null || errors.Count == 0) errors = await _browser.GetValidationErrorsAsync();

                        // actualResult: "エラーメッセージ(#1, #3); 別エラー(#5)" 形式
                        actualResult = FormatFieldErrors(fieldErrors, errors);
                        errorDetail = actualResult;

                        // 期待結果と照合
                        isPass = CompareValidationResult(tc.ExpectedResult, actualResult, tc.NormalOrAbnormal);

                        // 合計票特例: エラーが出現していれば、そのフィールドがテスト対象項目と
                        // 異なっていても Pass とする（合計票は項目間の相互チェックがあるため）
                        if (!isPass
                            && !string.IsNullOrEmpty(tc.FormName) && tc.FormName.Contains("合計票")
                            && tc.NormalOrAbnormal == "異常系"
                            && (fieldErrors.Count > 0 || errors.Count > 0))
                        {
                            Log(LogLevel.Info, "  合計票特例: エラー出現項目が対象外でも Pass 扱い");
                            isPass = true;
                        }

                        // ================================================
                        // 正常系でエラーが出た場合: CD項目を0-9で試行
                        // ================================================
                        if (tc.NormalOrAbnormal == "正常系" && (fieldErrors.Count > 0 || errors.Count > 0))
                        {
                            Log(LogLevel.Warn, "  正常系でエラー発生。CD項目のリトライを試みます...");
                            var cdOutcome = await TryCdFieldsRetryAsync(tc, actualBatchSeqNo);
                            cdRetryResult = cdOutcome.Description;

                            if (!string.IsNullOrEmpty(cdRetryResult))
                            {
                                Log(LogLevel.Info, string.Format("  CDリトライ結果: {0}", cdRetryResult));
                            }

                            if (cdOutcome.FormSubmitted)
                            {
                                // CDリトライで帳票が送信された
                                actualResult = string.Format("CDリトライで解決 ({0})", cdRetryResult);
                                errorDetail = actualResult;
                                isPass = true;
                                entryConsumed = true;

                                // リトライ元ケース自体にもCD書き換え備考を記録
                                if (cdOutcome.CorrectCdValues.Count > 0)
                                {
                                    var selfChanges = new List<string>();
                                    foreach (var cdKv in cdOutcome.CorrectCdValues)
                                    {
                                        string normName = BrowserController.NormalizeToHalfWidth(cdKv.Key);
                                        string origVal = tc.InputValues.ContainsKey(cdKv.Key) ? tc.InputValues[cdKv.Key] : "?";
                                        selfChanges.Add(string.Format("{0}: {1}→{2}(正解値)",
                                            normName, origVal, cdKv.Value));
                                    }
                                    if (selfChanges.Count > 0)
                                    {
                                        _cdRewriteNotes[tc.TestCaseNo] = "CD書換: " + string.Join(", ", selfChanges);
                                    }

                                    // 残りのテストケースのCD値を書き換え
                                    RewriteTestCasesWithCorrectCd(
                                        sheetData.Cases, i + 1, cdOutcome.CorrectCdValues);
                                }
                            }
                            else
                            {
                                // CDリトライでも解決しなかった
                                actualResult = string.Format("{0} [CDリトライ: {1}]",
                                    actualResult, string.IsNullOrEmpty(cdRetryResult) ? "CD項目なし" : cdRetryResult);
                            }
                        }

                        var result = CreateResult(tc, sheetData.SheetName, actualResult, isPass, startTime);
                        AddResult(result);

                        Log(isPass ? LogLevel.Success : LogLevel.Error,
                            string.Format("  {0}: 期待[{1}] / 実際[{2}]",
                                isPass ? "Pass" : "FAIL", tc.ExpectedResult, actualResult));

                        if (isPass) runPassed++; else runFailed++;

                        // 後処理
                        if (tc.NormalOrAbnormal == "正常系" && !entryConsumed)
                        {
                            // エラーなしで確定成功した場合
                            if (errors.Count == 0)
                            {
                                entryConsumed = true;
                                await Task.Delay(500, _cts.Token);
                            }
                            else
                            {
                                // 正常系だがエラーあり → クリアして同じ帳票で再試行可能に
                                await _browser.ClearAllEntryFieldsAsync();
                                await Task.Delay(200, _cts.Token);
                            }
                        }
                        else if (tc.NormalOrAbnormal != "正常系")
                        {
                            // 異常系: クリアして同じ帳票で次のケースへ
                            await _browser.ClearAllEntryFieldsAsync();
                            await Task.Delay(200, _cts.Token);
                        }
                        else
                        {
                            // 正常系 + entryConsumed=true (CDリトライ成功等)
                            await Task.Delay(500, _cts.Token);
                        }
                    }
                    catch (Exception ex)
                    {
                        actualResult = "例外: " + ex.Message;
                        errorDetail = ex.ToString();
                        var result = CreateResult(tc, sheetData.SheetName,
                            actualResult, false, startTime);
                        AddResult(result);
                        Log(LogLevel.Error, string.Format("  例外: {0}", ex.Message));
                        runFailed++;
                        needRecoveryReload = true;
                    }

                    // DB保存
                    SaveResultToDb(tc, sheetData.SheetName, actualBatchSeqNo,
                        actualResult, isPass, errorDetail, cdRetryResult,
                        startTime, DateTime.Now - startTime);

                    // 例外後リカバリ（catch内ではawaitできない）
                    if (needRecoveryReload)
                    {
                        try
                        {
                            // システムエラーページかチェック
                            bool sysErr = await _browser.IsOnSystemErrorPageAsync();
                            if (sysErr)
                            {
                                Log(LogLevel.Warn, "例外後にシステムエラーページを検出。リカバリを試みます...");
                                bool recovered = await RecoverFromSystemErrorAsync(sheetData);
                                if (recovered)
                                {
                                    Log(LogLevel.Success, "リカバリ成功。次のケースからテストを継続します。");
                                    entryConsumed = false;
                                }
                                else
                                {
                                    Log(LogLevel.Error, "リカバリに失敗しました。テストを中止します。");
                                    break;
                                }
                            }
                            else
                            {
                                await _browser.ReloadPageAsync();
                                await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                            }
                        }
                        catch { }
                    }
                }

                // 結果サマリ
                int totalCount = runPassed + runFailed + runSkipped;
                Log(LogLevel.Info, string.Format(
                    "=== エントリーテスト '{0}' 完了: Pass={1}, Fail={2}, Skip={3} / 合計{4} ===",
                    sheetData.SheetName, runPassed, runFailed, runSkipped, totalCount));

                // DBサマリ更新
                if (_db != null)
                {
                    _db.UpdateRunSummary(_currentRunId, totalCount, runPassed, runFailed, runSkipped);
                }
            }
            catch (OperationCanceledException)
            {
                Log(LogLevel.Warn, "テストが中断されました");
            }
            catch (Exception ex)
            {
                Log(LogLevel.Error, string.Format("エントリーテスト実行エラー: {0}", ex.Message));
            }
            finally
            {
                _isRunning = false;
            }
        }

        // ================================================
        // システムエラーからのリカバリ
        // エラーページ → トップへ戻る → 団体選択 → ダッシュボード → エントリー画面
        // ================================================

        /// <summary>
        /// システムエラーページからエントリー画面まで復帰する
        /// </summary>
        private async Task<bool> RecoverFromSystemErrorAsync(TestSheetData sheetData)
        {
            try
            {
                // Step 1: 「トップへ戻る」をクリック
                Log(LogLevel.Info, "  [リカバリ] トップへ戻るボタンをクリック...");
                await _browser.ClickErrorPageTopButtonAsync();
                await Task.Delay(_config.DefaultWaitMs * 2);

                // Step 2: 団体選択ページへ遷移を確認（トップがログインの場合もある）
                bool onLgSelect = await _browser.WaitForUrlContainsAsync("/tp/lgselect", 120000, _cts.Token);
                if (!onLgSelect)
                {
                    // ログインページに戻った可能性 → 再ログイン
                    string currentUrl = _browser.GetCurrentUrl();
                    Log(LogLevel.Warn, string.Format("  [リカバリ] 団体選択に遷移できません (URL: {0})。再ログインを試みます...", currentUrl));
                    await _browser.LoginAsync(_config.LoginId, _config.Password);
                    onLgSelect = await _browser.WaitForUrlContainsAsync("/tp/lgselect", 120000, _cts.Token);
                    if (!onLgSelect)
                    {
                        Log(LogLevel.Error, "  [リカバリ] 再ログイン後も団体選択に到達できません。");
                        return false;
                    }
                }
                Log(LogLevel.Info, "  [リカバリ] 団体選択ページに到達");
                await Task.Delay(_config.DefaultWaitMs, _cts.Token);

                // Step 3: 団体を選択 → ダッシュボード
                string paymentDate = "";
                string formName = "";
                if (sheetData.Cases.Count > 0)
                {
                    paymentDate = sheetData.Cases[0].PaymentDate;
                    formName = sheetData.Cases[0].FormName;
                }

                Log(LogLevel.Info, string.Format("  [リカバリ] 団体選択: {0} / 公金日: {1}",
                    _organization, paymentDate));

                bool clicked = await _browser.ClickOrganizationRowByDateAsync(_organization, paymentDate);
                if (!clicked && !string.IsNullOrEmpty(paymentDate))
                {
                    clicked = await _browser.ClickOrganizationRowByDateAsync(_organization, "");
                }
                if (!clicked)
                {
                    Log(LogLevel.Error, string.Format("  [リカバリ] 団体 '{0}' の行をクリックできません", _organization));
                    return false;
                }

                bool onDash = await _browser.WaitForUrlContainsAsync("/tp/dashboard/", 120000, _cts.Token);
                if (!onDash)
                {
                    Log(LogLevel.Error, "  [リカバリ] ダッシュボードへの遷移に失敗");
                    return false;
                }
                Log(LogLevel.Info, "  [リカバリ] ダッシュボードに到達");
                await Task.Delay(_config.DefaultWaitMs, _cts.Token);

                // Step 4: エントリーボタンをクリック（入力仕様書で帳票種類を判定）
                string entryButtonType = null;
                if (_inputSpec != null)
                {
                    entryButtonType = _inputSpec.GetEntryButtonType(formName);
                }
                Log(LogLevel.Info, string.Format("  [リカバリ] エントリーボタンをクリック (帳票名: {0}, 種類: {1})",
                    formName, string.IsNullOrEmpty(entryButtonType) ? "自動判定" : entryButtonType));
                bool entryClicked = await _browser.ClickEntryButtonAsync(entryButtonType);
                if (!entryClicked)
                {
                    Log(LogLevel.Error, "  [リカバリ] エントリーボタンのクリックに失敗");
                    return false;
                }

                bool onEntry = await _browser.WaitForUrlContainsAsync("/tp/entry/", 120000, _cts.Token);
                if (!onEntry)
                {
                    Log(LogLevel.Error, "  [リカバリ] エントリー画面への遷移に失敗");
                    return false;
                }

                await Task.Delay(_config.DefaultWaitMs, _cts.Token);
                Log(LogLevel.Success, "  [リカバリ] エントリー画面に復帰しました");
                return true;
            }
            catch (Exception ex)
            {
                Log(LogLevel.Error, string.Format("  [リカバリ] 例外: {0}", ex.Message));
                return false;
            }
        }

        // ================================================
        // CDリトライ: 正常系テストでエラー発生時、CD項目を0-9で試行
        // ================================================

        /// <summary>CDリトライの結果</summary>
        private class CdRetryOutcome
        {
            public string Description;
            public bool FormSubmitted;
            /// <summary>判明した正しいCD値 (ExcelKey → 正しい数字)</summary>
            public Dictionary<string, string> CorrectCdValues;
            public CdRetryOutcome()
            {
                Description = "";
                FormSubmitted = false;
                CorrectCdValues = new Dictionary<string, string>();
            }
        }

        /// <summary>CDフィールドの情報（リトライ用）</summary>
        private class CdFieldEntry
        {
            public string ExcelKey;
            public string NormName;
            public string OriginalValue;
            public int ExcelIndex;
            public string FieldId;
            public CdFieldEntry() { ExcelKey = ""; NormName = ""; OriginalValue = ""; FieldId = ""; }
        }

        /// <summary>
        /// CD（チェックデジット）項目を0-9で順に試し、エラーが解消する値を探す
        /// 各CD項目の直下のエラーメッセージが消えたら、その値が正しいと判定
        /// 全CD項目の正しい値が見つかったら、最後にまとめて入力して送信を試みる
        /// </summary>
        private async Task<CdRetryOutcome> TryCdFieldsRetryAsync(TestCase tc, string actualBatchSeqNo)
        {
            var outcome = new CdRetryOutcome();

            // CD項目を特定（正規化名が "CD" で始まるもの）
            // InputValuesの列挙順 = Excel列順 = Web sortNo順のインデックスに対応
            var cdEntries = new List<CdFieldEntry>();
            int idx = 0;
            foreach (var kv in tc.InputValues)
            {
                string normKey = BrowserController.NormalizeToHalfWidth(kv.Key).ToUpper();
                if (normKey.Length >= 2 && normKey.Substring(0, 2) == "CD")
                {
                    var entry = new CdFieldEntry();
                    entry.ExcelKey = kv.Key;
                    entry.NormName = BrowserController.NormalizeToHalfWidth(kv.Key);
                    entry.OriginalValue = kv.Value;
                    entry.ExcelIndex = idx;
                    cdEntries.Add(entry);
                }
                idx++;
            }

            if (cdEntries.Count == 0)
            {
                outcome.Description = "CD項目なし";
                return outcome;
            }

            var cdNames = new List<string>();
            foreach (var e in cdEntries) cdNames.Add(e.ExcelKey);
            Log(LogLevel.Info, string.Format("  CD項目: {0}件 ({1})",
                cdEntries.Count, string.Join(", ", cdNames)));

            // 各CD項目のフィールドIDをインデックスベースで事前取得
            foreach (var entry in cdEntries)
            {
                entry.FieldId = await _browser.GetFieldIdByIndexAsync(entry.ExcelIndex);
            }

            // 後ろのCDから試行する（後方CDが前方CDの計算元になっている可能性があるため）
            cdEntries.Reverse();

            Log(LogLevel.Info, string.Format("  試行順序(後方から): {0}",
                string.Join(" → ", cdEntries.ConvertAll(e => e.NormName))));

            // 確定済みの正しい値を蓄積
            var correctValues = new Dictionary<string, string>(tc.InputValues);
            var findings = new List<string>();

            // 各CD項目について、そのフィールド固有のエラーが消える値を探す（後方から）
            foreach (var entry in cdEntries)
            {
                bool found = false;

                Log(LogLevel.Info, string.Format("  {0} を 0-9 で試行中 (元の値: {1}, idx: {2}, id: {3})...",
                    entry.NormName, entry.OriginalValue, entry.ExcelIndex, entry.FieldId));

                for (int d = 0; d <= 9; d++)
                {
                    _cts.Token.ThrowIfCancellationRequested();

                    string digit = d.ToString();

                    // フィールドクリア → 再入力（リロード不要）
                    await _browser.ClearAllEntryFieldsAsync();
                    await Task.Delay(200, _cts.Token);

                    // 確定済みの値で埋め、このCD項目だけ変更
                    var trial = new Dictionary<string, string>(correctValues);
                    trial[entry.ExcelKey] = digit;

                    await _browser.FillEntryFieldsNormalizedAsync(trial);
                    await Task.Delay(500, _cts.Token);

                    await _browser.ClickConfirmNextAsync();
                    await Task.Delay(_config.DefaultWaitMs, _cts.Token);

                    // このCD項目固有のエラーをチェック
                    string fieldError = "";
                    if (!string.IsNullOrEmpty(entry.FieldId))
                    {
                        fieldError = await _browser.GetFieldValidationErrorAsync(entry.FieldId);
                    }

                    if (string.IsNullOrEmpty(fieldError))
                    {
                        // このCD項目のエラーが消えた → 正しい値
                        correctValues[entry.ExcelKey] = digit;
                        outcome.CorrectCdValues[entry.ExcelKey] = digit;
                        findings.Add(string.Format("{0}={1}", entry.NormName, digit));
                        found = true;
                        Log(LogLevel.Success, string.Format("    {0}={1} → エラー解消", entry.NormName, digit));
                        break;
                    }
                }

                if (!found)
                {
                    findings.Add(string.Format("{0}: 正しい値が見つからず(元値={1})", entry.NormName, entry.OriginalValue));
                    Log(LogLevel.Warn, string.Format("    {0} 正しい値が見つかりませんでした", entry.NormName));
                }
            }

            // 最終確認: 修正後の値で送信を試行
            Log(LogLevel.Info, "  修正後の値でまとめて送信を試行...");
            await _browser.ClearAllEntryFieldsAsync();
            await Task.Delay(200, _cts.Token);

            await _browser.FillEntryFieldsNormalizedAsync(correctValues);
            await Task.Delay(500, _cts.Token);

            await _browser.ClickConfirmNextAsync();
            await Task.Delay(_config.DefaultWaitMs, _cts.Token);

            var finalErrors = await _browser.GetValidationErrorsAsync();
            if (finalErrors.Count == 0)
            {
                outcome.FormSubmitted = true;
                outcome.Description = string.Join("; ", findings) + " → 送信成功";
                Log(LogLevel.Success, string.Format("  CDリトライ成功: {0}", outcome.Description));
            }
            else
            {
                outcome.Description = string.Join("; ", findings)
                    + string.Format(" → 送信失敗(残エラー: {0})", string.Join("; ", finalErrors));
                Log(LogLevel.Warn, string.Format("  CDリトライ後も残エラーあり: {0}件", finalErrors.Count));
            }

            return outcome;
        }

        // ================================================
        // CD正解値判明後のテストデータ書き換え
        // ================================================

        /// <summary>
        /// CD正解値が判明した後、残りのテストケースのInputValuesを書き換える
        /// 1) Category が「入力条件NG」または「CDのNGパターン」で、TargetItemがそのCDの場合
        ///    → そのCD値を「正しい値以外の任意の1桁」に置換
        /// 2) 各テストケースで、TargetItem 以外のCD → 正しい値に書き換え
        /// 3) 正常系のCD → すべて正しい値に書き換え
        /// </summary>
        private void RewriteTestCasesWithCorrectCd(
            List<TestCase> cases, int startIndex, Dictionary<string, string> correctCdValues)
        {
            if (correctCdValues.Count == 0) return;

            // 正解値をログ出力
            var correctLog = new List<string>();
            foreach (var kv in correctCdValues)
            {
                string normName = BrowserController.NormalizeToHalfWidth(kv.Key);
                correctLog.Add(string.Format("{0}={1}", normName, kv.Value));
            }
            Log(LogLevel.Info, string.Format(
                "=== CD正解値に基づきテストデータを書き換え (対象: ケース {0}～{1}) ===",
                startIndex + 1, cases.Count));
            Log(LogLevel.Info, string.Format("  CD正解値: {0}", string.Join(", ", correctLog)));

            int rewriteCount = 0;
            for (int j = startIndex; j < cases.Count; j++)
            {
                var tc = cases[j];
                var changes = new List<string>();

                // このテストケースの対象項目がCDかどうか判定
                string targetCdExcelKey = null;
                if (tc.NormalOrAbnormal == "異常系")
                {
                    string normTarget = BrowserController.NormalizeToHalfWidth(tc.TargetItem).ToUpper();
                    if (normTarget.Length >= 2 && normTarget.Substring(0, 2) == "CD")
                    {
                        // InputValues 内の対応するキーを探す
                        foreach (var key in tc.InputValues.Keys)
                        {
                            string normKey = BrowserController.NormalizeToHalfWidth(key).ToUpper();
                            if (normKey == normTarget)
                            {
                                targetCdExcelKey = key;
                                break;
                            }
                        }
                    }
                }

                // 各CD項目を書き換え
                foreach (var cdKv in correctCdValues)
                {
                    string cdKey = cdKv.Key;
                    string correctVal = cdKv.Value;

                    if (!tc.InputValues.ContainsKey(cdKey)) continue;
                    string oldVal = tc.InputValues[cdKey];

                    if (cdKey == targetCdExcelKey)
                    {
                        // このCDが異常系テストの対象 → 正しい値以外の数字に置換
                        bool isCdCategory = (tc.Category != null)
                            && (tc.Category.Contains("入力条件NG") || tc.Category.Contains("CD"));
                        if (isCdCategory)
                        {
                            string wrongVal = GetWrongDigit(correctVal);
                            tc.InputValues[cdKey] = wrongVal;
                            string normName = BrowserController.NormalizeToHalfWidth(cdKey);
                            changes.Add(string.Format("{0}: {1}→{2}(NG値)", normName, oldVal, wrongVal));
                        }
                        // CDカテゴリ以外の異常系は元値を維持
                    }
                    else
                    {
                        // 対象外のCD → 正しい値に書き換え
                        if (oldVal != correctVal)
                        {
                            tc.InputValues[cdKey] = correctVal;
                            string normName = BrowserController.NormalizeToHalfWidth(cdKey);
                            changes.Add(string.Format("{0}: {1}→{2}(正解値)", normName, oldVal, correctVal));
                        }
                    }
                }

                if (changes.Count > 0)
                {
                    rewriteCount++;
                    string note = string.Join(", ", changes);
                    _cdRewriteNotes[tc.TestCaseNo] = note;
                    Log(LogLevel.Info, string.Format("  [{0}] {1} ({2}): {3}",
                        j + 1, tc.TestCaseNo, tc.NormalOrAbnormal, note));
                }
            }

            Log(LogLevel.Info, string.Format("=== テストデータ書き換え完了: {0}/{1}ケース変更 ===",
                rewriteCount, cases.Count - startIndex));
        }

        /// <summary>
        /// フィールド別エラーを "エラーメッセージ(#1, #3); 別のエラー(#5)" 形式にフォーマット
        /// 同一メッセージが複数フィールドにある場合はフィールド番号をまとめる
        /// </summary>
        private static string FormatFieldErrors(
            List<BrowserController.FieldError> fieldErrors,
            List<string> fallbackErrors)
        {
            if (fieldErrors.Count > 0)
            {
                // 同一エラーメッセージをグループ化（出現順を保持）
                var msgToIndices = new Dictionary<string, List<int>>();
                var msgOrder = new List<string>();

                foreach (var fe in fieldErrors)
                {
                    string msg = fe.ErrorMessage;
                    if (!msgToIndices.ContainsKey(msg))
                    {
                        msgToIndices[msg] = new List<int>();
                        msgOrder.Add(msg);
                    }
                    msgToIndices[msg].Add(fe.Index + 1); // 1始まり
                }

                var parts = new List<string>();
                foreach (string msg in msgOrder)
                {
                    var indices = msgToIndices[msg];
                    var idxParts = new List<string>();
                    foreach (int idx in indices)
                    {
                        idxParts.Add("#" + idx.ToString());
                    }
                    parts.Add(string.Format("{0}({1})", msg, string.Join(", ", idxParts)));
                }
                return string.Join("; ", parts);
            }
            else if (fallbackErrors.Count > 0)
            {
                return string.Join("; ", fallbackErrors);
            }
            else
            {
                return "エラーなし";
            }
        }

        /// <summary>
        /// 正しい値以外の1桁の数字を返す
        /// </summary>
        private static string GetWrongDigit(string correctDigit)
        {
            // 正解値+1 (mod 10) を不正解値とする
            int correct;
            if (!int.TryParse(correctDigit, out correct)) correct = 0;
            int wrong = (correct + 1) % 10;
            return wrong.ToString();
        }

        /// <summary>
        /// テスト結果をSQLiteデータベースに保存（_dbがnullの場合は何もしない）
        /// </summary>
        private void SaveResultToDb(TestCase tc, string sheetName, string actualBatchSeqNo,
            string actualResult, bool isPass, string errorDetail, string cdRetryResult,
            DateTime startTime, TimeSpan duration)
        {
            if (_db == null) return;

            try
            {
                // 入力値をJSON文字列に変換
                string inputJson = JsonConvert.SerializeObject(tc.InputValues);

                // CD書き換え備考を取得
                string cdNote = "";
                if (_cdRewriteNotes.ContainsKey(tc.TestCaseNo))
                {
                    cdNote = _cdRewriteNotes[tc.TestCaseNo];
                }

                var rec = new TestResultRecord();
                rec.Organization = _organization;
                rec.TestCaseNo = tc.TestCaseNo;
                rec.SheetName = sheetName;
                rec.FormName = tc.FormName;
                rec.PaymentDate = tc.PaymentDate;
                rec.BatchSeqNoExcel = tc.BatchSeqNo;
                rec.BatchSeqNoActual = actualBatchSeqNo;
                rec.Category = tc.Category;
                rec.NormalOrAbnormal = tc.NormalOrAbnormal;
                rec.TargetNo = tc.TargetNo;
                rec.TargetItem = tc.TargetItem;
                rec.CheckContent = tc.CheckContent;
                rec.InputValues = inputJson;
                rec.ExpectedResult = tc.ExpectedResult;
                rec.ActualResult = actualResult;
                rec.IsPass = isPass;
                rec.ErrorDetail = errorDetail;
                rec.CdRetryResult = cdRetryResult;
                rec.CdRewriteNote = cdNote;
                rec.ExecutedAt = startTime;
                rec.Duration = duration;

                _db.InsertResult(_currentRunId, rec);
            }
            catch (Exception ex)
            {
                Log(LogLevel.Warn, string.Format("DB保存エラー: {0}", ex.Message));
            }
        }

        // ================================================
        // ヘルパー
        // ================================================

        private async Task ClickFirstAvailableButton(string buttonType)
        {
            string[] formTypes = new[] { "日報", "合計票", "パンチ帳票", "OCR帳票" };
            foreach (var ft in formTypes)
            {
                await _browser.ClickDashboardButtonAsync(ft, buttonType);
                await Task.Delay(1000, _cts.Token);
                string url = _browser.GetCurrentUrl();
                if (url.Contains("/tp/entry/") || url.Contains("/tp/verify/"))
                {
                    return;
                }
            }
        }

        /// <summary>
        /// 帳票名が一致するか判定する
        /// WEB帳票名は "ID _帳票名本体" 形式。" _" (半角スペース+アンダーバー) 以降の本体部分と Excel帳票名が完全一致すればOK。
        /// Excel側にも "ID _" が付いている場合は本体同士で比較する。
        /// </summary>
        private static bool IsFormNameMatch(string excelFormName, string webFormName)
        {
            if (string.IsNullOrEmpty(excelFormName)) return true; // 帳票名指定なしなら常にOK
            if (string.IsNullOrEmpty(webFormName)) return false;

            // 全角→半角正規化
            string normExcel = BrowserController.NormalizeToHalfWidth(excelFormName).Trim();
            string normWeb = BrowserController.NormalizeToHalfWidth(webFormName).Trim();

            // " _" (半角スペース+アンダーバー) で区切って本体部分を取得
            string excelBody = ExtractFormBody(normExcel);
            string webBody = ExtractFormBody(normWeb);

            // 本体同士で完全一致
            return string.Equals(excelBody, webBody, System.StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// "数字 _帳票名本体" から本体部分を取り出す。セパレータがなければそのまま返す。
        /// </summary>
        private static string ExtractFormBody(string normalized)
        {
            if (string.IsNullOrEmpty(normalized)) return "";
            // " _" (半角スペース + アンダーバー) で分割
            int idx = normalized.IndexOf(" _");
            if (idx >= 0)
            {
                // セパレータ前が数字のみであることを確認
                string prefix = normalized.Substring(0, idx).Trim();
                bool allDigits = true;
                for (int i = 0; i < prefix.Length; i++)
                {
                    if (!char.IsDigit(prefix[i])) { allDigits = false; break; }
                }
                if (allDigits && prefix.Length > 0)
                {
                    return normalized.Substring(idx + 2).Trim();
                }
            }
            return normalized;
        }

        private bool CompareValidationResult(string expected, string actual, string normalOrAbnormal)
        {
            if (normalOrAbnormal == "正常系")
            {
                // 正常系: エラーが出ていなければPass（期待文言に関わらず）
                if (string.IsNullOrEmpty(actual)) return true;
                if (actual.Contains("エラーなし")) return true;
                return false;
            }
            if (string.IsNullOrEmpty(expected)) return true;
            else
            {
                // 異常系: 期待結果のエラーメッセージが実際に含まれるか
                string expectedMsg = expected.Replace("エラー: ", "").Replace("エラー:", "").Trim();
                return actual.Contains(expectedMsg);
            }
        }

        private bool CompareProofResult(string expected, string errorList, string errorCount)
        {
            if (string.IsNullOrEmpty(expected)) return true;

            if (expected.Contains("エラーなし"))
            {
                return errorCount == "0";
            }
            // 期待するエラー内容がエラーリストに含まれるか
            return errorList.Contains(expected.Replace("エラー: ", "").Trim());
        }

        private TestResult CreateResult(TestCase tc, string sheetName, string actual, bool isPass, DateTime start)
        {
            var r = new TestResult();
            r.TestCaseNo = tc.TestCaseNo;
            r.SheetName = sheetName;
            r.Category = tc.Category;
            r.NormalOrAbnormal = tc.NormalOrAbnormal;
            r.ExpectedResult = tc.ExpectedResult;
            r.ActualResult = actual;
            r.IsPass = isPass;
            r.ExecutedAt = start;
            r.Duration = DateTime.Now - start;
            return r;
        }

        private void AddResult(TestResult result)
        {
            _results.Add(result);
            if (OnResult != null) OnResult(result);
        }

        private void Log(LogLevel level, string message)
        {
            if (OnLog != null) OnLog(level, message);
        }

        private void RaiseProgress(int current, int total)
        {
            if (OnProgress != null) OnProgress(current, total);
        }
    }
}
