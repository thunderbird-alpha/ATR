using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using AutoTestRunner.Models;
using AutoTestRunner.Services;
using Newtonsoft.Json;

namespace AutoTestRunner
{
    // ============================================================================
    // 【プログラム全体仕様】
    //
    // ■ 概要
    //   税公金AI-OCRサービスのWebシステムに対して、バリデーションテスト・
    //   プルーフテスト・エントリーテストを自動実行するWinFormsアプリケーション。
    //   WebView2を内蔵し、ブラウザ操作を自動化する。
    //
    // ■ 技術制約
    //   ・.NET Framework 4.8.1 / C# 5 (LangVersion=5)
    //   ・文字列補間 $"" は使用不可 → string.Format() を使う
    //   ・null条件演算子 ?. は使用不可
    //   ・catch ブロック内で await は使用不可 → フラグで制御する
    //
    // ■ UI仕様
    //   【接続設定グループ (grpSettings)】
    //     - URL / ログインID / パスワード / テストデータ(Excel)パス
    //   【テスト実行グループ (grpExec)】
    //     - ログインボタン → 帳票判定SV確認 → テスト実行 → 中断 → レポート出力
    //     - 団体選択プルダウン: ログイン後にWebページから取得した団体一覧を表示
    //     - テストシートプルダウン: "(すべてのシート)" + 各シート名
    //     - プログレスバー / ステータスラベル
    //   【右側: WebView2 (webView)】 → 自動操作対象のブラウザ
    //   【左下: DataGridView (dgvResults)】 → テスト結果のリアルタイム表示
    //   【左最下: RichTextBox (txtLog)】 → ログ出力
    //
    // ■ UI無効化ルール
    //   ・実行中(ログイン/テスト/帳票判定/レポート出力)はすべてのボタン・
    //     プルダウン・テキストボックスを無効化し、中断ボタンのみ有効にする
    //   ・中断ボタンはログイン中・テスト中・帳票判定中のすべてで機能する
    //
    // ■ SOCKSプロキシ
    //   ・UIには表示しない（設定ファイルには保持）
    //   ・Environment.MachineName が "tsr-new" の場合のみ自動で有効化
    //
    // ■ 操作フロー
    //   1. テストデータExcelファイルを選択
    //   2. ログインボタン → Webにログイン → 団体選択ページから団体一覧取得
    //   3. (必要に応じて) 帳票判定SV確認ボタン → 帳票を確定処理
    //   4. テスト実行ボタン →
    //      a. 団体名を確定し、入力仕様書(Specs/*.xlsm)を読み込む
    //      b. Excelテストデータを再読み込み（選択中のシートは保持）
    //      c. 既存テスト結果の重複チェック(リセット/維持/キャンセル)
    //      d. シートごとに: 団体選択→ダッシュボード→エントリーボタン→テスト実行
    //   5. レポート出力ボタン → DBからExcelレポート生成
    //
    // ■ エントリーボタンの押し分け
    //   ・入力仕様書（外部設計書）の「入力物一覧」シートから帳票名→帳票種類を判定
    //   ・帳票種類マスタ名に応じてダッシュボードのボタンを押し分ける:
    //     合計票 → 合計票エントリー(idx=1)
    //     収納日報 → 日報エントリー(idx=0)
    //     パンチ済通 → パンチ済通エントリー(idx=2)
    //     OCR済通 → OCR済通エントリー(idx=3)
    //   ・入力仕様書が見つからない場合はOCR→パンチの順で自動試行
    //
    // ■ アイコン
    //   ・app.ico (緑の再生ボタン、透明背景)
    //   ・フォームアイコン + アプリケーションアイコン(EXE)
    // ============================================================================
    public partial class MainForm : Form
    {
        private AppConfig _config;
        private BrowserController _browser;
        private TestEngine _engine;
        private ExcelReader _excelReader;
        private InputSpecReader _inputSpec;
        private List<string> _sheetNames;
        private List<BrowserController.OrganizationInfo> _orgList;
        private System.Threading.CancellationTokenSource _svCts;
        private System.Threading.CancellationTokenSource _entryCts;
        private System.Threading.CancellationTokenSource _loginCts;
        private TestResultDatabase _testDb;
        private System.Windows.Forms.Button _btnBrowseResults;
        private System.Windows.Forms.Button _btnBulkChangeDate;
        private System.Windows.Forms.Button _btnSelectSheets;
        private System.Windows.Forms.Button _btnImport;
        // ユーザーが複数選択したシート (空のとき = cmbSheet に従う)
        private List<string> _selectedSheets = new List<string>();
        // シート名 → 公金日 の上書き(セッション内)
        private Dictionary<string, string> _paymentDateOverrides = new Dictionary<string, string>(StringComparer.Ordinal);
        private bool _loggedIn = false;
        private bool _operationRunning = false;
        private System.Windows.Forms.ComboBox _cmbUserAccount;
        private System.Windows.Forms.Button _btnManageAccounts;

        public MainForm()
        {
            InitializeComponent();
            this.Load += MainForm_Load;
            this.Shown += MainForm_Shown;
        }

        // ================================================
        // 初期化
        // ================================================

        private void MainForm_Shown(object sender, EventArgs e)
        {
            // 最大化
            this.WindowState = System.Windows.Forms.FormWindowState.Maximized;
        }

        private async void MainForm_Load(object sender, EventArgs e)
        {
            // 未処理例外をログ出力 (プロセス即死の代わりに原因を把握できるようにする)
            try
            {
                System.Windows.Forms.Application.ThreadException += (s, te) =>
                {
                    try { AppendLog(LogLevel.Error, "UIスレッド例外: " + te.Exception); } catch { }
                };
                AppDomain.CurrentDomain.UnhandledException += (s, ue) =>
                {
                    try { AppendLog(LogLevel.Error, "未処理例外: " + ue.ExceptionObject); } catch { }
                };
                System.Threading.Tasks.TaskScheduler.UnobservedTaskException += (s, ue) =>
                {
                    try { AppendLog(LogLevel.Error, "未観測タスク例外: " + ue.Exception); ue.SetObserved(); } catch { }
                };
            }
            catch { }

            LoadConfig();
            BindConfigToUI();

            // ログイン前は帳票判定・テスト実行を無効化
            btnSvConfirm.Enabled = false;
            btnRunSheet.Enabled = false;
            _browser = new BrowserController(webView, _config.DefaultWaitMs);
            _browser.Logger = (msg) => AppendLog(LogLevel.Info, msg);
            // ID・帳票名が完全一致する重複候補がある場合はダイアログで選択させる
            _browser.DuplicateFormResolver = (text, count) => ResolveDuplicateFormType(text, count);
            _currentSvSheetName = "";
            _currentSvPaymentDate = "";

            // 「結果照会」ボタンを動的追加 (btnExport の右側に配置)
            // DB が初期化されるまで非活性
            try
            {
                _btnBrowseResults = new System.Windows.Forms.Button();
                _btnBrowseResults.Text = "結果照会";
                _btnBrowseResults.Width = btnSvConfirm.Width;
                _btnBrowseResults.Height = btnSvConfirm.Height;
                _btnBrowseResults.Top = btnSvConfirm.Bottom + 6;
                _btnBrowseResults.Left = btnSvConfirm.Left;
                int shift = _btnBrowseResults.Height + 6;
                grpExec.Height += shift;
                progressBar.Top += shift;
                lblStatus.Top += shift;
                _btnBrowseResults.Parent = btnSvConfirm.Parent;
                _btnBrowseResults.Enabled = false;

                // 「シート公金日一括変更」ボタン
                _btnBulkChangeDate = new System.Windows.Forms.Button();
                _btnBulkChangeDate.Text = "シート公金日一括変更";
                _btnBulkChangeDate.Width = _btnBrowseResults.Width + 40;
                _btnBulkChangeDate.Height = _btnBrowseResults.Height;
                _btnBulkChangeDate.Top = _btnBrowseResults.Bottom + 6;
                _btnBulkChangeDate.Left = _btnBrowseResults.Left;
                grpExec.Height += _btnBulkChangeDate.Height + 6;
                progressBar.Top += _btnBulkChangeDate.Height + 6;
                lblStatus.Top += _btnBulkChangeDate.Height + 6;
                _btnBulkChangeDate.Parent = btnSvConfirm.Parent;
                _btnBulkChangeDate.Click += (s, ev) => ShowBulkChangeDateDialog();
                _btnBulkChangeDate.Enabled = false;

                // 「シート選択...」ボタン (複数シート選択用)
                // テストデータパスの「参照...」ボタンと同じ配置 (Top+Right アンカー、幅70)
                _btnSelectSheets = new System.Windows.Forms.Button();
                _btnSelectSheets.Text = "選択...";
                _btnSelectSheets.Width = 70;
                _btnSelectSheets.Height = cmbSheet.Height + 2;
                _btnSelectSheets.Top = cmbSheet.Top - 1;
                _btnSelectSheets.Anchor = AnchorStyles.Top | AnchorStyles.Right;
                _btnSelectSheets.Parent = cmbSheet.Parent;
                // cmbSheet を縮めて右側にボタン分のスペースを空ける
                cmbSheet.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
                cmbSheet.Width = cmbSheet.Width - (_btnSelectSheets.Width + 10);
                _btnSelectSheets.Left = cmbSheet.Right + 4;
                _btnSelectSheets.Click += (s, ev) => ShowSelectSheetsDialog();
                _btnBrowseResults.Click += (s, ev) =>
                {
                    if (_testDb == null) return;
                    string initOrg = _config != null ? _config.TargetOrganization : null;
                    string initSheet = null;
                    try
                    {
                        if (cmbSheet != null && cmbSheet.SelectedIndex > 0)
                            initSheet = cmbSheet.SelectedItem as string;
                    }
                    catch { }
                    using (var f = new ResultsBrowserForm(_testDb, _excelReader, _engine, this, initOrg, initSheet))
                    {
                        f.ShowDialog(this);
                        if (f.PendingRerunId.HasValue)
                        {
                            var _ignore = HandleRerunSingleAsync(f.PendingRerunId.Value);
                        }
                        else if (f.PendingRerunIds != null && f.PendingRerunIds.Count > 0)
                        {
                            var ids = f.PendingRerunIds;
                            var _ignore2 = HandleRerunBatchAsync(ids);
                        }
                    }
                };
            }
            catch { }
            // 「取り込み」ボタン (Excelテストデータ→DB取り込み)
            try
            {
                _btnImport = new System.Windows.Forms.Button();
                _btnImport.Text = "取り込み";
                _btnImport.Width = 80;
                _btnImport.Height = btnBrowseExcel.Height;
                _btnImport.Top = btnBrowseExcel.Top;
                _btnImport.Anchor = AnchorStyles.Top | AnchorStyles.Right;
                _btnImport.Parent = btnBrowseExcel.Parent;
                // btnBrowseExcel と txtExcelPath の幅を調整して取り込みボタン分のスペースを確保
                txtExcelPath.Width = txtExcelPath.Width - (_btnImport.Width + 4);
                btnBrowseExcel.Left = txtExcelPath.Right + 4;
                _btnImport.Left = btnBrowseExcel.Right + 4;
                _btnImport.Click += (s, ev) => DoImportTestData();
            }
            catch { }

            // SOCKSプロキシ: コンピュータ名が "tsr-new" の場合のみ有効
            bool useSocks = string.Equals(
                Environment.MachineName, "tsr-new",
                StringComparison.OrdinalIgnoreCase);
            string host = _config.SocksProxyHost;
            int port = _config.SocksProxyPort;

            try
            {
                await _browser.InitializeAsync(useSocks, host, port);
                AppendLog(LogLevel.Success, "WebView2 初期化完了");
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("WebView2 初期化失敗: {0}", ex.Message));
            }

            // テストデータ読み込み
            LoadTestSheets();

            // DB を早期初期化し、キャッシュ済み団体一覧を復元（ログイン前でも結果照会可能にする）
            InitializeDatabaseEarly();

            // 自動ログイン
            AutoLoginAsync();
        }

        private void LoadConfig()
        {
            string configPath = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");

            if (File.Exists(configPath))
            {
                string json = File.ReadAllText(configPath);
                _config = JsonConvert.DeserializeObject<AppConfig>(json);
                AppendLog(LogLevel.Info, "設定ファイルを読み込みました");
            }
            else
            {
                _config = new AppConfig();
                AppendLog(LogLevel.Warn, "設定ファイルが見つかりません。デフォルト設定を使用します");
            }
        }

        private void BindConfigToUI()
        {
            txtUrl.Text = _config.LoginUrl;
            txtLoginId.Text = _config.LoginId;
            txtPassword.Text = _config.Password;
            txtExcelPath.Text = _config.TestDataExcelPath;
            EnsureUserAccountControls();
            ReloadUserAccountCombo();
        }

        /// <summary>
        /// ログインアカウント切替用のコンボボックスと管理ボタンを動的に生成
        /// </summary>
        private void EnsureUserAccountControls()
        {
            if (_cmbUserAccount != null) return;
            try
            {
                _cmbUserAccount = new System.Windows.Forms.ComboBox();
                _cmbUserAccount.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
                // txtExcelPath と同じく Top|Left|Right アンカーで横幅を相対に
                _cmbUserAccount.Anchor = System.Windows.Forms.AnchorStyles.Top
                    | System.Windows.Forms.AnchorStyles.Left
                    | System.Windows.Forms.AnchorStyles.Right;
                _cmbUserAccount.Width = txtExcelPath.Width;

                // ログインID/パスワードを下にずらして上部にスペースを確保
                int rowH = 35;
                txtLoginId.Top += rowH;
                lblLoginId.Top += rowH;
                txtPassword.Top += rowH;
                lblPassword.Top += rowH;
                lblExcelPath.Top += rowH;
                txtExcelPath.Top += rowH;
                btnBrowseExcel.Top += rowH;
                if (grpSettings != null) grpSettings.Height += rowH;

                _cmbUserAccount.Top = txtUrl.Bottom + 8;
                _cmbUserAccount.Left = txtLoginId.Left;
                _cmbUserAccount.Parent = txtLoginId.Parent;
                _cmbUserAccount.SelectedIndexChanged += (s, ev) => ApplySelectedAccount();

                _btnManageAccounts = new System.Windows.Forms.Button();
                _btnManageAccounts.Text = "管理";
                _btnManageAccounts.Width = btnBrowseExcel.Width;
                _btnManageAccounts.Height = btnBrowseExcel.Height;
                _btnManageAccounts.Top = _cmbUserAccount.Top - 2;
                _btnManageAccounts.Left = btnBrowseExcel.Left;
                _btnManageAccounts.Anchor = System.Windows.Forms.AnchorStyles.Top
                    | System.Windows.Forms.AnchorStyles.Right;
                _btnManageAccounts.Parent = txtLoginId.Parent;
                _btnManageAccounts.Click += (s, ev) => OpenAccountManager();
            }
            catch { }
        }

        private void ReloadUserAccountCombo()
        {
            if (_cmbUserAccount == null) return;
            _cmbUserAccount.Items.Clear();
            _cmbUserAccount.Items.Add("(直接入力)");
            if (_config.UserAccounts != null)
            {
                foreach (var a in _config.UserAccounts) _cmbUserAccount.Items.Add(a);
            }
            // 前回選択を復元
            int sel = 0;
            if (!string.IsNullOrEmpty(_config.SelectedUserAccountLabel) && _config.UserAccounts != null)
            {
                for (int i = 0; i < _config.UserAccounts.Count; i++)
                {
                    if (_config.UserAccounts[i].Label == _config.SelectedUserAccountLabel)
                    {
                        sel = i + 1; break;
                    }
                }
            }
            _cmbUserAccount.SelectedIndex = sel;
        }

        private void ApplySelectedAccount()
        {
            if (_cmbUserAccount == null) return;
            var item = _cmbUserAccount.SelectedItem as Models.UserAccount;
            if (item == null)
            {
                _config.SelectedUserAccountLabel = "";
                return;
            }
            txtLoginId.Text = item.LoginId ?? "";
            txtPassword.Text = item.Password ?? "";
            _config.SelectedUserAccountLabel = item.Label ?? "";
            try { SaveConfigFromUI(); } catch { }
        }

        private void OpenAccountManager()
        {
            try
            {
                using (var dlg = new UserAccountsDialog(_config.UserAccounts))
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK && dlg.Result != null)
                    {
                        _config.UserAccounts = dlg.Result;
                        SaveConfigFromUI();
                        ReloadUserAccountCombo();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("アカウント管理エラー: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CmbOrganization_SelectedIndexChanged(object sender, EventArgs e)
        {
            try { SaveConfigFromUI(); } catch { }
            try { LoadSelectedSheetsFromDb(); } catch { }
        }

        /// <summary>
        /// DB から現在の団体のシート選択を読み込んで _selectedSheets に反映する
        /// </summary>
        private void LoadSelectedSheetsFromDb()
        {
            _selectedSheets.Clear();
            if (_testDb == null || cmbOrganization == null || cmbOrganization.SelectedIndex < 0) return;
            string org = cmbOrganization.SelectedItem as string ?? "";
            try
            {
                var saved = _testDb.LoadSelectedSheets(org);
                if (saved != null && _sheetNames != null)
                {
                    // Excel に存在するシートだけ復元 (存在しないシートは無視)
                    foreach (var s in saved)
                    {
                        if (_sheetNames.Contains(s)) _selectedSheets.Add(s);
                    }
                }
            }
            catch { }
            UpdateSheetSelectionSummary();
        }

        /// <summary>
        /// cmbSheet に選択中のサマリを反映する
        /// </summary>
        private void UpdateSheetSelectionSummary()
        {
            if (cmbSheet == null) return;
            string firstItem = (cmbSheet.Items.Count > 0) ? cmbSheet.Items[0] as string : null;
            if (_selectedSheets != null && _selectedSheets.Count > 0)
            {
                string summary = string.Format("(選択中: {0}件)", _selectedSheets.Count);
                if (firstItem != null && (firstItem.StartsWith("(選択中:") || firstItem == "(すべてのシート)"))
                {
                    cmbSheet.Items[0] = summary;
                }
                else
                {
                    cmbSheet.Items.Insert(0, summary);
                }
                cmbSheet.SelectedIndex = 0;
            }
            else
            {
                if (firstItem != null && firstItem.StartsWith("(選択中:"))
                {
                    cmbSheet.Items[0] = "(すべてのシート)";
                }
            }
        }

        /// <summary>
        /// 複数シート選択ダイアログを表示する
        /// シート名と公金日を表形式で表示し、チェックボックスで選択。
        /// OK 時は _selectedSheets に反映し、DB に保存する。
        /// </summary>
        private void ShowSelectSheetsDialog()
        {
            if (_sheetNames == null || _sheetNames.Count == 0)
            {
                MessageBox.Show(this, "テストデータが読み込まれていません。", "シート選択",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var dlg = new System.Windows.Forms.Form())
            {
                dlg.Text = "テストシート選択";
                dlg.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable;
                dlg.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
                dlg.MinimizeBox = false; dlg.MaximizeBox = true;
                dlg.Width = 600; dlg.Height = 520;

                var grid = new DataGridView();
                grid.Left = 12; grid.Top = 12;
                grid.Width = dlg.ClientSize.Width - 24;
                grid.Height = dlg.ClientSize.Height - 90;
                grid.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
                grid.AllowUserToAddRows = false;
                grid.AllowUserToDeleteRows = false;
                grid.AllowUserToResizeRows = false;
                grid.RowHeadersVisible = false;
                grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
                grid.MultiSelect = false;
                grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                var colChk = new DataGridViewCheckBoxColumn();
                colChk.HeaderText = "選択"; colChk.Name = "colChk";
                colChk.FillWeight = 10;
                grid.Columns.Add(colChk);
                var colSheet = new DataGridViewTextBoxColumn();
                colSheet.HeaderText = "シート名"; colSheet.Name = "colSheet";
                colSheet.ReadOnly = true; colSheet.FillWeight = 55;
                grid.Columns.Add(colSheet);
                var colPay = new DataGridViewTextBoxColumn();
                colPay.HeaderText = "公金日"; colPay.Name = "colPay";
                colPay.ReadOnly = true; colPay.FillWeight = 35;
                grid.Columns.Add(colPay);

                // データ投入 (公金日はDBから取得: オーバーライド優先 → imported_test_cases)
                string currentOrg = "";
                if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                    && cmbOrganization.SelectedItem != null)
                    currentOrg = cmbOrganization.SelectedItem.ToString();

                foreach (var sn in _sheetNames)
                {
                    string pay = "";
                    try
                    {
                        if (_testDb != null && !string.IsNullOrEmpty(currentOrg))
                        {
                            pay = _testDb.GetPaymentDateForSheet(currentOrg, sn);
                        }
                        // DBにない場合はメモリ内オーバーライドをフォールバック
                        if (string.IsNullOrEmpty(pay) && _paymentDateOverrides != null
                            && _paymentDateOverrides.ContainsKey(sn))
                        {
                            pay = _paymentDateOverrides[sn];
                        }
                    }
                    catch { }
                    bool isChecked = _selectedSheets != null && _selectedSheets.Contains(sn);
                    int idx = grid.Rows.Add(isChecked, sn, pay);
                }

                // すべて選択 / すべて解除
                var btnAll = new System.Windows.Forms.Button();
                btnAll.Text = "すべて選択";
                btnAll.Width = 100; btnAll.Height = 28;
                btnAll.Top = grid.Bottom + 8; btnAll.Left = 12;
                btnAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
                btnAll.Click += (s, ev) =>
                {
                    foreach (DataGridViewRow r in grid.Rows) r.Cells["colChk"].Value = true;
                };

                var btnNone = new System.Windows.Forms.Button();
                btnNone.Text = "すべて解除";
                btnNone.Width = 100; btnNone.Height = 28;
                btnNone.Top = grid.Bottom + 8; btnNone.Left = btnAll.Right + 8;
                btnNone.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
                btnNone.Click += (s, ev) =>
                {
                    foreach (DataGridViewRow r in grid.Rows) r.Cells["colChk"].Value = false;
                };

                var btnOk = new System.Windows.Forms.Button();
                btnOk.Text = "OK"; btnOk.DialogResult = DialogResult.OK;
                btnOk.Width = 90; btnOk.Height = 28;
                btnOk.Top = grid.Bottom + 8; btnOk.Left = dlg.ClientSize.Width - 200;
                btnOk.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
                var btnCancel = new System.Windows.Forms.Button();
                btnCancel.Text = "キャンセル"; btnCancel.DialogResult = DialogResult.Cancel;
                btnCancel.Width = 90; btnCancel.Height = 28;
                btnCancel.Top = grid.Bottom + 8; btnCancel.Left = dlg.ClientSize.Width - 100;
                btnCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;

                dlg.Controls.Add(grid);
                dlg.Controls.Add(btnAll);
                dlg.Controls.Add(btnNone);
                dlg.Controls.Add(btnOk);
                dlg.Controls.Add(btnCancel);
                dlg.AcceptButton = btnOk;
                dlg.CancelButton = btnCancel;

                // チェック列の編集コミットを即時反映
                grid.CurrentCellDirtyStateChanged += (s, ev) =>
                {
                    if (grid.IsCurrentCellDirty && grid.CurrentCell is DataGridViewCheckBoxCell)
                    {
                        grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
                    }
                };

                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                _selectedSheets.Clear();
                foreach (DataGridViewRow r in grid.Rows)
                {
                    bool chk = false;
                    try { chk = Convert.ToBoolean(r.Cells["colChk"].Value); } catch { chk = false; }
                    if (chk)
                    {
                        string sn = r.Cells["colSheet"].Value as string;
                        if (!string.IsNullOrEmpty(sn)) _selectedSheets.Add(sn);
                    }
                }

                // DB 保存 (団体別)
                try
                {
                    string org = (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0)
                        ? cmbOrganization.SelectedItem as string ?? "" : "";
                    if (_testDb != null) _testDb.SaveSelectedSheets(org, _selectedSheets);
                }
                catch (Exception ex)
                {
                    AppendLog(LogLevel.Warn, string.Format("シート選択の保存に失敗: {0}", ex.Message));
                }

                UpdateSheetSelectionSummary();
                AppendLog(LogLevel.Info,
                    string.Format("テストシート選択: {0}件", _selectedSheets.Count));
            }
        }

        private void SaveConfigFromUI()
        {
            _config.LoginUrl = txtUrl.Text.Trim();
            _config.LoginId = txtLoginId.Text.Trim();
            _config.Password = txtPassword.Text;
            // 団体プルダウンの現在選択を記憶（次回起動時に復元するため）
            if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                && cmbOrganization.SelectedItem != null)
            {
                _config.TargetOrganization = cmbOrganization.SelectedItem.ToString();
            }

            string configPath = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");
            string json = JsonConvert.SerializeObject(_config, Formatting.Indented);
            File.WriteAllText(configPath, json);
        }

        private void LoadTestSheets()
        {
            try
            {
                // UIのテキストボックスにパスがあればそちらを優先
                string excelPath = txtExcelPath.Text.Trim();
                if (string.IsNullOrEmpty(excelPath))
                {
                    excelPath = _config.TestDataExcelPath;
                }
                if (!Path.IsPathRooted(excelPath))
                {
                    excelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, excelPath);
                }

                if (!File.Exists(excelPath))
                {
                    AppendLog(LogLevel.Warn, string.Format("テストデータファイルが見つかりません: {0}", excelPath));
                    return;
                }

                _excelReader = new ExcelReader(excelPath);
                _sheetNames = _excelReader.GetTestSheetNames();

                cmbSheet.Items.Clear();
                cmbSheet.Items.Add("(すべてのシート)");
                foreach (var name in _sheetNames)
                {
                    cmbSheet.Items.Add(name);
                }

                if (cmbSheet.Items.Count > 0)
                {
                    cmbSheet.SelectedIndex = 0;
                }

                AppendLog(LogLevel.Info, string.Format("テストシート {0}件 を読み込みました", _sheetNames.Count));
                try { LoadSelectedSheetsFromDb(); } catch { }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("テストデータ読み込みエラー: {0}", ex.Message));
            }
        }

        /// <summary>
        /// 起動時にDBを早期初期化し、キャッシュ済みの団体一覧をプルダウンに復元する。
        /// これによりログイン前でも結果照会が可能になる。
        /// </summary>
        private void InitializeDatabaseEarly()
        {
            if (_testDb != null) return;
            try
            {
                string dbDir = Path.Combine(
                    AppDomain.CurrentDomain.BaseDirectory, "TestResults");
                if (!Directory.Exists(dbDir))
                {
                    Directory.CreateDirectory(dbDir);
                }
                string dbPath = Path.Combine(dbDir, "test_results.db");
                _testDb = new TestResultDatabase(dbPath);
                AppendLog(LogLevel.Info, string.Format("テスト結果DB: {0}", dbPath));

                // 結果照会ボタンを有効化
                if (_btnBrowseResults != null) _btnBrowseResults.Enabled = true;

                // キャッシュ済みの団体一覧を復元
                var cachedOrgs = _testDb.GetCachedOrganizations();
                if (cachedOrgs != null && cachedOrgs.Count > 0)
                {
                    cmbOrganization.Items.Clear();
                    foreach (var name in cachedOrgs)
                    {
                        cmbOrganization.Items.Add(name);
                    }

                    // 前回選択した団体を復元
                    int selectedIdx = 0;
                    if (!string.IsNullOrEmpty(_config.TargetOrganization))
                    {
                        int exact = cachedOrgs.FindIndex(n => n == _config.TargetOrganization);
                        if (exact >= 0)
                        {
                            selectedIdx = exact;
                        }
                        else
                        {
                            int partial = cachedOrgs.FindIndex(n => n.Contains(_config.TargetOrganization));
                            if (partial >= 0) selectedIdx = partial;
                        }
                    }
                    cmbOrganization.SelectedIndex = selectedIdx;
                    cmbOrganization.Enabled = true;
                    cmbOrganization.SelectedIndexChanged -= CmbOrganization_SelectedIndexChanged;
                    cmbOrganization.SelectedIndexChanged += CmbOrganization_SelectedIndexChanged;

                    AppendLog(LogLevel.Info,
                        string.Format("キャッシュ済み団体一覧 {0}件 を復元しました", cachedOrgs.Count));
                }

                // DB 準備完了後、シート選択を復元
                try { LoadSelectedSheetsFromDb(); } catch { }

                // 公金日オーバーライドをDBから復元
                try
                {
                    string restoreOrg = "";
                    if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                        && cmbOrganization.SelectedItem != null)
                        restoreOrg = cmbOrganization.SelectedItem.ToString();
                    if (!string.IsNullOrEmpty(restoreOrg))
                    {
                        var overrides = _testDb.LoadPaymentDateOverrides(restoreOrg);
                        if (overrides != null && overrides.Count > 0)
                        {
                            foreach (var kv in overrides) _paymentDateOverrides[kv.Key] = kv.Value;
                        }
                    }
                }
                catch { }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Warn, string.Format("DB早期初期化エラー: {0}", ex.Message));
            }
        }

        // ================================================
        // 自動ログイン
        // ================================================

        /// <summary>
        /// 起動時に自動ログインを実行する。
        /// 失敗してもアプリは使用可能（ログに警告を出すのみ）。
        /// </summary>
        private async void AutoLoginAsync()
        {
            try
            {
                SetButtonsEnabled(false, false);
                AppendLog(LogLevel.Info, "自動ログイン開始...");

                EnsureEngine();

                bool loginOk = await _engine.LoginAndNavigateAsync();
                if (!loginOk)
                {
                    AppendLog(LogLevel.Warn, "自動ログインに失敗しました。手動でログインしてください。");
                    SetButtonsEnabled(true, false);
                    return;
                }

                // 団体一覧取得
                await Task.Delay(_config.DefaultWaitMs);
                _orgList = await _browser.GetOrganizationListAsync();

                if (_orgList.Count > 0)
                {
                    var uniqueNames = new List<string>();
                    foreach (var org in _orgList)
                    {
                        bool found = false;
                        foreach (var n in uniqueNames)
                        {
                            if (n == org.name) { found = true; break; }
                        }
                        if (!found) uniqueNames.Add(org.name);
                    }

                    cmbOrganization.Items.Clear();
                    foreach (var name in uniqueNames) cmbOrganization.Items.Add(name);

                    int selectedIdx = 0;
                    if (!string.IsNullOrEmpty(_config.TargetOrganization))
                    {
                        int exact = uniqueNames.FindIndex(n => n == _config.TargetOrganization);
                        if (exact >= 0) selectedIdx = exact;
                        else
                        {
                            int partial = uniqueNames.FindIndex(n => n.Contains(_config.TargetOrganization));
                            if (partial >= 0) selectedIdx = partial;
                        }
                    }
                    cmbOrganization.SelectedIndex = selectedIdx;
                    cmbOrganization.Enabled = true;
                    cmbOrganization.SelectedIndexChanged -= CmbOrganization_SelectedIndexChanged;
                    cmbOrganization.SelectedIndexChanged += CmbOrganization_SelectedIndexChanged;

                    // DBキャッシュに保存
                    try
                    {
                        if (_testDb != null) _testDb.SaveCachedOrganizations(uniqueNames);
                    }
                    catch { }

                    AppendLog(LogLevel.Success,
                        string.Format("自動ログイン成功。団体一覧 {0}件 を取得しました。", uniqueNames.Count));
                }
                else
                {
                    AppendLog(LogLevel.Warn, "自動ログイン後、団体一覧を取得できませんでした。");
                }

                _loggedIn = true;
                SetButtonsEnabled(true, false);

                // DB取り込み済みデータがあればシートリストを更新
                string currentOrg = "";
                if (cmbOrganization.SelectedIndex >= 0 && cmbOrganization.SelectedItem != null)
                    currentOrg = cmbOrganization.SelectedItem.ToString();
                if (_testDb != null && !string.IsNullOrEmpty(currentOrg)
                    && _testDb.HasImportedData(currentOrg))
                {
                    RefreshSheetListFromDb(currentOrg);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Warn, string.Format("自動ログインエラー: {0}", ex.Message));
                SetButtonsEnabled(true, false);
            }
        }

        // ================================================
        // テストデータ取り込み (Excel → DB)
        // ================================================

        /// <summary>
        /// ExcelテストデータをDBに取り込む。
        /// Pass済みのケースはスキップし、Fail/未実施/新規のみ取り込む。
        /// </summary>
        private void DoImportTestData()
        {
            // 団体が選択されていなければエラー
            string orgName = "";
            if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                && cmbOrganization.SelectedItem != null)
            {
                orgName = cmbOrganization.SelectedItem.ToString();
            }
            if (string.IsNullOrEmpty(orgName))
            {
                MessageBox.Show("団体が選択されていません。", "取り込み",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_excelReader == null)
            {
                MessageBox.Show("テストデータファイルが読み込まれていません。", "取り込み",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_testDb == null)
            {
                MessageBox.Show("データベースが初期化されていません。", "取り込み",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                // Pass 済みケースの判定用マップ
                var passMap = _testDb.GetLatestPassMap(orgName);

                int imported = 0;
                int skipped = 0;
                var sheetNames = _excelReader.GetTestSheetNames();

                foreach (var sheetName in sheetNames)
                {
                    TestSheetData sheetData = _excelReader.ReadSheet(sheetName);

                    // シートメタデータを保存
                    _testDb.SaveImportedSheet(orgName, sheetName,
                        sheetData.FormId ?? "",
                        sheetData.CheckType.ToString());

                    // テストケースを保存
                    foreach (var tc in sheetData.Cases)
                    {
                        if (string.IsNullOrEmpty(tc.TestCaseNo)) continue;

                        // Pass 済みならスキップ
                        bool prevPass;
                        if (passMap.TryGetValue(tc.TestCaseNo, out prevPass) && prevPass)
                        {
                            skipped++;
                            continue;
                        }

                        // InputValues を JSON にシリアライズ
                        string inputJson = "";
                        if (tc.InputValues != null && tc.InputValues.Count > 0)
                        {
                            inputJson = JsonConvert.SerializeObject(tc.InputValues);
                        }

                        _testDb.SaveImportedTestCase(
                            orgName, tc.TestCaseNo, sheetName,
                            tc.FormName, tc.PaymentDate, tc.BatchSeqNo,
                            tc.Category, tc.NormalOrAbnormal,
                            tc.TargetNo, tc.TargetItem, tc.CheckContent,
                            inputJson, tc.ExpectedResult);
                        imported++;
                    }
                }

                AppendLog(LogLevel.Success,
                    string.Format("取り込み完了: {0}件取り込み, {1}件スキップ(Pass済み)", imported, skipped));

                // シートプルダウンをDB内容で再構築
                RefreshSheetListFromDb(orgName);
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("取り込みエラー: {0}", ex.Message));
                MessageBox.Show(string.Format("取り込み中にエラーが発生しました: {0}", ex.Message),
                    "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// DBの取り込みデータからシートプルダウンを再構築する
        /// </summary>
        private void RefreshSheetListFromDb(string orgName)
        {
            if (_testDb == null) return;
            var dbSheets = _testDb.GetImportedSheetNames(orgName);
            if (dbSheets == null || dbSheets.Count == 0) return;

            _sheetNames = dbSheets;
            cmbSheet.Items.Clear();
            cmbSheet.Items.Add("(すべてのシート)");
            foreach (var name in dbSheets)
            {
                cmbSheet.Items.Add(name);
            }
            if (cmbSheet.Items.Count > 0) cmbSheet.SelectedIndex = 0;
            try { LoadSelectedSheetsFromDb(); } catch { }
        }

        /// <summary>
        /// DBの取り込みデータからTestSheetDataを構築する
        /// </summary>
        private TestSheetData LoadTestSheetFromDb(string orgName, string sheetName)
        {
            if (_testDb == null) return null;

            var sheetInfo = _testDb.GetImportedSheet(orgName, sheetName);
            var cases = _testDb.GetImportedTestCases(orgName, sheetName);
            if (cases == null || cases.Count == 0) return null;

            var sheetData = new TestSheetData();
            sheetData.SheetName = sheetName;
            sheetData.FormId = sheetInfo != null ? sheetInfo.FormId : "";
            if (sheetInfo != null && !string.IsNullOrEmpty(sheetInfo.CheckType))
            {
                try { sheetData.CheckType = (CheckCategory)Enum.Parse(typeof(CheckCategory), sheetInfo.CheckType); }
                catch { sheetData.CheckType = CheckCategory.ToppanValidation; }
            }
            sheetData.Fields = new List<FieldDefinition>();
            sheetData.Cases = new List<TestCase>();

            foreach (var rec in cases)
            {
                var tc = new TestCase();
                tc.TestCaseNo = rec.TestCaseNo;
                tc.FormName = rec.FormName;
                tc.PaymentDate = rec.PaymentDate;
                tc.BatchSeqNo = rec.BatchSeqNo;
                tc.Category = rec.Category;
                tc.NormalOrAbnormal = rec.NormalOrAbnormal;
                tc.TargetNo = rec.TargetNo;
                tc.TargetItem = rec.TargetItem;
                tc.CheckContent = rec.CheckContent;
                tc.ExpectedResult = rec.ExpectedResult;

                // InputValues を JSON からデシリアライズ
                tc.InputValues = new Dictionary<string, string>();
                if (!string.IsNullOrEmpty(rec.InputValuesJson))
                {
                    try
                    {
                        tc.InputValues = JsonConvert.DeserializeObject<Dictionary<string, string>>(rec.InputValuesJson)
                            ?? new Dictionary<string, string>();
                    }
                    catch { }
                }

                sheetData.Cases.Add(tc);
            }

            return sheetData;
        }

        // ================================================
        // イベントハンドラ
        // ================================================


        /// <summary>
        /// Excelファイル選択ボタン
        /// </summary>
        private void btnBrowseExcel_Click(object sender, EventArgs e)
        {
            using (var dlg = new System.Windows.Forms.OpenFileDialog())
            {
                dlg.Title = "テストデータExcelファイルを選択";
                dlg.Filter = "Excelファイル (*.xlsx;*.xls)|*.xlsx;*.xls|すべてのファイル (*.*)|*.*";
                dlg.FilterIndex = 1;

                // 現在のパスがあればその場所を初期ディレクトリにする
                string current = txtExcelPath.Text;
                if (!string.IsNullOrEmpty(current))
                {
                    if (Path.IsPathRooted(current) && File.Exists(current))
                    {
                        dlg.InitialDirectory = Path.GetDirectoryName(current);
                        dlg.FileName = Path.GetFileName(current);
                    }
                }

                if (dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txtExcelPath.Text = dlg.FileName;
                    _config.TestDataExcelPath = dlg.FileName;
                    SaveConfigFromUI();
                    LoadTestSheets();
                }
            }
        }

        /// <summary>
        /// 帳票判定SV確認ボタン
        /// 「すべてのシート」選択時: 各シートの公金日ごとに団体選択→ダッシュボード→SV確認を繰り返す
        /// 個別シート選択時: そのシートの公金日で団体選択→ダッシュボード→SV確認
        /// </summary>
        private async void btnSvConfirm_Click(object sender, EventArgs e)
        {
            if (_operationRunning)
            {
                AppendLog(LogLevel.Warn, "前の処理がまだ完了していません。完了をお待ちください。");
                return;
            }
            if (_browser == null)
            {
                MessageBox.Show("先にログインしてください。",
                    "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            _operationRunning = true;
            SaveConfigFromUI();
            SetButtonsEnabled(false, true);
            _svCts = new System.Threading.CancellationTokenSource();

            try
            {
                EnsureEngine();
                AppendLog(LogLevel.Info, "--- 帳票判定SV確認 開始 ---");

                string orgName = "";
                if (cmbOrganization.Items.Count > 0 && cmbOrganization.SelectedIndex >= 0)
                {
                    orgName = cmbOrganization.SelectedItem.ToString();
                }
                if (string.IsNullOrEmpty(orgName))
                {
                    orgName = _config.TargetOrganization;
                }

                // 処理対象シートを決定
                // プルダウンで個別シートが選択されていればそれを最優先、
                // 先頭項目 ("すべて" or "選択中:N件") のときは _selectedSheets → 全シートの順
                List<string> sheetsToRun = new List<string>();
                if (cmbSheet.SelectedIndex > 0)
                {
                    // プルダウンで個別シートを選んでいる → その1件だけ実行
                    sheetsToRun.Add(cmbSheet.SelectedItem.ToString());
                }
                else if (_selectedSheets != null && _selectedSheets.Count > 0)
                {
                    sheetsToRun.AddRange(_selectedSheets);
                }
                else if (_sheetNames != null)
                {
                    sheetsToRun.AddRange(_sheetNames);
                }

                if (sheetsToRun.Count == 0 || _excelReader == null)
                {
                    AppendLog(LogLevel.Warn, "処理対象のシートがありません。");
                    SetButtonsEnabled(true, false);
                    return;
                }

                int totalConfirmed = 0;
                int totalSkipped = 0;
                int totalProcessed = 0;

                for (int si = 0; si < sheetsToRun.Count; si++)
                {
                    if (_svCts.Token.IsCancellationRequested)
                    {
                        AppendLog(LogLevel.Warn, "帳票判定SV確認が中断されました。");
                        break;
                    }

                    string sheetName = sheetsToRun[si];
                    TestSheetData sheetData = _excelReader.ReadSheet(sheetName);
                    ApplyPaymentDateOverride(sheetData);
                    // シート先頭で重複選択キャッシュをクリア (シート単位で1回だけユーザーに聞く)
                    _sheetDuplicateChoiceCache.Clear();

                    // シートから帳票ID・帳票名・公金日を取得 (公金日が入っている最初のケースから)
                    string formIdPrefix = ExtractFormIdPrefix(sheetData.FormId);
                    string formTypeName = "";
                    string paymentDate = "";
                    if (sheetData.Cases != null)
                    {
                        foreach (var c in sheetData.Cases)
                        {
                            if (!string.IsNullOrWhiteSpace(c.PaymentDate))
                            {
                                paymentDate = c.PaymentDate;
                                if (!string.IsNullOrWhiteSpace(c.FormName)) formTypeName = c.FormName;
                                break;
                            }
                        }
                    }
                    if (string.IsNullOrWhiteSpace(paymentDate))
                    {
                        AppendLog(LogLevel.Warn,
                            string.Format("シート '{0}': 公金日が入力されているケースが0件のため帳票判定をスキップします。", sheetName));
                        continue;
                    }

                    AppendLog(LogLevel.Info,
                        string.Format("=== シート {0}/{1}: {2} (帳票ID:{3}, 公金日:{4}) ===",
                            si + 1, sheetsToRun.Count, sheetName,
                            string.IsNullOrEmpty(formIdPrefix) ? "(自動)" : formIdPrefix,
                            string.IsNullOrEmpty(paymentDate) ? "(なし)" : paymentDate));

                    // 帳票名に「収納日報」を含む場合は帳票判定をスキップ
                    if (!string.IsNullOrEmpty(formTypeName)
                        && formTypeName.Contains("収納日報"))
                    {
                        AppendLog(LogLevel.Info,
                            string.Format("シート '{0}': 帳票名 '{1}' のため帳票判定をスキップします。",
                                sheetName, formTypeName));
                        continue;
                    }

                    // Step 1: 団体選択ページへ遷移して公金日に合う行をクリック
                    // 失敗した場合は同じ公金日で最低5回リトライする
                    bool navOk = false;
                    const int NAV_MAX_RETRY = 5;
                    for (int navRetry = 0; navRetry < NAV_MAX_RETRY; navRetry++)
                    {
                        if (_svCts.Token.IsCancellationRequested) break;
                        navOk = await NavigateToOrgAndDashboardAsync(orgName, paymentDate, _svCts.Token);
                        if (navOk) break;
                        AppendLog(LogLevel.Warn,
                            string.Format("シート '{0}' 公金日 '{1}': ダッシュボード遷移失敗 ({2}/{3})。リトライします...",
                                sheetName, paymentDate, navRetry + 1, NAV_MAX_RETRY));
                        await Task.Delay(1500, _svCts.Token);
                    }
                    if (!navOk)
                    {
                        if (_svCts.Token.IsCancellationRequested) break;
                        AppendLog(LogLevel.Error,
                            string.Format("シート '{0}' の公金日 '{1}' でダッシュボードに遷移できませんでした (5回リトライ後)。スキップします。",
                                sheetName, paymentDate));
                        continue;
                    }

                    // Step 2: ダッシュボードの「SV確認」ボタンをクリック
                    // ダッシュボードの件数表示がレンダリングされるまでリトライ (最大10秒)
                    AppendLog(LogLevel.Info, "ダッシュボードの SV確認 ボタンをクリック...");
                    bool svClicked = false;
                    for (int svRetry = 0; svRetry < 10; svRetry++)
                    {
                        if (_svCts.Token.IsCancellationRequested) break;
                        svClicked = await _browser.ClickSvConfirmButtonAsync();
                        if (svClicked) break;
                        await Task.Delay(1000, _svCts.Token);
                    }
                    if (!svClicked)
                    {
                        AppendLog(LogLevel.Warn,
                            string.Format("シート '{0}': SV確認ボタンが見つからないか0件です。スキップします。", sheetName));
                        continue;
                    }

                    bool onSvPage = await _browser.WaitForUrlContainsAsync("form-decision-sv-confirm", 120000, _svCts.Token);
                    if (!onSvPage)
                    {
                        AppendLog(LogLevel.Error, "帳票判定SV確認画面への遷移に失敗しました");
                        continue;
                    }
                    await _browser.WaitForSvFormListReadyAsync(15000, _svCts.Token);

                    // Step 3: 帳票を全件処理
                    int confirmed = 0;
                    int skipped = 0;
                    int processed = 0;
                    int unexpectedErrorRetry = 0;
                    const int UNEXPECTED_ERROR_MAX_RETRY = 5;

                    while (true)
                    {
                        if (_svCts.Token.IsCancellationRequested)
                        {
                            AppendLog(LogLevel.Warn, "帳票判定SV確認が中断されました。");
                            break;
                        }

                        // 「予期しないエラーが発生しました (EX-999-999-001)」画面 → 団体選択からやり直し (最大5回)
                        bool unexpectedErr = await _browser.HasUnexpectedErrorPageAsync();
                        if (unexpectedErr)
                        {
                            unexpectedErrorRetry++;
                            if (unexpectedErrorRetry > UNEXPECTED_ERROR_MAX_RETRY)
                            {
                                AppendLog(LogLevel.Error,
                                    string.Format("予期しないエラーが {0} 回連続で発生しました。シート '{1}' をスキップします。",
                                        UNEXPECTED_ERROR_MAX_RETRY, sheetName));
                                break;
                            }
                            AppendLog(LogLevel.Warn,
                                string.Format("予期しないエラー画面を検出しました。団体選択からやり直します... ({0}/{1})",
                                    unexpectedErrorRetry, UNEXPECTED_ERROR_MAX_RETRY));
                            bool reNavErr = false;
                            for (int rn = 0; rn < 5; rn++)
                            {
                                if (_svCts.Token.IsCancellationRequested) break;
                                reNavErr = await NavigateToOrgAndDashboardAsync(orgName, paymentDate, _svCts.Token);
                                if (reNavErr) break;
                                await Task.Delay(1500, _svCts.Token);
                            }
                            if (!reNavErr)
                            {
                                AppendLog(LogLevel.Error, "団体選択→ダッシュボードへの再遷移に失敗しました。シートをスキップします。");
                                break;
                            }
                            bool reSvClickedErr = false;
                            for (int rs = 0; rs < 10; rs++)
                            {
                                if (_svCts.Token.IsCancellationRequested) break;
                                reSvClickedErr = await _browser.ClickSvConfirmButtonAsync();
                                if (reSvClickedErr) break;
                                await Task.Delay(1000, _svCts.Token);
                            }
                            if (!reSvClickedErr)
                            {
                                AppendLog(LogLevel.Warn, "SV確認ボタンの再クリックに失敗しました。シートをスキップします。");
                                break;
                            }
                            bool reOnSvPageErr = await _browser.WaitForUrlContainsAsync("form-decision-sv-confirm", 120000, _svCts.Token);
                            if (!reOnSvPageErr)
                            {
                                AppendLog(LogLevel.Error, "SV確認画面への再遷移に失敗しました。シートをスキップします。");
                                break;
                            }
                            await _browser.WaitForSvFormListReadyAsync(15000, _svCts.Token);
                            continue;
                        }

                        // 「帳票の割り当ては解除されています」ダイアログ → ダッシュボードからやり直し
                        bool unassigned = await _browser.HasFormUnassignedDialogAsync();
                        if (unassigned)
                        {
                            AppendLog(LogLevel.Warn, "帳票の割り当てが解除されました。ダッシュボードからやり直します...");
                            await _browser.ClickDialogDashboardButtonAsync();
                            bool backOnDash = await _browser.WaitForUrlContainsAsync("dashboard", 120000, _svCts.Token);
                            if (!backOnDash)
                            {
                                AppendLog(LogLevel.Error, "ダッシュボードへの復帰に失敗しました。");
                                break;
                            }
                            bool reSv = await _browser.ClickSvConfirmButtonAsync();
                            if (!reSv)
                            {
                                AppendLog(LogLevel.Warn, "SV確認ボタンの再クリックに失敗しました。");
                                break;
                            }
                            bool reOnSv = await _browser.WaitForUrlContainsAsync("form-decision-sv-confirm", 120000, _svCts.Token);
                            if (!reOnSv)
                            {
                                AppendLog(LogLevel.Error, "SV確認画面への再遷移に失敗しました。");
                                break;
                            }
                            await _browser.WaitForSvFormListReadyAsync(15000, _svCts.Token);
                            continue;
                        }

                        bool noMoreForms = await _browser.HasNoMoreFormsDialogAsync();
                        if (noMoreForms)
                        {
                            AppendLog(LogLevel.Info, "処理可能な帳票がありません。ダッシュボードへ戻ります...");
                            await _browser.ClickDialogDashboardButtonAsync();
                            break;
                        }

                        if (!_browser.IsOnSvConfirmPage())
                        {
                            AppendLog(LogLevel.Warn, "SV確認画面から離れました。10秒待機後、団体選択からやり直します...");
                            await Task.Delay(10000, _svCts.Token);
                            if (_svCts.Token.IsCancellationRequested) break;
                            bool reNav = false;
                            for (int rn = 0; rn < 5; rn++)
                            {
                                if (_svCts.Token.IsCancellationRequested) break;
                                reNav = await NavigateToOrgAndDashboardAsync(orgName, paymentDate, _svCts.Token);
                                if (reNav) break;
                                AppendLog(LogLevel.Warn, string.Format("  再遷移失敗 ({0}/5)。リトライします...", rn + 1));
                                await Task.Delay(1500, _svCts.Token);
                            }
                            if (!reNav)
                            {
                                AppendLog(LogLevel.Error, "団体選択→ダッシュボードへの再遷移に失敗しました。シートをスキップします。");
                                break;
                            }
                            bool reSvClicked = false;
                            for (int rs = 0; rs < 10; rs++)
                            {
                                if (_svCts.Token.IsCancellationRequested) break;
                                reSvClicked = await _browser.ClickSvConfirmButtonAsync();
                                if (reSvClicked) break;
                                await Task.Delay(1000, _svCts.Token);
                            }
                            if (!reSvClicked)
                            {
                                AppendLog(LogLevel.Warn, "SV確認ボタンの再クリックに失敗しました。シートをスキップします。");
                                break;
                            }
                            bool reOnSvPage = await _browser.WaitForUrlContainsAsync("form-decision-sv-confirm", 120000, _svCts.Token);
                            if (!reOnSvPage)
                            {
                                AppendLog(LogLevel.Error, "SV確認画面への再遷移に失敗しました。シートをスキップします。");
                                break;
                            }
                            await _browser.WaitForSvFormListReadyAsync(15000, _svCts.Token);
                            continue;
                        }

                        processed++;
                        AppendLog(LogLevel.Info,
                            string.Format("  [{0}] 帳票種別を選択中...", processed));

                        _currentSvSheetName = sheetName;
                        _currentSvPaymentDate = paymentDate;
                        // 判定基準.xlsx 仕様:
                        //   入力仕様書上のカテゴリ (合計票 / 済通) と帳票画像背景色 (黒/白) で選択ルールを切替える
                        //     合計票+黒 → 合計票候補から帳票名一致 (なければスキップ)
                        //     合計票+白 → 済通候補の一番上
                        //     済通  +黒 → 合計票候補の一番上
                        //     済通  +白 → 済通候補から帳票名一致 (なければスキップ)
                        string entryBtn = (_inputSpec != null) ? _inputSpec.GetEntryButtonType(formTypeName) : null;
                        // 入力仕様書での判定に加え、帳票名自体に「合計票」が含まれていれば合計票扱いにする
                        // (入力仕様書マップに該当エントリが無い場合のフォールバック)
                        bool isSummaryForm = (entryBtn == "合計票")
                            || (!string.IsNullOrEmpty(formTypeName) && formTypeName.Contains("合計票"));
                        string result = "";
                        try
                        {
                            result = await _browser.ProcessSvByCriteriaAsync(formTypeName, isSummaryForm);
                        }
                        catch (Exception exSv)
                        {
                            AppendLog(LogLevel.Error,
                                string.Format("  [{0}] 帳票選択中に例外が発生しました: {1}", processed, exSv.Message));
                            result = "";
                        }

                        if (!string.IsNullOrEmpty(result))
                        {
                            confirmed++;
                            AppendLog(LogLevel.Success,
                                string.Format("  [{0}] 確定: {1}", processed, result));
                        }
                        else
                        {
                            string debugInfo = _browser.LastSelectDebugInfo;
                            AppendLog(LogLevel.Warn,
                                string.Format("  [{0}] 帳票種別が一致しません。スキップします。 (prefix={1}, name={2}, debug={3})",
                                    processed, formIdPrefix, formTypeName, debugInfo));
                            await _browser.ClickSkipFormAsync();
                            skipped++;
                        }

                        // 次の帳票のリスト描画を待機 (固定待機不要)
                        await _browser.WaitForSvFormListReadyAsync(5000, _svCts.Token);
                    }

                    // ダッシュボードに戻れていなければフォールバック
                    bool onDash = await _browser.WaitForUrlContainsAsync("/tp/dashboard/", 120000, _svCts.Token);
                    if (!onDash)
                    {
                        await _browser.ClickBackToDashboardAsync();
                    }

                    totalConfirmed += confirmed;
                    totalSkipped += skipped;
                    totalProcessed += processed;

                    AppendLog(LogLevel.Success,
                        string.Format("シート '{0}' 完了 (確定:{1}件, スキップ:{2}件, 合計:{3}件)",
                            sheetName, confirmed, skipped, processed));
                }

                AppendLog(LogLevel.Success,
                    string.Format("--- 帳票判定SV確認 全完了 (確定:{0}件, スキップ:{1}件, 合計:{2}件) ---",
                        totalConfirmed, totalSkipped, totalProcessed));
            }
            catch (OperationCanceledException)
            {
                AppendLog(LogLevel.Warn, "帳票判定SV確認が中断されました。");
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("帳票判定SV確認エラー: {0}", ex.Message));
            }
            finally
            {
                _operationRunning = false;
                SetButtonsEnabled(true, false);
            }
        }

        /// <summary>
        /// 帳票IDから番号部分を抽出 ("ID81△-△" → "81")
        /// </summary>
        /// <summary>
        /// 帳票IDからマッチング用プレフィクスを生成する。
        /// 「ID」を除去し、「-」「△」「アルファベット(a-e等)」をすべて無視して数字だけを連結する。
        /// ※ 0100 と 010 は別帳票であるため、全桁の数字を保持する必要がある。
        /// 例: ID001-4 → "0014", ID998-△ → "998", ID200-a → "200",
        ///     ID010-0 → "0100", ID010-1 → "0101", ID010-△ → "010"
        /// </summary>
        /// <summary>
        /// 帳票種別リストに同一ID・同一名の重複候補があった場合、ユーザーに何番目を選ぶか尋ねる
        /// 戻り値: 1..count の選択番号 (0 でキャンセル)
        /// </summary>
        private string _currentSvSheetName = "";
        private string _currentSvPaymentDate = "";
        // シート内で1回聞いたら以降は同じ選択を再利用するためのキャッシュ
        // key: 候補テキスト, value: 選択された番号 (1-origin)
        private Dictionary<string, int> _sheetDuplicateChoiceCache = new Dictionary<string, int>();

        private int ResolveDuplicateFormType(string text, int count)
        {
            // 同一シート内で既に聞いた重複選択は再利用する
            string cacheKey = text ?? "";
            int cached;
            if (_sheetDuplicateChoiceCache.TryGetValue(cacheKey, out cached)
                && cached >= 1 && cached <= count)
            {
                AppendLog(LogLevel.Info,
                    string.Format("  (重複選択キャッシュ適用: '{0}' → {1}番目)", cacheKey, cached));
                return cached;
            }
            int result = 0;
            try
            {
                if (InvokeRequired)
                {
                    Invoke((Action)(() => { result = ShowDuplicateFormDialog(text, count); }));
                }
                else
                {
                    result = ShowDuplicateFormDialog(text, count);
                }
            }
            catch { result = 0; }
            if (result >= 1 && result <= count)
            {
                _sheetDuplicateChoiceCache[cacheKey] = result;
            }
            return result;
        }

        private int ShowDuplicateFormDialog(string text, int count)
        {
            using (var dlg = new System.Windows.Forms.Form())
            {
                dlg.Text = "重複する帳票種別の選択";
                dlg.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                dlg.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
                dlg.MinimizeBox = false;
                dlg.MaximizeBox = false;
                dlg.Width = 520;
                dlg.Height = 260;
                var lbl = new System.Windows.Forms.Label();
                lbl.Text = string.Format(
                    "シート: {2}\n公金日: {3}\n\nID・帳票名が同一の候補が {0} 件見つかりました。\n\n「{1}」\n\n上から何番目を選択しますか? (1〜{0})",
                    count, text,
                    string.IsNullOrEmpty(_currentSvSheetName) ? "(不明)" : _currentSvSheetName,
                    string.IsNullOrEmpty(_currentSvPaymentDate) ? "(不明)" : _currentSvPaymentDate);
                lbl.Left = 12; lbl.Top = 12; lbl.Width = 480; lbl.Height = 130;
                dlg.Controls.Add(lbl);
                var num = new System.Windows.Forms.NumericUpDown();
                num.Minimum = 1; num.Maximum = count; num.Value = 1;
                num.Left = 12; num.Top = 148; num.Width = 80;
                dlg.Controls.Add(num);
                var btnOk = new System.Windows.Forms.Button();
                btnOk.Text = "OK"; btnOk.Left = 310; btnOk.Top = 180; btnOk.Width = 80;
                btnOk.DialogResult = System.Windows.Forms.DialogResult.OK;
                dlg.Controls.Add(btnOk);
                var btnCancel = new System.Windows.Forms.Button();
                btnCancel.Text = "スキップ"; btnCancel.Left = 400; btnCancel.Top = 180; btnCancel.Width = 90;
                btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
                dlg.Controls.Add(btnCancel);
                dlg.AcceptButton = btnOk;
                dlg.CancelButton = btnCancel;
                if (dlg.ShowDialog(this) == System.Windows.Forms.DialogResult.OK)
                {
                    return (int)num.Value;
                }
                return 0;
            }
        }

        /// <summary>
        /// 選択中のシート(または任意のシート)の全テストケースの公金日を一括変更する
        /// セッション内のオーバーライドとして保持し、テスト実行時にシート読込後適用される
        /// </summary>
        private void ShowBulkChangeDateDialog()
        {
            if (_sheetNames == null || _sheetNames.Count == 0)
            {
                MessageBox.Show(this, "Excel が読み込まれていません。", "シート公金日一括変更",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            using (var dlg = new System.Windows.Forms.Form())
            {
                dlg.Text = "シート公金日一括変更";
                dlg.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                dlg.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
                dlg.MinimizeBox = false; dlg.MaximizeBox = false;
                dlg.Width = 520; dlg.Height = 230;

                var lblSheet = new Label { Text = "シート:", Left = 12, Top = 18, Width = 60 };
                var cmb = new ComboBox { Left = 80, Top = 14, Width = 400, DropDownStyle = ComboBoxStyle.DropDownList };
                foreach (var n in _sheetNames) cmb.Items.Add(n);
                // 現在メイン画面で選択中のシートがあれば初期選択
                string cur = null;
                if (cmbSheet != null && cmbSheet.SelectedIndex > 0) cur = cmbSheet.SelectedItem as string;
                if (!string.IsNullOrEmpty(cur))
                {
                    int idx = cmb.Items.IndexOf(cur);
                    if (idx >= 0) cmb.SelectedIndex = idx;
                }
                if (cmb.SelectedIndex < 0 && cmb.Items.Count > 0) cmb.SelectedIndex = 0;

                var lblDate = new Label { Text = "公金日:", Left = 12, Top = 58, Width = 60 };
                var txtDate = new TextBox { Left = 80, Top = 54, Width = 200 };
                // 公金日をDBから取得（オーバーライド優先）
                string bulkOrg = "";
                if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                    && cmbOrganization.SelectedItem != null)
                    bulkOrg = cmbOrganization.SelectedItem.ToString();

                try
                {
                    string sheetNow = cmb.SelectedItem as string;
                    if (!string.IsNullOrEmpty(sheetNow) && _testDb != null && !string.IsNullOrEmpty(bulkOrg))
                    {
                        txtDate.Text = _testDb.GetPaymentDateForSheet(bulkOrg, sheetNow);
                    }
                }
                catch { }
                cmb.SelectedIndexChanged += (s, e) =>
                {
                    try
                    {
                        string sn = cmb.SelectedItem as string;
                        if (string.IsNullOrEmpty(sn)) return;
                        if (_testDb != null && !string.IsNullOrEmpty(bulkOrg))
                        {
                            txtDate.Text = _testDb.GetPaymentDateForSheet(bulkOrg, sn);
                        }
                        else
                        {
                            txtDate.Text = "";
                        }
                    }
                    catch { }
                };

                var lblHint = new Label
                {
                    Text = "※ この変更はDBに保存されます。次回起動時にも有効です。",
                    Left = 12, Top = 90, Width = 480, Height = 30,
                    ForeColor = System.Drawing.Color.DimGray
                };

                var btnOk = new Button { Text = "適用", Left = 300, Top = 140, Width = 80, DialogResult = DialogResult.OK };
                var btnClear = new Button { Text = "解除", Left = 210, Top = 140, Width = 80 };
                var btnCancel = new Button { Text = "キャンセル", Left = 390, Top = 140, Width = 90, DialogResult = DialogResult.Cancel };

                btnClear.Click += (s, e) =>
                {
                    string sn = cmb.SelectedItem as string;
                    if (!string.IsNullOrEmpty(sn))
                    {
                        if (_paymentDateOverrides.ContainsKey(sn)) _paymentDateOverrides.Remove(sn);
                        try
                        {
                            if (_testDb != null && !string.IsNullOrEmpty(bulkOrg))
                                _testDb.DeletePaymentDateOverride(bulkOrg, sn);
                        }
                        catch { }
                        AppendLog(LogLevel.Info, string.Format("シート '{0}' の公金日オーバーライドを解除しました。", sn));
                    }
                    dlg.DialogResult = DialogResult.Cancel;
                    dlg.Close();
                };

                dlg.Controls.AddRange(new Control[] { lblSheet, cmb, lblDate, txtDate, lblHint, btnClear, btnOk, btnCancel });
                dlg.AcceptButton = btnOk;
                dlg.CancelButton = btnCancel;
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    string sn = cmb.SelectedItem as string;
                    string d = (txtDate.Text ?? "").Trim();
                    if (string.IsNullOrEmpty(sn) || string.IsNullOrEmpty(d))
                    {
                        MessageBox.Show(this, "シートと公金日を入力してください。", "シート公金日一括変更",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    _paymentDateOverrides[sn] = d;
                    // DBに永続化
                    try
                    {
                        if (_testDb != null && !string.IsNullOrEmpty(bulkOrg))
                            _testDb.SavePaymentDateOverride(bulkOrg, sn, d);
                    }
                    catch { }
                    AppendLog(LogLevel.Info,
                        string.Format("シート '{0}' の公金日を '{1}' に変更しました。", sn, d));
                }
            }
        }

        /// <summary>
        /// 読み込んだシートに公金日オーバーライドが設定されていたら全ケースに反映する
        /// </summary>
        private void ApplyPaymentDateOverride(TestSheetData sheetData)
        {
            if (sheetData == null || sheetData.Cases == null) return;
            string ov;
            if (!_paymentDateOverrides.TryGetValue(sheetData.SheetName, out ov)) return;
            if (string.IsNullOrEmpty(ov)) return;
            foreach (var c in sheetData.Cases) c.PaymentDate = ov;
        }

        private string ExtractFormIdPrefix(string formId)
        {
            if (string.IsNullOrEmpty(formId)) return "";
            string fid = formId.Replace("ID", "");
            string numPart = "";
            foreach (char c in fid)
            {
                if (c >= '0' && c <= '9') numPart += c;
            }
            return numPart;
        }

        /// <summary>
        /// 団体選択ページへ遷移し、指定の団体名・公金日でダッシュボードまで移動する
        /// </summary>
        private async Task<bool> NavigateToOrgAndDashboardAsync(string orgName, string paymentDate,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken))
        {
            ct.ThrowIfCancellationRequested();
            string currentUrl = _browser.GetCurrentUrl();
            AppendLog(LogLevel.Info, string.Format("団体選択ページへ遷移中... (現在URL: {0})", currentUrl));

            // 既に団体選択ページにいる場合はナビゲート不要
            if (currentUrl.Contains("/tp/lgselect"))
            {
                AppendLog(LogLevel.Info, "既に団体選択ページにいるためナビゲートをスキップします");
            }
            else
            {
                bool navOk = await _browser.NavigateToOrgSelectAsync();
                if (!navOk)
                {
                    string failUrl = _browser.GetCurrentUrl();
                    AppendLog(LogLevel.Error, string.Format("団体選択ページへの遷移に失敗しました (URL: {0})", failUrl));
                    return false;
                }
            }
            await Task.Delay(_config.DefaultWaitMs, ct);

            // 公金日付きで行をクリック
            if (!string.IsNullOrEmpty(paymentDate))
            {
                AppendLog(LogLevel.Info,
                    string.Format("団体選択: {0} / 公金日: {1}", orgName, paymentDate));
            }
            else
            {
                AppendLog(LogLevel.Info,
                    string.Format("団体選択: {0} (公金日指定なし)", orgName));
            }

            bool clicked = await _browser.ClickOrganizationRowByDateAsync(orgName, paymentDate);

            if (!clicked && !string.IsNullOrEmpty(paymentDate))
            {
                AppendLog(LogLevel.Warn,
                    string.Format("公金日 '{0}' に一致する行が見つかりません。団体名のみで検索します...", paymentDate));
                clicked = await _browser.ClickOrganizationRowByDateAsync(orgName, "");
            }

            if (!clicked)
            {
                AppendLog(LogLevel.Error, string.Format("団体 '{0}' の行をクリックできませんでした", orgName));
                return false;
            }

            bool dashOk = await _browser.WaitForUrlContainsAsync("/tp/dashboard/", 120000, ct);
            if (!dashOk)
            {
                AppendLog(LogLevel.Error, "ダッシュボードへの遷移に失敗しました");
                return false;
            }

            await Task.Delay(_config.DefaultWaitMs, ct);
            AppendLog(LogLevel.Success, string.Format("ダッシュボード ({0}) に遷移しました", paymentDate));
            return true;
        }

        /// <summary>
        /// ログインボタン
        /// ログイン後、団体選択ページのDOMを取得してドロップダウンに団体一覧を表示
        /// </summary>
        private async void btnLogin_Click(object sender, EventArgs e)
        {
            if (_operationRunning)
            {
                AppendLog(LogLevel.Warn, "前の処理がまだ完了していません。完了をお待ちください。");
                return;
            }
            _operationRunning = true;
            SaveConfigFromUI();
            SetButtonsEnabled(false, true);
            _loginCts = new System.Threading.CancellationTokenSource();

            try
            {
                // キャッシュ/Cookieを削除してクリーンな状態からログイン
                try
                {
                    await _browser.ClearBrowsingDataAsync();
                    AppendLog(LogLevel.Info, "キャッシュ/Cookieを削除しました");
                }
                catch (Exception clearEx)
                {
                    AppendLog(LogLevel.Warn, string.Format("キャッシュ削除エラー: {0}", clearEx.Message));
                }

                EnsureEngine();

                bool loginOk = await _engine.LoginAndNavigateAsync();
                if (_loginCts.Token.IsCancellationRequested)
                {
                    AppendLog(LogLevel.Warn, "ログインが中断されました。");
                    SetButtonsEnabled(true, false);
                    return;
                }
                if (!loginOk)
                {
                    SetButtonsEnabled(true, false);
                    return;
                }

                // 団体選択ページのDOMから団体一覧を取得
                AppendLog(LogLevel.Info, "団体一覧を取得中...");
                await Task.Delay(_config.DefaultWaitMs);

                if (_loginCts.Token.IsCancellationRequested)
                {
                    AppendLog(LogLevel.Warn, "ログインが中断されました。");
                    SetButtonsEnabled(true, false);
                    return;
                }

                _orgList = await _browser.GetOrganizationListAsync();

                if (_orgList.Count == 0)
                {
                    AppendLog(LogLevel.Warn, "団体一覧を取得できませんでした。ページ構造を確認してください。");
                    SetButtonsEnabled(true, false);
                    return;
                }

                // 重複する団体名をまとめる（同じ団体名は1つだけ表示）
                var uniqueNames = new List<string>();
                foreach (var org in _orgList)
                {
                    bool found = false;
                    foreach (var n in uniqueNames)
                    {
                        if (n == org.name)
                        {
                            found = true;
                            break;
                        }
                    }
                    if (!found)
                    {
                        uniqueNames.Add(org.name);
                    }
                }

                // ドロップダウンに団体一覧をセット（重複なし）
                cmbOrganization.Items.Clear();
                foreach (var name in uniqueNames)
                {
                    cmbOrganization.Items.Add(name);
                }

                // 前回選択した団体（_config.TargetOrganization）を復元
                // 完全一致 → 部分一致の順で探す
                int selectedIdx = 0;
                if (!string.IsNullOrEmpty(_config.TargetOrganization))
                {
                    int exact = uniqueNames.FindIndex(n => n == _config.TargetOrganization);
                    if (exact >= 0)
                    {
                        selectedIdx = exact;
                    }
                    else
                    {
                        int partial = uniqueNames.FindIndex(n => n.Contains(_config.TargetOrganization));
                        if (partial >= 0) selectedIdx = partial;
                    }
                }
                cmbOrganization.SelectedIndex = selectedIdx;
                cmbOrganization.Enabled = true;
                // 団体変更時に即座に設定ファイルへ保存
                cmbOrganization.SelectedIndexChanged -= CmbOrganization_SelectedIndexChanged;
                cmbOrganization.SelectedIndexChanged += CmbOrganization_SelectedIndexChanged;

                AppendLog(LogLevel.Success,
                    string.Format("団体一覧 {0}件を取得しました。団体を選択してテストを実行してください。", uniqueNames.Count));

                // 団体一覧をDBにキャッシュ（次回起動時にログイン前でも表示可能にする）
                try
                {
                    if (_testDb != null) _testDb.SaveCachedOrganizations(uniqueNames);
                }
                catch (Exception cacheEx)
                {
                    AppendLog(LogLevel.Warn, string.Format("団体キャッシュ保存エラー: {0}", cacheEx.Message));
                }

                _loggedIn = true;
                SetButtonsEnabled(true, false);
            }
            catch (OperationCanceledException)
            {
                AppendLog(LogLevel.Warn, "ログインが中断されました。");
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("ログインエラー: {0}", ex.Message));
            }
            finally
            {
                _operationRunning = false;
                SetButtonsEnabled(true, false);
            }
        }

        /// <summary>
        /// 選択中のテストシートの最初のテストケースから公金日を取得する
        /// シートが選択されていない場合や公金日が空の場合は空文字を返す
        /// </summary>
        private string GetPaymentDateFromSelectedSheet()
        {
            if (_excelReader == null) return "";
            if (cmbSheet.SelectedIndex < 0) return "";

            try
            {
                if (cmbSheet.SelectedIndex == 0)
                {
                    // 「すべてのシート」が選択されている場合、最初のシートの公金日を使用
                    if (_sheetNames == null || _sheetNames.Count == 0) return "";
                    TestSheetData firstSheet = _excelReader.ReadSheet(_sheetNames[0]);
                    if (firstSheet.Cases.Count > 0)
                    {
                        return firstSheet.Cases[0].PaymentDate;
                    }
                }
                else
                {
                    string sheetName = cmbSheet.SelectedItem.ToString();
                    TestSheetData sheetData = _excelReader.ReadSheet(sheetName);
                    if (sheetData.Cases.Count > 0)
                    {
                        return sheetData.Cases[0].PaymentDate;
                    }
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Warn, string.Format("公金日の取得に失敗: {0}", ex.Message));
            }
            return "";
        }

        /// <summary>
        /// テスト実行ボタン
        /// エントリー画面でのバリデーションテストを実行する
        /// 各シートについて: 団体選択→ダッシュボード→エントリーボタン→テストケース実行
        /// </summary>
        private async void btnRunSheet_Click(object sender, EventArgs e)
        {
            if (_operationRunning)
            {
                AppendLog(LogLevel.Warn, "前の処理がまだ完了していません。完了をお待ちください。");
                return;
            }

            // DB取り込み済みデータがなく、Excel も未読み込みの場合はエラー
            bool hasDbData = false;
            string preOrg = "";
            if (cmbOrganization != null && cmbOrganization.SelectedIndex >= 0
                && cmbOrganization.SelectedItem != null)
                preOrg = cmbOrganization.SelectedItem.ToString();
            if (_testDb != null && !string.IsNullOrEmpty(preOrg))
                hasDbData = _testDb.HasImportedData(preOrg);

            if (!hasDbData && _excelReader == null)
            {
                MessageBox.Show("テストデータが取り込まれていません。Excelファイルを選択して取り込みを行ってください。",
                    "エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_browser == null)
            {
                MessageBox.Show("先にログインしてください。",
                    "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            _operationRunning = true;
            EnsureEngine();

            SaveConfigFromUI();
            SetButtonsEnabled(false, true);
            dgvResults.Rows.Clear();
            _entryCts = new System.Threading.CancellationTokenSource();

            try
            {
                string orgName = "";
                if (cmbOrganization.Items.Count > 0 && cmbOrganization.SelectedIndex >= 0)
                {
                    orgName = cmbOrganization.SelectedItem.ToString();
                }
                if (string.IsNullOrEmpty(orgName))
                {
                    orgName = _config.TargetOrganization;
                }

                if (string.IsNullOrEmpty(orgName))
                {
                    MessageBox.Show("団体が選択されていません。ログインして団体を選択してください。",
                        "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SetButtonsEnabled(true, false);
                    return;
                }

                // --- 団体決定処理（旧btnSelectOrg_Click相当） ---
                _config.TargetOrganization = orgName;

                // 現在選択中のシート名を保持（リスト再構築で失われるため）
                string selectedSheetBefore = null;
                if (cmbSheet.SelectedIndex > 0 && cmbSheet.SelectedItem != null)
                {
                    selectedSheetBefore = cmbSheet.SelectedItem.ToString();
                }

                // DB取り込み済みデータがあればシートリストをDBから取得
                bool useDbData = _testDb != null && _testDb.HasImportedData(orgName);
                if (useDbData)
                {
                    RefreshSheetListFromDb(orgName);
                }
                else
                {
                    // Excelテストデータの再読み込み
                    LoadTestSheets();

                    if (_excelReader == null)
                    {
                        AppendLog(LogLevel.Error, "Excelテストデータを読み込めませんでした。");
                        SetButtonsEnabled(true, false);
                        return;
                    }
                }

                // 選択中だったシートを復元
                if (selectedSheetBefore != null)
                {
                    int restoredIdx = cmbSheet.Items.IndexOf(selectedSheetBefore);
                    if (restoredIdx >= 0)
                    {
                        cmbSheet.SelectedIndex = restoredIdx;
                    }
                }

                // テスト結果は常にDBに蓄積する (上書き・スキップなし)
                if (_testDb != null)
                {
                    _engine.SetSkipKeySet(null);
                }

                // エンジンに団体名を設定（DB保存時に使用）
                _engine.SetOrganization(orgName);

                // 入力仕様書を読み込み（帳票名→エントリーボタン種別のマッピング用）
                _inputSpec = new InputSpecReader();
                string specsFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Specs");
                if (_inputSpec.LoadByOrganization(specsFolder, orgName))
                {
                    AppendLog(LogLevel.Info, string.Format(
                        "入力仕様書を読み込みました: {0}", Path.GetFileName(_inputSpec.FilePath)));
                    // エンジンにも設定
                    _engine.SetInputSpec(_inputSpec);
                }
                else
                {
                    AppendLog(LogLevel.Warn, string.Format(
                        "入力仕様書が見つかりません (Specs/{0}*.xlsm)。帳票種類はデフォルト判定になります。", orgName));
                    _inputSpec = null;
                }

                List<string> sheetsToRun = new List<string>();
                if (cmbSheet.SelectedIndex > 0)
                {
                    // プルダウンで個別シートを選んでいる → その1件だけ実行
                    sheetsToRun.Add(cmbSheet.SelectedItem.ToString());
                }
                else if (_selectedSheets != null && _selectedSheets.Count > 0)
                {
                    sheetsToRun.AddRange(_selectedSheets);
                }
                else if (_sheetNames != null)
                {
                    sheetsToRun.AddRange(_sheetNames);
                }

                if (sheetsToRun.Count == 0)
                {
                    AppendLog(LogLevel.Warn, "処理対象のシートがありません。");
                    SetButtonsEnabled(true, false);
                    return;
                }

                AppendLog(LogLevel.Info, "--- エントリーテスト 開始 ---");

                int totalSheets = sheetsToRun.Count;
                for (int si = 0; si < totalSheets; si++)
                {
                    if (_entryCts.Token.IsCancellationRequested)
                    {
                        AppendLog(LogLevel.Warn, "エントリーテストが中断されました。");
                        break;
                    }

                    string sheetName = sheetsToRun[si];
                    TestSheetData sheetData;
                    if (useDbData)
                    {
                        sheetData = LoadTestSheetFromDb(orgName, sheetName);
                    }
                    else
                    {
                        sheetData = _excelReader.ReadSheet(sheetName);
                    }
                    if (sheetData == null)
                    {
                        AppendLog(LogLevel.Warn, string.Format("シート '{0}' のデータを読み込めませんでした", sheetName));
                        continue;
                    }
                    ApplyPaymentDateOverride(sheetData);

                    if (sheetData.Cases.Count == 0)
                    {
                        AppendLog(LogLevel.Warn, string.Format("シート '{0}' にテストケースがありません", sheetName));
                        continue;
                    }

                    // 公金日と帳票名の両方が未入力のケースは対象外
                    {
                        var valid = new List<TestCase>();
                        int dropped = 0;
                        foreach (var c in sheetData.Cases)
                        {
                            bool noPay = string.IsNullOrWhiteSpace(c.PaymentDate);
                            bool noForm = string.IsNullOrWhiteSpace(c.FormName);
                            if (noPay && noForm) { dropped++; continue; }
                            valid.Add(c);
                        }
                        if (dropped > 0)
                        {
                            AppendLog(LogLevel.Info,
                                string.Format("シート '{0}': 公金日・帳票名とも未入力の {1} ケースを無視", sheetName, dropped));
                        }
                        sheetData.Cases = valid;
                        if (sheetData.Cases.Count == 0)
                        {
                            AppendLog(LogLevel.Warn, string.Format("シート '{0}' に有効なテストケースがありません", sheetName));
                            continue;
                        }
                    }

                    // 最新結果が Pass のケースはスキップ (団体名 + No をユニークキーとする)
                    // 未実行(DBに存在しない) or Fail のみを実行対象に残す
                    try
                    {
                        var passMap = _testDb.GetLatestPassMap(orgName);
                        int beforeCount = sheetData.Cases.Count;
                        var filtered = new List<TestCase>();
                        int skipped = 0;
                        foreach (var c in sheetData.Cases)
                        {
                            bool prevPass;
                            if (passMap.TryGetValue(c.TestCaseNo, out prevPass) && prevPass)
                            {
                                skipped++;
                                continue;
                            }
                            filtered.Add(c);
                        }
                        sheetData.Cases = filtered;
                        if (skipped > 0)
                        {
                            AppendLog(LogLevel.Info,
                                string.Format("シート '{0}': 前回Passの {1} ケースをスキップ (残 {2}/{3})",
                                    sheetName, skipped, filtered.Count, beforeCount));
                        }
                        if (filtered.Count == 0)
                        {
                            AppendLog(LogLevel.Info,
                                string.Format("シート '{0}': 実行対象ケースがありません (全て前回Pass済)。スキップします。", sheetName));
                            continue;
                        }
                    }
                    catch (Exception exFilter)
                    {
                        AppendLog(LogLevel.Warn, "前回結果フィルタで例外: " + exFilter.Message);
                    }

                    // シートから帳票名・公金日を取得 (公金日が入っている最初のケースから)
                    string formName = "";
                    string paymentDate = "";
                    foreach (var c in sheetData.Cases)
                    {
                        if (!string.IsNullOrWhiteSpace(c.PaymentDate))
                        {
                            paymentDate = c.PaymentDate;
                            formName = c.FormName;
                            break;
                        }
                    }
                    if (string.IsNullOrWhiteSpace(paymentDate))
                    {
                        AppendLog(LogLevel.Warn,
                            string.Format("シート '{0}': 公金日が入力されているケースが0件のためスキップします。", sheetName));
                        continue;
                    }

                    AppendLog(LogLevel.Info,
                        string.Format("=== シート {0}/{1}: {2} (帳票名:{3}, 公金日:{4}, {5}ケース) ===",
                            si + 1, totalSheets, sheetName,
                            string.IsNullOrEmpty(formName) ? "(なし)" : formName,
                            string.IsNullOrEmpty(paymentDate) ? "(なし)" : paymentDate,
                            sheetData.Cases.Count));

                    // Step 1: 団体選択→ダッシュボードへ遷移 (同じ公金日で最低5回リトライ)
                    bool navOk = false;
                    const int ENTRY_NAV_MAX_RETRY = 5;
                    for (int navRetry = 0; navRetry < ENTRY_NAV_MAX_RETRY; navRetry++)
                    {
                        if (_entryCts.Token.IsCancellationRequested) break;
                        navOk = await NavigateToOrgAndDashboardAsync(orgName, paymentDate, _entryCts.Token);
                        if (navOk) break;
                        AppendLog(LogLevel.Warn,
                            string.Format("シート '{0}' 公金日 '{1}': ダッシュボード遷移失敗 ({2}/{3})。リトライします...",
                                sheetName, paymentDate, navRetry + 1, ENTRY_NAV_MAX_RETRY));
                        await Task.Delay(1500, _entryCts.Token);
                    }
                    if (!navOk)
                    {
                        if (_entryCts.Token.IsCancellationRequested) break;
                        AppendLog(LogLevel.Error,
                            string.Format("シート '{0}' の公金日 '{1}' でダッシュボードに遷移できませんでした (5回リトライ後)。スキップします。",
                                sheetName, paymentDate));
                        continue;
                    }

                    // Step 2: エントリーボタンをクリック（入力仕様書で帳票種類を判定）
                    string entryButtonType = null;
                    if (_inputSpec != null)
                    {
                        entryButtonType = _inputSpec.GetEntryButtonType(formName);
                    }
                    AppendLog(LogLevel.Info,
                        string.Format("エントリーボタンをクリック (帳票名: {0}, 種類: {1})...",
                            formName,
                            string.IsNullOrEmpty(entryButtonType) ? "自動判定" : entryButtonType));
                    bool entryClicked = await _browser.ClickEntryButtonAsync(entryButtonType);
                    if (!entryClicked)
                    {
                        AppendLog(LogLevel.Error,
                            string.Format("エントリーボタンをクリックできませんでした (帳票名: {0}, 種類: {1})",
                                formName, entryButtonType ?? "自動判定"));
                        continue;
                    }

                    // Step 3: エントリー画面への遷移を待つ
                    bool onEntryPage = await _browser.WaitForUrlContainsAsync("/tp/entry/", 120000, _entryCts.Token);
                    if (!onEntryPage)
                    {
                        AppendLog(LogLevel.Error, "エントリー画面への遷移に失敗しました");
                        continue;
                    }
                    await Task.Delay(_config.DefaultWaitMs, _entryCts.Token);

                    AppendLog(LogLevel.Success, "エントリー画面に遷移しました");

                    // Step 4: テストケースを実行
                    await _engine.RunEntryValidationTestAsync(sheetData);

                    // 致命エラーで中断した場合は以降を実行せず即座にループを抜ける
                    if (_engine.LastRunAborted)
                    {
                        AppendLog(LogLevel.Warn, "致命エラーにより以降のシート処理を中止します。");
                        try { await _browser.ClickBackToDashboardAsync(); } catch { }
                        break;
                    }

                    // Step 5: ダッシュボードに戻る（まだ戻っていなければ）
                    bool onDash = await _browser.WaitForUrlContainsAsync("/tp/dashboard/", 5000, _entryCts.Token);
                    if (!onDash)
                    {
                        // 完了ダイアログの場合
                        bool noMore = await _browser.HasNoMoreFormsDialogAsync();
                        if (noMore)
                        {
                            await _browser.ClickDialogDashboardButtonAsync();
                            await Task.Delay(_config.DefaultWaitMs, _entryCts.Token);
                        }
                        else
                        {
                            await _browser.ClickBackToDashboardAsync();
                            await Task.Delay(_config.DefaultWaitMs, _entryCts.Token);
                        }
                    }

                    AppendLog(LogLevel.Success,
                        string.Format("シート '{0}' のエントリーテスト完了", sheetName));
                }

                // 全体の結果サマリ
                int total = _engine.Results.Count;
                int passed = 0;
                foreach (var r in _engine.Results)
                {
                    if (r.IsPass) passed++;
                }
                UpdateStatus(string.Format("テスト完了: {0}/{1} Pass", passed, total));
                AppendLog(LogLevel.Info,
                    string.Format("=== 全エントリーテスト完了: {0}/{1} Pass ===", passed, total));
            }
            catch (OperationCanceledException)
            {
                AppendLog(LogLevel.Warn, "エントリーテストが中断されました。");
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("エントリーテスト実行エラー: {0}", ex.Message));
            }
            finally
            {
                _operationRunning = false;
                SetButtonsEnabled(true, false);
            }
        }

        /// <summary>
        /// 中断ボタン
        /// </summary>
        private void btnStop_Click(object sender, EventArgs e)
        {
            bool cancelled = false;

            // ログイン中の中断
            if (_loginCts != null && !_loginCts.IsCancellationRequested)
            {
                _loginCts.Cancel();
                AppendLog(LogLevel.Warn, "ログインの中断を要求しました...");
                cancelled = true;
            }

            if (_engine != null && _engine.IsRunning)
            {
                _engine.Cancel();
                AppendLog(LogLevel.Warn, "テスト中断を要求しました...");
                cancelled = true;
            }

            // 帳票判定SV確認の中断
            if (_svCts != null && !_svCts.IsCancellationRequested)
            {
                _svCts.Cancel();
                AppendLog(LogLevel.Warn, "帳票判定SV確認の中断を要求しました...");
                cancelled = true;
            }

            // エントリーテストの中断
            if (_entryCts != null && !_entryCts.IsCancellationRequested)
            {
                _entryCts.Cancel();
                AppendLog(LogLevel.Warn, "エントリーテストの中断を要求しました...");
                cancelled = true;
            }

            if (!cancelled)
            {
                AppendLog(LogLevel.Info, "中断対象の処理はありません。");
            }
            else
            {
                // 中断要求後、即座にUIを有効化してユーザー操作を受け付ける
                _loggedIn = true;
                SetButtonsEnabled(true, false);
            }
        }

        /// <summary>
        /// レポート出力ボタン
        /// </summary>
        private void btnExport_Click(object sender, EventArgs e)
        {
            if (_testDb == null)
            {
                MessageBox.Show("データベースが初期化されていません。",
                    "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 団体名を決定（選択中の団体 or 選択肢から選ぶ）
            string orgName = "";
            if (cmbOrganization.SelectedIndex >= 0)
            {
                orgName = cmbOrganization.SelectedItem.ToString();
            }

            // DBに存在する団体一覧を取得して選択させる
            var dbOrgs = _testDb.GetOrganizationList();
            if (dbOrgs.Count == 0)
            {
                // 団体名なし(空文字)のデータが存在するか確認
                var fallbackResults = _testDb.GetResultsByOrganization(orgName);
                if (fallbackResults.Count == 0)
                {
                    MessageBox.Show("出力するテスト結果がありません。",
                        "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                // コンボの団体名でそのまま出力へ進む
            }
            else if (dbOrgs.Count == 1)
            {
                orgName = dbOrgs[0];
            }
            else if (string.IsNullOrEmpty(orgName) || !dbOrgs.Contains(orgName))
            {
                // 複数団体の結果がある場合、選択ダイアログ
                using (var dlg = new System.Windows.Forms.Form())
                {
                    dlg.Text = "レポート出力 - 団体選択";
                    dlg.Width = 350;
                    dlg.Height = 200;
                    dlg.StartPosition = FormStartPosition.CenterParent;
                    dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                    dlg.MaximizeBox = false;
                    dlg.MinimizeBox = false;

                    var lbl = new Label();
                    lbl.Text = "レポートを出力する団体を選択してください:";
                    lbl.Location = new System.Drawing.Point(12, 15);
                    lbl.AutoSize = true;
                    dlg.Controls.Add(lbl);

                    var cmb = new ComboBox();
                    cmb.DropDownStyle = ComboBoxStyle.DropDownList;
                    cmb.Location = new System.Drawing.Point(12, 40);
                    cmb.Width = 300;
                    foreach (string org in dbOrgs) cmb.Items.Add(org);
                    cmb.SelectedIndex = 0;
                    dlg.Controls.Add(cmb);

                    var btnOk = new Button();
                    btnOk.Text = "OK";
                    btnOk.DialogResult = DialogResult.OK;
                    btnOk.Location = new System.Drawing.Point(156, 80);
                    dlg.Controls.Add(btnOk);
                    dlg.AcceptButton = btnOk;

                    var btnCancel = new Button();
                    btnCancel.Text = "キャンセル";
                    btnCancel.DialogResult = DialogResult.Cancel;
                    btnCancel.Location = new System.Drawing.Point(237, 80);
                    dlg.Controls.Add(btnCancel);
                    dlg.CancelButton = btnCancel;

                    if (dlg.ShowDialog(this) != DialogResult.OK)
                        return;
                    orgName = cmb.SelectedItem.ToString();
                }
            }

            try
            {
                var results = _testDb.GetResultsByOrganization(orgName);
                if (results.Count == 0)
                {
                    MessageBox.Show(string.Format("団体 '{0}' のテスト結果がありません。", orgName),
                        "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string outputDir = _config.TestResultOutputDir;
                if (!Path.IsPathRooted(outputDir))
                {
                    outputDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, outputDir);
                }

                var writer = new ReportWriter(outputDir);
                string filePath = writer.WriteReportFromDb(orgName, results);

                AppendLog(LogLevel.Success, string.Format("レポート出力: {0}", filePath));
                MessageBox.Show(
                    string.Format("レポートを出力しました:\n{0}", filePath),
                    "レポート出力完了",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                System.Diagnostics.Process.Start("explorer.exe",
                    string.Format("/select,\"{0}\"", filePath));
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, string.Format("レポート出力エラー: {0}", ex.Message));
                MessageBox.Show(
                    string.Format("レポート出力に失敗しました:\n{0}", ex.Message),
                    "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ================================================
        // ヘルパー
        // ================================================


        private void EnsureEngine()
        {
            if (_engine == null)
            {
                _engine = new TestEngine(_browser, _config);
                _engine.OnLog += Engine_OnLog;
                _engine.OnResult += Engine_OnResult;
                _engine.OnProgress += Engine_OnProgress;
            }

            // SQLiteデータベースを初期化（未初期化の場合）
            if (_testDb == null)
            {
                try
                {
                    string dbDir = Path.Combine(
                        AppDomain.CurrentDomain.BaseDirectory, "TestResults");
                    if (!Directory.Exists(dbDir))
                    {
                        Directory.CreateDirectory(dbDir);
                    }
                    string dbPath = Path.Combine(dbDir, "test_results.db");
                    _testDb = new TestResultDatabase(dbPath);
                    _engine.SetDatabase(_testDb);
                    AppendLog(LogLevel.Info, string.Format("テスト結果DB: {0}", dbPath));
                    if (_btnBrowseResults != null) _btnBrowseResults.Enabled = true;
                    // DB 準備が完了したので、現在の団体のシート選択を復元
                    try { LoadSelectedSheetsFromDb(); } catch { }
                }
                catch (Exception ex)
                {
                    AppendLog(LogLevel.Warn, string.Format("DB初期化エラー（DB保存なしで続行）: {0}", ex.Message));
                }
            }
            else
            {
                _engine.SetDatabase(_testDb);
            }
        }

        // ================================================
        // エンジンイベント
        // ================================================

        private void Engine_OnLog(LogLevel level, string message)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<LogLevel, string>(AppendLog), level, message);
            }
            else
            {
                AppendLog(level, message);
            }
        }

        private void Engine_OnResult(TestResult result)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<TestResult>(AddResultRow), result);
            }
            else
            {
                AddResultRow(result);
            }
        }

        private void Engine_OnProgress(int current, int total)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<int, int>(UpdateProgress), current, total);
            }
            else
            {
                UpdateProgress(current, total);
            }
        }

        // ================================================
        // UI更新
        // ================================================

        private void AppendLog(LogLevel level, string message)
        {
            if (txtLog.InvokeRequired)
            {
                txtLog.BeginInvoke(new Action<LogLevel, string>(AppendLog), level, message);
                return;
            }

            Color color;
            switch (level)
            {
                case LogLevel.Success:
                    color = Color.LimeGreen;
                    break;
                case LogLevel.Warn:
                    color = Color.Yellow;
                    break;
                case LogLevel.Error:
                    color = Color.OrangeRed;
                    break;
                default:
                    color = Color.White;
                    break;
            }

            string timestamp = DateTime.Now.ToString("HH:mm:ss");
            string line = string.Format("[{0}] {1}\n", timestamp, message);

            txtLog.SelectionStart = txtLog.TextLength;
            txtLog.SelectionLength = 0;
            txtLog.SelectionColor = color;
            txtLog.AppendText(line);
            txtLog.ScrollToCaret();
        }

        private void AddResultRow(TestResult result)
        {
            int rowIndex = dgvResults.Rows.Add();
            var row = dgvResults.Rows[rowIndex];
            row.Cells["colNo"].Value = rowIndex + 1;
            row.Cells["colTestCase"].Value = result.TestCaseNo;
            row.Cells["colSheet"].Value = result.SheetName;
            row.Cells["colExpected"].Value = result.ExpectedResult;
            row.Cells["colActual"].Value = result.ActualResult;
            row.Cells["colPass"].Value = result.IsPass ? "Pass" : "Fail";

            if (!result.IsPass)
            {
                row.DefaultCellStyle.ForeColor = Color.Red;
            }
        }

        private void UpdateProgress(int current, int total)
        {
            if (total > 0)
            {
                progressBar.Maximum = total;
                progressBar.Value = current;
            }
            UpdateStatus(string.Format("実行中: {0}/{1}", current, total));
        }

        private void UpdateStatus(string text)
        {
            if (lblStatus.InvokeRequired)
            {
                lblStatus.BeginInvoke(new Action<string>(UpdateStatus), text);
                return;
            }
            lblStatus.Text = text;
        }

        private void SetButtonsEnabled(bool normalButtons, bool stopButton)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<bool, bool>(SetButtonsEnabled), normalButtons, stopButton);
                return;
            }
            btnLogin.Enabled = normalButtons;
            // ログイン完了前は帳票判定・テスト実行・公金日一括変更を活性化しない
            btnSvConfirm.Enabled = normalButtons && _loggedIn;
            btnRunSheet.Enabled = normalButtons && _loggedIn;
            if (_btnBulkChangeDate != null) _btnBulkChangeDate.Enabled = normalButtons && _loggedIn;
            btnExport.Enabled = normalButtons;
            btnBrowseExcel.Enabled = normalButtons;
            btnStop.Enabled = stopButton;

            // プルダウンも実行中は変更不可にする
            cmbOrganization.Enabled = normalButtons;
            cmbSheet.Enabled = normalButtons;

            // 接続設定のテキストボックスも実行中は変更不可
            txtUrl.Enabled = normalButtons;
            txtLoginId.Enabled = normalButtons;
            txtPassword.Enabled = normalButtons;
            txtExcelPath.Enabled = normalButtons;

            if (normalButtons)
            {
                progressBar.Value = 0;
            }
        }

        /// <summary>
        /// 結果照会画面から要求されたFail一括再テスト。
        /// 指定IDのテストケースをまとめて1つのシートデータとして再実行する。
        /// </summary>
        private async System.Threading.Tasks.Task HandleRerunBatchAsync(System.Collections.Generic.List<long> resultIds)
        {
            try
            {
                AppendLog(LogLevel.Info, string.Format("[Fail再テスト] {0}件 の再実行を開始", resultIds.Count));
                if (_excelReader == null) { AppendLog(LogLevel.Error, "[Fail再テスト] Excel が読み込まれていません"); return; }

                // シート名別にグルーピング
                var bySheet = new System.Collections.Generic.Dictionary<string, System.Collections.Generic.List<TestResultRecord>>();
                foreach (var id in resultIds)
                {
                    var rec = _testDb.GetResultById(id);
                    if (rec == null) continue;
                    if (!bySheet.ContainsKey(rec.SheetName)) bySheet[rec.SheetName] = new System.Collections.Generic.List<TestResultRecord>();
                    bySheet[rec.SheetName].Add(rec);
                }

                SetButtonsEnabled(false, true);
                try
                {
                    foreach (var kv in bySheet)
                    {
                        TestSheetData baseSheet;
                        try { baseSheet = _excelReader.ReadSheet(kv.Key); }
                        catch (Exception ex) { AppendLog(LogLevel.Error, "[Fail再テスト] シート読込失敗: " + kv.Key + " - " + ex.Message); continue; }
                        if (baseSheet == null) continue;
                        ApplyPaymentDateOverride(baseSheet);

                        var cases = new System.Collections.Generic.List<TestCase>();
                        foreach (var rec in kv.Value)
                        {
                            TestCase target = null;
                            foreach (var c in baseSheet.Cases)
                            {
                                if (c.TestCaseNo == rec.TestCaseNo) { target = c; break; }
                            }
                            if (target == null) continue;
                            try
                            {
                                var ov = Newtonsoft.Json.JsonConvert.DeserializeObject<System.Collections.Generic.Dictionary<string, string>>(rec.InputValues ?? "{}");
                                if (ov != null) target.InputValues = ov;
                            }
                            catch { }
                            // 編集された想定結果・正常異常区分もDBから反映
                            if (!string.IsNullOrEmpty(rec.NormalOrAbnormal)) target.NormalOrAbnormal = rec.NormalOrAbnormal;
                            // 正常系の場合はエラー期待値をクリア、異常系のときのみ期待文言を設定
                            if (rec.NormalOrAbnormal == "正常系") target.ExpectedResult = "";
                            else if (!string.IsNullOrEmpty(rec.ExpectedResult)) target.ExpectedResult = rec.ExpectedResult;
                            if (!string.IsNullOrEmpty(rec.PaymentDate)) target.PaymentDate = rec.PaymentDate;
                            // 帳票名も DB の値で上書き(帳票名不一致検出のため)
                            if (!string.IsNullOrEmpty(rec.FormName)) target.FormName = rec.FormName;
                            cases.Add(target);
                        }
                        if (cases.Count == 0) continue;

                        var single = new TestSheetData
                        {
                            SheetName = baseSheet.SheetName,
                            FormId = baseSheet.FormId,
                            CheckType = baseSheet.CheckType,
                            Fields = baseSheet.Fields,
                            Cases = cases
                        };
                        AppendLog(LogLevel.Info, string.Format("[Fail再テスト] シート '{0}' {1}件 実行", kv.Key, cases.Count));
                        bool navOk = await NavigateToEntryForRerunAsync(single);
                        if (!navOk)
                        {
                            AppendLog(LogLevel.Error, string.Format("[Fail再テスト] シート '{0}' のエントリー画面遷移に失敗。スキップします。", kv.Key));
                            continue;
                        }
                        await _engine.RunEntryValidationTestAsync(single);
                    }
                    AppendLog(LogLevel.Success, "[Fail再テスト] 完了");
                }
                finally
                {
                    SetButtonsEnabled(true, false);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "[Fail再テスト] エラー: " + ex.Message);
            }
        }

        /// <summary>
        /// 再テスト用: 団体選択 → ダッシュボード → エントリー画面 まで自動遷移する
        /// </summary>
        private async System.Threading.Tasks.Task<bool> NavigateToEntryForRerunAsync(TestSheetData sheetData)
        {
            string orgName = _config.TargetOrganization;
            // 結果保存時に組織名が空にならないようTestEngineへ伝搬
            try { _engine.SetOrganization(orgName); } catch { }
            string formName = "";
            string paymentDate = "";
            if (sheetData.Cases != null && sheetData.Cases.Count > 0)
            {
                formName = sheetData.Cases[0].FormName;
                paymentDate = sheetData.Cases[0].PaymentDate;
            }

            bool navOk = await NavigateToOrgAndDashboardAsync(orgName, paymentDate);
            if (!navOk) return false;

            string entryButtonType = null;
            if (_inputSpec != null) entryButtonType = _inputSpec.GetEntryButtonType(formName);
            // 入力仕様書で判定不能の場合、帳票名からフォールバック判定
            if (string.IsNullOrEmpty(entryButtonType) && !string.IsNullOrEmpty(formName))
            {
                if (formName.Contains("日報")) entryButtonType = "日報";
                else if (formName.Contains("合計")) entryButtonType = "合計票";
                else if (formName.Contains("パンチ")) entryButtonType = "パンチ";
                else if (formName.Contains("OCR")) entryButtonType = "OCR";
            }
            // ダッシュボードの件数表示がレンダリングされるまで少し待つ
            await System.Threading.Tasks.Task.Delay(Math.Max(1500, _config.DefaultWaitMs));
            AppendLog(LogLevel.Info, string.Format("[再テスト] エントリーボタンをクリック (帳票名: {0}, 種類: {1})",
                formName, string.IsNullOrEmpty(entryButtonType) ? "自動判定" : entryButtonType));
            bool entryClicked = await _browser.ClickEntryButtonAsync(entryButtonType);
            if (!entryClicked)
            {
                AppendLog(LogLevel.Error, string.Format("[再テスト] エントリーボタンをクリックできませんでした (帳票名: {0})", formName));
                return false;
            }
            bool onEntry = await _browser.WaitForUrlContainsAsync("/tp/entry/", 120000, _entryCts.Token);
            if (!onEntry)
            {
                AppendLog(LogLevel.Error, "[再テスト] エントリー画面への遷移に失敗しました");
                return false;
            }
            await System.Threading.Tasks.Task.Delay(_config.DefaultWaitMs, _entryCts.Token);
            AppendLog(LogLevel.Success, "[再テスト] エントリー画面に遷移しました");
            return true;
        }

        /// <summary>
        /// 結果照会画面から要求された1件単位の再テスト。
        /// 団体選択 → ダッシュボード → エントリー画面まで自動遷移してから対象ケースを再実行する。
        /// </summary>
        private async System.Threading.Tasks.Task HandleRerunSingleAsync(long resultId)
        {
            try
            {
                AppendLog(LogLevel.Info, string.Format("[再テスト] 結果ID={0} の再実行を開始", resultId));
                var rec = _testDb.GetResultById(resultId);
                if (rec == null) { AppendLog(LogLevel.Error, "[再テスト] レコードが見つかりません"); return; }
                if (_excelReader == null) { AppendLog(LogLevel.Error, "[再テスト] Excel が読み込まれていません"); return; }

                TestSheetData sheet;
                try { sheet = _excelReader.ReadSheet(rec.SheetName); }
                catch (Exception ex) { AppendLog(LogLevel.Error, "[再テスト] シート読込失敗: " + ex.Message); return; }
                if (sheet == null || sheet.Cases == null) { AppendLog(LogLevel.Error, "[再テスト] シートデータがありません"); return; }
                ApplyPaymentDateOverride(sheet);

                TestCase target = null;
                foreach (var c in sheet.Cases)
                {
                    if (c.TestCaseNo == rec.TestCaseNo) { target = c; break; }
                }
                if (target == null) { AppendLog(LogLevel.Error, "[再テスト] 対象ケースが見つかりません: " + rec.TestCaseNo); return; }

                // DB の最新 InputValues で上書き
                try
                {
                    var overrides = Newtonsoft.Json.JsonConvert.DeserializeObject<System.Collections.Generic.Dictionary<string, string>>(rec.InputValues ?? "{}");
                    if (overrides != null) target.InputValues = overrides;
                }
                catch (Exception ex)
                {
                    AppendLog(LogLevel.Warn, "[再テスト] InputValues の復元に失敗: " + ex.Message);
                }
                // 編集された想定結果・正常異常区分もDBから反映
                if (!string.IsNullOrEmpty(rec.NormalOrAbnormal)) target.NormalOrAbnormal = rec.NormalOrAbnormal;
                if (rec.NormalOrAbnormal == "正常系") target.ExpectedResult = "";
                else if (!string.IsNullOrEmpty(rec.ExpectedResult)) target.ExpectedResult = rec.ExpectedResult;
                if (!string.IsNullOrEmpty(rec.PaymentDate)) target.PaymentDate = rec.PaymentDate;
                // 帳票名も DB の値で上書き(帳票名不一致検出のため)
                if (!string.IsNullOrEmpty(rec.FormName)) target.FormName = rec.FormName;

                // 単一ケースだけのシートを構築
                var single = new TestSheetData
                {
                    SheetName = sheet.SheetName,
                    FormId = sheet.FormId,
                    CheckType = sheet.CheckType,
                    Fields = sheet.Fields,
                    Cases = new System.Collections.Generic.List<TestCase> { target }
                };

                SetButtonsEnabled(false, true);
                try
                {
                    bool navOk = await NavigateToEntryForRerunAsync(single);
                    if (!navOk)
                    {
                        AppendLog(LogLevel.Error, "[再テスト] エントリー画面への自動遷移に失敗しました");
                        return;
                    }
                    await _engine.RunEntryValidationTestAsync(single);
                    AppendLog(LogLevel.Success, "[再テスト] 完了");
                }
                finally
                {
                    SetButtonsEnabled(true, false);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "[再テスト] エラー: " + ex.Message);
            }
        }
    }
}
