using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using AutoTestRunner.Services;
using Newtonsoft.Json;

namespace AutoTestRunner
{
    /// <summary>
    /// テスト結果照会フォーム
    /// 団体・シート・テストケース番号で絞り込み、選択行を削除可能
    /// 投入データの編集と1件単位の再テストもサポート
    /// </summary>
    public class ResultsBrowserForm : Form
    {
        private readonly TestResultDatabase _db;
        private readonly ExcelReader _excelReader;
        private readonly TestEngine _engine;
        private readonly MainForm _mainForm;

        private ComboBox _cmbOrg;
        private ComboBox _cmbSheet;
        private TextBox _txtTestNo;
        private ComboBox _cmbResult;
        private Button _btnSearch;
        private Button _btnDelete;
        private Button _btnEdit;
        private Button _btnRerunFails;
        private Button _btnClose;
        private Label _lblCount;
        private DataGridView _grid;

        /// <summary>
        /// 再テストが要求された結果ID。MainForm 側でダイアログを閉じた後に参照する。
        /// </summary>
        public long? PendingRerunId { get; private set; }

        /// <summary>
        /// 再テスト対象の結果IDリスト (Failまとめ再テスト用)
        /// </summary>
        public List<long> PendingRerunIds { get; private set; }

        public ResultsBrowserForm(TestResultDatabase db, ExcelReader excelReader, TestEngine engine, MainForm mainForm)
            : this(db, excelReader, engine, mainForm, null, null)
        {
        }

        public ResultsBrowserForm(TestResultDatabase db, ExcelReader excelReader, TestEngine engine, MainForm mainForm,
            string initialOrg, string initialSheet)
        {
            _db = db;
            _excelReader = excelReader;
            _engine = engine;
            _mainForm = mainForm;
            BuildUi();
            LoadOrgList();
            // 初期団体を指定されていれば選択
            if (!string.IsNullOrEmpty(initialOrg))
            {
                for (int i = 0; i < _cmbOrg.Items.Count; i++)
                {
                    if (string.Equals(_cmbOrg.Items[i] as string, initialOrg, StringComparison.Ordinal))
                    {
                        _cmbOrg.SelectedIndex = i;
                        break;
                    }
                }
            }
            // 初期シートを指定されていれば選択 (LoadSheetList は団体変更イベントで実施済)
            if (!string.IsNullOrEmpty(initialSheet))
            {
                for (int i = 0; i < _cmbSheet.Items.Count; i++)
                {
                    if (string.Equals(_cmbSheet.Items[i] as string, initialSheet, StringComparison.Ordinal))
                    {
                        _cmbSheet.SelectedIndex = i;
                        break;
                    }
                }
            }
            DoSearch();
        }

        private void BuildUi()
        {
            this.Text = "テスト結果照会";
            this.Width = 1200;
            this.Height = 600;
            this.StartPosition = FormStartPosition.CenterParent;

            var pnlTop = new Panel { Dock = DockStyle.Top, Height = 80 };

            var lblOrg = new Label { Text = "団体:", Left = 10, Top = 15, Width = 40 };
            _cmbOrg = new ComboBox { Left = 55, Top = 12, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbOrg.SelectedIndexChanged += (s, e) => { LoadSheetList(); DoSearch(); };
            var lblSheet = new Label { Text = "シート:", Left = 270, Top = 15, Width = 50 };
            _cmbSheet = new ComboBox { Left = 325, Top = 12, Width = 220, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbSheet.SelectedIndexChanged += (s, e) => DoSearch();
            var lblNo = new Label { Text = "ケースNo:", Left = 555, Top = 15, Width = 65 };
            _txtTestNo = new TextBox { Left = 625, Top = 12, Width = 100 };
            _txtTestNo.TextChanged += (s, e) => DoSearch();
            var lblResult = new Label { Text = "結果:", Left = 735, Top = 15, Width = 40 };
            _cmbResult = new ComboBox { Left = 775, Top = 12, Width = 80, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbResult.Items.AddRange(new object[] { "全て", "Pass", "Fail" });
            _cmbResult.SelectedIndex = 0;
            _cmbResult.SelectedIndexChanged += (s, e) => DoSearch();
            _btnEdit = new Button { Text = "投入データ編集", Left = 860, Top = 10, Width = 110 };
            _btnEdit.Click += (s, e) => DoEdit();
            _btnDelete = new Button { Text = "選択行を削除", Left = 1060, Top = 10, Width = 100, BackColor = Color.MistyRose };
            _btnDelete.Click += (s, e) => DoDelete();

            _btnRerunFails = new Button { Text = "シート内Fail再テスト", Left = 325, Top = 45, Width = 180, BackColor = Color.LightCoral };
            _btnRerunFails.Click += (s, e) => DoRerunFails();
            _btnClose = new Button { Text = "閉じる", Left = 10, Top = 45, Width = 80 };
            _btnClose.Click += (s, e) => this.Close();
            _lblCount = new Label { Text = "0件", Left = 520, Top = 50, Width = 300 };

            pnlTop.Controls.AddRange(new Control[] {
                lblOrg, _cmbOrg, lblSheet, _cmbSheet, lblNo, _txtTestNo,
                lblResult, _cmbResult,
                _btnEdit, _btnDelete,
                _btnRerunFails, _btnClose, _lblCount });

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = true,
                AutoGenerateColumns = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
            };
            _grid.CellDoubleClick += (s, e) => { if (e.RowIndex >= 0) DoEdit(); };
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Id", HeaderText = "ID", Width = 60 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Org", HeaderText = "団体", Width = 120 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Sheet", HeaderText = "シート", Width = 140 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "TestNo", HeaderText = "ケースNo", Width = 130 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Cat", HeaderText = "カテゴリ", Width = 100 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "NA", HeaderText = "正/異", Width = 50 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Item", HeaderText = "対象項目", Width = 120 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Pass", HeaderText = "結果", Width = 60 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Edited", HeaderText = "編集", Width = 50 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Actual", HeaderText = "実結果", Width = 200 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Exec", HeaderText = "実行日時", Width = 140 });
            // 順序が重要: Fill (grid) を先に Add し、その上に Top (pnlTop) を Add する
            this.Controls.Add(_grid);
            this.Controls.Add(pnlTop);
        }

        private void LoadOrgList()
        {
            try
            {
                _cmbOrg.Items.Clear();
                _cmbOrg.Items.Add("");
                foreach (var o in _db.GetOrganizationList()) _cmbOrg.Items.Add(o);
                if (_cmbOrg.Items.Count > 0) _cmbOrg.SelectedIndex = 0;
                LoadSheetList();
            }
            catch { }
        }

        private void LoadSheetList()
        {
            try
            {
                _cmbSheet.Items.Clear();
                _cmbSheet.Items.Add("");
                foreach (var s in _db.GetSheetNameList(_cmbOrg.Text ?? "")) _cmbSheet.Items.Add(s);
                if (_cmbSheet.Items.Count > 0) _cmbSheet.SelectedIndex = 0;
            }
            catch { }
        }

        private void DoSearch()
        {
            try
            {
                var list = _db.QueryResults(_cmbOrg.Text, _cmbSheet.Text, _txtTestNo.Text);
                string resultFilter = _cmbResult != null ? (_cmbResult.SelectedItem as string ?? "全て") : "全て";
                if (resultFilter == "Pass") list = list.FindAll(x => x.IsPass);
                else if (resultFilter == "Fail") list = list.FindAll(x => !x.IsPass);
                // 選択ID を保持
                long? prevSelectedId = null;
                if (_grid.SelectedRows.Count == 1)
                {
                    long pid;
                    if (long.TryParse(Convert.ToString(_grid.SelectedRows[0].Cells["Id"].Value), out pid)) prevSelectedId = pid;
                }
                _grid.Rows.Clear();
                foreach (var r in list)
                {
                    int idx = _grid.Rows.Add(r.Id, r.Organization, r.SheetName, r.TestCaseNo,
                        r.Category, r.NormalOrAbnormal, r.TargetItem,
                        r.IsPass ? "Pass" : "Fail",
                        r.IsEdited ? "編集済" : "",
                        r.ActualResult,
                        r.ExecutedAt.ToString("yyyy/MM/dd HH:mm:ss"));
                    if (r.IsEdited)
                    {
                        _grid.Rows[idx].Cells["Edited"].Style.BackColor = Color.LightSkyBlue;
                    }
                }
                _lblCount.Text = string.Format("{0}件", list.Count);
                // 選択行の復元
                if (prevSelectedId.HasValue)
                {
                    _grid.ClearSelection();
                    foreach (DataGridViewRow row in _grid.Rows)
                    {
                        long rid;
                        if (long.TryParse(Convert.ToString(row.Cells["Id"].Value), out rid) && rid == prevSelectedId.Value)
                        {
                            row.Selected = true;
                            _grid.CurrentCell = row.Cells[0];
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("検索エラー: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private long? GetSelectedSingleId()
        {
            if (_grid.SelectedRows.Count != 1)
            {
                MessageBox.Show("1行だけ選択してください。", "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return null;
            }
            long id;
            if (long.TryParse(Convert.ToString(_grid.SelectedRows[0].Cells["Id"].Value), out id)) return id;
            return null;
        }

        private void DoEdit()
        {
            var idn = GetSelectedSingleId();
            if (idn == null) return;
            long id = idn.Value;
            try
            {
                var rec = _db.GetResultById(id);
                if (rec == null) { MessageBox.Show("レコードが見つかりません。"); return; }
                Dictionary<string, string> values;
                try { values = JsonConvert.DeserializeObject<Dictionary<string, string>>(rec.InputValues ?? "{}") ?? new Dictionary<string, string>(); }
                catch { values = new Dictionary<string, string>(); }

                using (var dlg = new EditInputsDialog(rec.TestCaseNo, values, rec.NormalOrAbnormal, rec.ExpectedResult, rec.TargetItem, rec))
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        string json = JsonConvert.SerializeObject(dlg.Result);
                        _db.UpdateInputAndExpectedById(id, json, dlg.NormalOrAbnormal, dlg.ExpectedResult, dlg.PaymentDate);
                        DoSearch();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("編集エラー: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DoRerunFails()
        {
            if (string.IsNullOrEmpty(_cmbSheet.Text))
            {
                MessageBox.Show("シートを選択してください。", "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var failIds = new List<long>();
            foreach (DataGridViewRow row in _grid.Rows)
            {
                var passVal = Convert.ToString(row.Cells["Pass"].Value);
                if (passVal != "Fail") continue;
                long id;
                if (long.TryParse(Convert.ToString(row.Cells["Id"].Value), out id)) failIds.Add(id);
            }
            if (failIds.Count == 0)
            {
                MessageBox.Show("Failの結果はありません。", "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var dlg = MessageBox.Show(
                string.Format("シート '{0}' のFail {1}件 を再テストします。\n(団体選択から自動で遷移します)\n\n続行しますか?", _cmbSheet.Text, failIds.Count),
                "Fail再テスト確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (dlg != DialogResult.Yes) return;
            PendingRerunIds = failIds;
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private void DoDelete()
        {
            if (_grid.SelectedRows.Count == 0)
            {
                MessageBox.Show("削除する行を選択してください。", "情報", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var ids = new List<long>();
            foreach (DataGridViewRow row in _grid.SelectedRows)
            {
                long id;
                if (long.TryParse(Convert.ToString(row.Cells["Id"].Value), out id)) ids.Add(id);
            }
            if (ids.Count == 0) return;
            var dlg = MessageBox.Show(
                string.Format("{0}件の結果を削除します。よろしいですか?", ids.Count),
                "削除確認", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dlg != DialogResult.Yes) return;
            try
            {
                int n = _db.DeleteResultsByIds(ids);
                MessageBox.Show(string.Format("{0}件削除しました。", n), "完了", MessageBoxButtons.OK, MessageBoxIcon.Information);
                DoSearch();
            }
            catch (Exception ex)
            {
                MessageBox.Show("削除エラー: " + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    /// <summary>
    /// 投入データ編集ダイアログ
    /// </summary>
    internal class EditInputsDialog : Form
    {
        private DataGridView _grid;
        private ComboBox _cmbNormal;
        private TextBox _txtExpected;
        private Label _lblExpected;
        private TextBox _txtPaymentDate;
        public Dictionary<string, string> Result { get; private set; }
        public string NormalOrAbnormal { get; private set; }
        public string ExpectedResult { get; private set; }
        public string PaymentDate { get; private set; }

        public EditInputsDialog(string caseNo, Dictionary<string, string> values, string normalOrAbnormal, string expectedResult, string targetItem, AutoTestRunner.Services.TestResultRecord rec)
        {
            this.Text = "投入データ編集 - " + caseNo;
            this.Width = 720;
            this.Height = 830;
            this.StartPosition = FormStartPosition.CenterParent;

            // 上部: テストケース情報 + 前回結果 + 対象項目 + 想定結果の編集
            var pnlTop = new Panel { Dock = DockStyle.Top, Height = 360 };

            // ---- テストケース情報 ----
            int y = 8;
            var lblCaseHdr = new Label { Text = "■ テストケース情報", Left = 10, Top = y, Width = 300, Height = 18, Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold) };
            y += 22;
            string caseInfo = string.Format(
                "ケースNo: {0}    シート: {1}    カテゴリ: {2}    正/異: {3}\r\n対象No: {4}    対象項目: {5}\r\nチェック内容: {6}",
                rec != null ? rec.TestCaseNo : caseNo,
                rec != null ? rec.SheetName : "",
                rec != null ? rec.Category : "",
                rec != null ? rec.NormalOrAbnormal : normalOrAbnormal,
                rec != null ? rec.TargetNo : "",
                rec != null ? rec.TargetItem : (targetItem ?? ""),
                rec != null ? rec.CheckContent : "");
            var lblCaseInfo = new Label { Left = 20, Top = y, Width = 680, Height = 56, Text = caseInfo };
            y += 62;

            // ---- 前回結果 ----
            var lblPrevHdr = new Label { Text = "■ 前回テスト結果", Left = 10, Top = y, Width = 300, Height = 18, Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold) };
            y += 22;
            string prevResult = "Pass";
            Color prevColor = Color.DarkGreen;
            if (rec != null && !rec.IsPass) { prevResult = "Fail"; prevColor = Color.Red; }
            var lblPrevPass = new Label { Left = 20, Top = y, Width = 80, Height = 18, Text = "結果: " + prevResult, ForeColor = prevColor, Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold) };
            var lblPrevTime = new Label { Left = 110, Top = y, Width = 280, Height = 18, Text = rec != null ? "実行: " + rec.ExecutedAt.ToString("yyyy/MM/dd HH:mm:ss") : "" };
            y += 22;
            var lblPrevExpHdr = new Label { Left = 20, Top = y + 2, Width = 60, Height = 18, Text = "想定:" };
            var txtPrevExp = new TextBox { Left = 90, Top = y, Width = 600, Height = 36, Multiline = true, ReadOnly = true, BackColor = Color.WhiteSmoke, ScrollBars = ScrollBars.Vertical, Text = rec != null ? (rec.ExpectedResult ?? "") : "" };
            y += 40;
            var lblPrevActHdr = new Label { Left = 20, Top = y + 2, Width = 60, Height = 18, Text = "実結果:" };
            var txtPrevAct = new TextBox { Left = 90, Top = y, Width = 600, Height = 36, Multiline = true, ReadOnly = true, BackColor = Color.WhiteSmoke, ScrollBars = ScrollBars.Vertical, Text = rec != null ? (rec.ActualResult ?? "") : "" };
            y += 46;

            // ---- 編集領域 ----
            var lblEditHdr = new Label { Text = "■ 編集", Left = 10, Top = y, Width = 300, Height = 18, Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold) };
            y += 22;
            var lblTarget = new Label { Text = "対象項目:", Left = 20, Top = y + 2, Width = 70, Height = 18 };
            var lblTargetValue = new Label
            {
                Left = 95, Top = y + 2, Width = 600, Height = 18,
                Text = string.IsNullOrEmpty(targetItem) ? "(未設定)" : targetItem,
                ForeColor = Color.DarkBlue, Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold)
            };
            y += 24;
            var lblNa = new Label { Text = "想定結果:", Left = 20, Top = y + 3, Width = 70, Height = 18 };
            _cmbNormal = new ComboBox { Left = 95, Top = y, Width = 100, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbNormal.Items.AddRange(new object[] { "正常系", "異常系" });
            _cmbNormal.SelectedItem = (normalOrAbnormal == "異常系") ? "異常系" : "正常系";
            _cmbNormal.SelectedIndexChanged += (s, e) => UpdateExpectedEnabled();
            _lblExpected = new Label { Text = "エラー内容:", Left = 210, Top = y + 3, Width = 80, Height = 18 };
            _txtExpected = new TextBox { Left = 290, Top = y, Width = 400, Multiline = true, Height = 26, ScrollBars = ScrollBars.Vertical, Text = expectedResult ?? "" };
            y += 32;
            var lblPay = new Label { Text = "公金日:", Left = 20, Top = y + 3, Width = 60, Height = 18 };
            _txtPaymentDate = new TextBox { Left = 95, Top = y, Width = 150, Text = rec != null ? (rec.PaymentDate ?? "") : "" };
            var lblPayHint = new Label { Left = 255, Top = y + 3, Width = 440, Height = 18, Text = "(例: 2027/10/02) ※再テスト時の団体行選択に使用", ForeColor = Color.Gray };
            y += 30;
            pnlTop.Height = y + 4;
            pnlTop.Controls.AddRange(new Control[] {
                lblCaseHdr, lblCaseInfo,
                lblPrevHdr, lblPrevPass, lblPrevTime, lblPrevExpHdr, txtPrevExp, lblPrevActHdr, txtPrevAct,
                lblEditHdr, lblTarget, lblTargetValue, lblNa, _cmbNormal, _lblExpected, _txtExpected,
                lblPay, _txtPaymentDate, lblPayHint });

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoGenerateColumns = false,
                RowHeadersVisible = false
            };
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Field", HeaderText = "項目名", Width = 220 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Value", HeaderText = "値", Width = 360 });
            foreach (var kv in values)
            {
                int idx = _grid.Rows.Add(kv.Key, kv.Value);
                if (!string.IsNullOrEmpty(targetItem) && kv.Key == targetItem)
                {
                    _grid.Rows[idx].DefaultCellStyle.BackColor = Color.LightYellow;
                    _grid.Rows[idx].DefaultCellStyle.Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold);
                }
            }

            var pnl = new Panel { Dock = DockStyle.Bottom, Height = 50 };
            var btnOk = new Button { Text = "保存", Left = 410, Top = 10, Width = 90, DialogResult = DialogResult.OK };
            btnOk.Click += (s, e) =>
            {
                Result = Collect();
                NormalOrAbnormal = _cmbNormal.SelectedItem as string ?? "正常系";
                ExpectedResult = _txtExpected.Text ?? "";
                PaymentDate = _txtPaymentDate.Text ?? "";
            };
            var btnCancel = new Button { Text = "キャンセル", Left = 510, Top = 10, Width = 90, DialogResult = DialogResult.Cancel };
            pnl.Controls.Add(btnOk);
            pnl.Controls.Add(btnCancel);

            // 順序: Fill→Bottom→Top
            this.Controls.Add(_grid);
            this.Controls.Add(pnl);
            this.Controls.Add(pnlTop);
            this.AcceptButton = btnOk;
            this.CancelButton = btnCancel;
            UpdateExpectedEnabled();
        }

        private void UpdateExpectedEnabled()
        {
            bool isAbnormal = (_cmbNormal.SelectedItem as string) == "異常系";
            _txtExpected.Enabled = isAbnormal;
            _lblExpected.Enabled = isAbnormal;
        }

        private Dictionary<string, string> Collect()
        {
            var d = new Dictionary<string, string>();
            foreach (DataGridViewRow row in _grid.Rows)
            {
                if (row.IsNewRow) continue;
                var k = Convert.ToString(row.Cells["Field"].Value);
                var v = Convert.ToString(row.Cells["Value"].Value);
                if (string.IsNullOrEmpty(k)) continue;
                d[k] = v ?? "";
            }
            return d;
        }
    }
}
