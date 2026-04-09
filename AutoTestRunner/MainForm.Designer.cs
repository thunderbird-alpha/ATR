namespace AutoTestRunner
{
    partial class MainForm
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.panelLeft = new System.Windows.Forms.Panel();
            this.txtLog = new System.Windows.Forms.RichTextBox();
            this.splitterLog = new System.Windows.Forms.Splitter();
            this.panelResults = new System.Windows.Forms.Panel();
            this.dgvResults = new System.Windows.Forms.DataGridView();
            this.colNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colTestCase = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colSheet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colExpected = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colActual = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colPass = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.grpExec = new System.Windows.Forms.GroupBox();
            this.lblSheet = new System.Windows.Forms.Label();
            this.cmbSheet = new System.Windows.Forms.ComboBox();
            this.btnLogin = new System.Windows.Forms.Button();
            this.btnRunSheet = new System.Windows.Forms.Button();
            this.btnStop = new System.Windows.Forms.Button();
            this.btnExport = new System.Windows.Forms.Button();
            this.progressBar = new System.Windows.Forms.ProgressBar();
            this.lblStatus = new System.Windows.Forms.Label();
            this.grpSettings = new System.Windows.Forms.GroupBox();
            this.lblUrl = new System.Windows.Forms.Label();
            this.txtUrl = new System.Windows.Forms.TextBox();
            this.lblLoginId = new System.Windows.Forms.Label();
            this.txtLoginId = new System.Windows.Forms.TextBox();
            this.lblPassword = new System.Windows.Forms.Label();
            this.txtPassword = new System.Windows.Forms.TextBox();
            this.lblExcelPath = new System.Windows.Forms.Label();
            this.txtExcelPath = new System.Windows.Forms.TextBox();
            this.btnBrowseExcel = new System.Windows.Forms.Button();
            this.btnSvConfirm = new System.Windows.Forms.Button();
            this.lblOrganization = new System.Windows.Forms.Label();
            this.cmbOrganization = new System.Windows.Forms.ComboBox();
            this.splitterMain = new System.Windows.Forms.Splitter();
            this.webView = new Microsoft.Web.WebView2.WinForms.WebView2();
            this.panelLeft.SuspendLayout();
            this.panelResults.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvResults)).BeginInit();
            this.grpExec.SuspendLayout();
            this.grpSettings.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.webView)).BeginInit();
            this.SuspendLayout();
            // 
            // panelLeft
            // 
            this.panelLeft.Controls.Add(this.txtLog);
            this.panelLeft.Controls.Add(this.splitterLog);
            this.panelLeft.Controls.Add(this.panelResults);
            this.panelLeft.Controls.Add(this.grpExec);
            this.panelLeft.Controls.Add(this.grpSettings);
            this.panelLeft.Dock = System.Windows.Forms.DockStyle.Left;
            this.panelLeft.Location = new System.Drawing.Point(0, 0);
            this.panelLeft.Name = "panelLeft";
            this.panelLeft.Size = new System.Drawing.Size(520, 738);
            this.panelLeft.TabIndex = 2;
            // 
            // txtLog
            // 
            this.txtLog.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(30)))), ((int)(((byte)(30)))), ((int)(((byte)(30)))));
            this.txtLog.Dock = System.Windows.Forms.DockStyle.Fill;
            this.txtLog.Font = new System.Drawing.Font("Consolas", 10F);
            this.txtLog.ForeColor = System.Drawing.Color.White;
            this.txtLog.Location = new System.Drawing.Point(0, 397);
            this.txtLog.Name = "txtLog";
            this.txtLog.ReadOnly = true;
            this.txtLog.Size = new System.Drawing.Size(520, 150);
            this.txtLog.TabIndex = 0;
            this.txtLog.Text = "";
            // 
            // splitterLog
            // 
            this.splitterLog.BackColor = System.Drawing.SystemColors.ControlDark;
            this.splitterLog.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.splitterLog.Location = new System.Drawing.Point(0, 547);
            this.splitterLog.Name = "splitterLog";
            this.splitterLog.Size = new System.Drawing.Size(520, 6);
            this.splitterLog.TabIndex = 1;
            this.splitterLog.TabStop = false;
            // 
            // panelResults
            // 
            this.panelResults.Controls.Add(this.dgvResults);
            this.panelResults.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.panelResults.Location = new System.Drawing.Point(0, 553);
            this.panelResults.Name = "panelResults";
            this.panelResults.Size = new System.Drawing.Size(520, 185);
            this.panelResults.TabIndex = 2;
            // 
            // dgvResults
            // 
            this.dgvResults.AllowUserToAddRows = false;
            this.dgvResults.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvResults.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.colNo,
            this.colTestCase,
            this.colSheet,
            this.colExpected,
            this.colActual,
            this.colPass});
            this.dgvResults.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dgvResults.Location = new System.Drawing.Point(0, 0);
            this.dgvResults.Name = "dgvResults";
            this.dgvResults.ReadOnly = true;
            this.dgvResults.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvResults.Size = new System.Drawing.Size(520, 185);
            this.dgvResults.TabIndex = 0;
            // 
            // colNo
            // 
            this.colNo.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colNo.HeaderText = "No";
            this.colNo.Name = "colNo";
            this.colNo.ReadOnly = true;
            this.colNo.Width = 45;
            // 
            // colTestCase
            // 
            this.colTestCase.HeaderText = "テストケース";
            this.colTestCase.Name = "colTestCase";
            this.colTestCase.ReadOnly = true;
            // 
            // colSheet
            // 
            this.colSheet.HeaderText = "シート";
            this.colSheet.Name = "colSheet";
            this.colSheet.ReadOnly = true;
            // 
            // colExpected
            // 
            this.colExpected.HeaderText = "期待結果";
            this.colExpected.Name = "colExpected";
            this.colExpected.ReadOnly = true;
            // 
            // colActual
            // 
            this.colActual.HeaderText = "実際の結果";
            this.colActual.Name = "colActual";
            this.colActual.ReadOnly = true;
            // 
            // colPass
            // 
            this.colPass.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colPass.HeaderText = "合否";
            this.colPass.Name = "colPass";
            this.colPass.ReadOnly = true;
            this.colPass.Width = 55;
            // 
            // grpExec
            // 
            this.grpExec.Controls.Add(this.lblOrganization);
            this.grpExec.Controls.Add(this.cmbOrganization);
            this.grpExec.Controls.Add(this.lblSheet);
            this.grpExec.Controls.Add(this.cmbSheet);
            this.grpExec.Controls.Add(this.btnLogin);
            this.grpExec.Controls.Add(this.btnSvConfirm);
            this.grpExec.Controls.Add(this.btnRunSheet);
            this.grpExec.Controls.Add(this.btnStop);
            this.grpExec.Controls.Add(this.btnExport);
            this.grpExec.Controls.Add(this.progressBar);
            this.grpExec.Controls.Add(this.lblStatus);
            this.grpExec.Dock = System.Windows.Forms.DockStyle.Top;
            this.grpExec.Font = new System.Drawing.Font("Yu Gothic UI", 10F);
            this.grpExec.Location = new System.Drawing.Point(0, 180);
            this.grpExec.Name = "grpExec";
            this.grpExec.Size = new System.Drawing.Size(520, 232);
            this.grpExec.TabIndex = 3;
            this.grpExec.TabStop = false;
            this.grpExec.Text = "テスト実行";
            //
            // btnLogin (1行目: 最上部)
            //
            this.btnLogin.Location = new System.Drawing.Point(16, 25);
            this.btnLogin.Name = "btnLogin";
            this.btnLogin.Size = new System.Drawing.Size(100, 30);
            this.btnLogin.TabIndex = 0;
            this.btnLogin.Text = "ログイン";
            this.btnLogin.Click += new System.EventHandler(this.btnLogin_Click);
            //
            // lblOrganization (2行目)
            //
            this.lblOrganization.AutoSize = true;
            this.lblOrganization.Location = new System.Drawing.Point(16, 65);
            this.lblOrganization.Name = "lblOrganization";
            this.lblOrganization.Size = new System.Drawing.Size(60, 19);
            this.lblOrganization.TabIndex = 20;
            this.lblOrganization.Text = "団体選択:";
            //
            // cmbOrganization (2行目)
            //
            this.cmbOrganization.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cmbOrganization.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbOrganization.Enabled = false;
            this.cmbOrganization.Location = new System.Drawing.Point(120, 62);
            this.cmbOrganization.Name = "cmbOrganization";
            this.cmbOrganization.Size = new System.Drawing.Size(290, 25);
            this.cmbOrganization.TabIndex = 21;
            //
            //
            // lblSheet (3行目)
            //
            this.lblSheet.AutoSize = true;
            this.lblSheet.Location = new System.Drawing.Point(16, 100);
            this.lblSheet.Name = "lblSheet";
            this.lblSheet.Size = new System.Drawing.Size(74, 19);
            this.lblSheet.TabIndex = 1;
            this.lblSheet.Text = "テストシート:";
            //
            // cmbSheet (3行目)
            //
            this.cmbSheet.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cmbSheet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbSheet.Location = new System.Drawing.Point(120, 97);
            this.cmbSheet.Name = "cmbSheet";
            this.cmbSheet.Size = new System.Drawing.Size(380, 25);
            this.cmbSheet.TabIndex = 2;
            //
            // btnSvConfirm (4行目)
            //
            this.btnSvConfirm.Location = new System.Drawing.Point(16, 135);
            this.btnSvConfirm.Name = "btnSvConfirm";
            this.btnSvConfirm.Size = new System.Drawing.Size(120, 30);
            this.btnSvConfirm.TabIndex = 3;
            this.btnSvConfirm.Text = "帳票判定SV確認";
            this.btnSvConfirm.Click += new System.EventHandler(this.btnSvConfirm_Click);
            //
            // btnRunSheet (4行目)
            //
            this.btnRunSheet.Location = new System.Drawing.Point(146, 135);
            this.btnRunSheet.Name = "btnRunSheet";
            this.btnRunSheet.Size = new System.Drawing.Size(100, 30);
            this.btnRunSheet.TabIndex = 4;
            this.btnRunSheet.Text = "テスト実行";
            this.btnRunSheet.Click += new System.EventHandler(this.btnRunSheet_Click);
            //
            // btnStop (4行目)
            //
            this.btnStop.Enabled = false;
            this.btnStop.Location = new System.Drawing.Point(256, 135);
            this.btnStop.Name = "btnStop";
            this.btnStop.Size = new System.Drawing.Size(70, 30);
            this.btnStop.TabIndex = 5;
            this.btnStop.Text = "中断";
            this.btnStop.Click += new System.EventHandler(this.btnStop_Click);
            //
            // btnExport (4行目)
            //
            this.btnExport.Location = new System.Drawing.Point(336, 135);
            this.btnExport.Name = "btnExport";
            this.btnExport.Size = new System.Drawing.Size(110, 30);
            this.btnExport.TabIndex = 6;
            this.btnExport.Text = "レポート出力";
            this.btnExport.Click += new System.EventHandler(this.btnExport_Click);
            //
            // progressBar
            //
            this.progressBar.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.progressBar.Location = new System.Drawing.Point(16, 177);
            this.progressBar.Name = "progressBar";
            this.progressBar.Size = new System.Drawing.Size(486, 18);
            this.progressBar.TabIndex = 7;
            //
            // lblStatus
            //
            this.lblStatus.AutoSize = true;
            this.lblStatus.Location = new System.Drawing.Point(16, 203);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(65, 19);
            this.lblStatus.TabIndex = 8;
            this.lblStatus.Text = "準備完了";
            // 
            // grpSettings
            // 
            this.grpSettings.Controls.Add(this.lblUrl);
            this.grpSettings.Controls.Add(this.txtUrl);
            this.grpSettings.Controls.Add(this.lblLoginId);
            this.grpSettings.Controls.Add(this.txtLoginId);
            this.grpSettings.Controls.Add(this.lblPassword);
            this.grpSettings.Controls.Add(this.txtPassword);
            this.grpSettings.Controls.Add(this.lblExcelPath);
            this.grpSettings.Controls.Add(this.txtExcelPath);
            this.grpSettings.Controls.Add(this.btnBrowseExcel);
            this.grpSettings.Dock = System.Windows.Forms.DockStyle.Top;
            this.grpSettings.Font = new System.Drawing.Font("Yu Gothic UI", 10F);
            this.grpSettings.Location = new System.Drawing.Point(0, 0);
            this.grpSettings.Name = "grpSettings";
            this.grpSettings.Padding = new System.Windows.Forms.Padding(10, 9, 10, 9);
            this.grpSettings.Size = new System.Drawing.Size(520, 175);
            this.grpSettings.TabIndex = 4;
            this.grpSettings.TabStop = false;
            this.grpSettings.Text = "接続設定";
            // 
            // lblUrl
            // 
            this.lblUrl.AutoSize = true;
            this.lblUrl.Location = new System.Drawing.Point(16, 28);
            this.lblUrl.Name = "lblUrl";
            this.lblUrl.Size = new System.Drawing.Size(37, 19);
            this.lblUrl.TabIndex = 0;
            this.lblUrl.Text = "URL:";
            // 
            // txtUrl
            // 
            this.txtUrl.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtUrl.Location = new System.Drawing.Point(120, 25);
            this.txtUrl.Name = "txtUrl";
            this.txtUrl.Size = new System.Drawing.Size(380, 25);
            this.txtUrl.TabIndex = 1;
            // 
            // lblLoginId
            // 
            this.lblLoginId.AutoSize = true;
            this.lblLoginId.Location = new System.Drawing.Point(16, 63);
            this.lblLoginId.Name = "lblLoginId";
            this.lblLoginId.Size = new System.Drawing.Size(66, 19);
            this.lblLoginId.TabIndex = 2;
            this.lblLoginId.Text = "ログインID:";
            // 
            // txtLoginId
            // 
            this.txtLoginId.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtLoginId.Location = new System.Drawing.Point(120, 60);
            this.txtLoginId.Name = "txtLoginId";
            this.txtLoginId.Size = new System.Drawing.Size(380, 25);
            this.txtLoginId.TabIndex = 3;
            // 
            // lblPassword
            // 
            this.lblPassword.AutoSize = true;
            this.lblPassword.Location = new System.Drawing.Point(16, 98);
            this.lblPassword.Name = "lblPassword";
            this.lblPassword.Size = new System.Drawing.Size(63, 19);
            this.lblPassword.TabIndex = 4;
            this.lblPassword.Text = "パスワード:";
            // 
            // txtPassword
            // 
            this.txtPassword.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtPassword.Location = new System.Drawing.Point(120, 95);
            this.txtPassword.Name = "txtPassword";
            this.txtPassword.Size = new System.Drawing.Size(380, 25);
            this.txtPassword.TabIndex = 5;
            this.txtPassword.UseSystemPasswordChar = true;
            //
            // lblExcelPath
            //
            this.lblExcelPath.AutoSize = true;
            this.lblExcelPath.Location = new System.Drawing.Point(16, 137);
            this.lblExcelPath.Name = "lblExcelPath";
            this.lblExcelPath.Size = new System.Drawing.Size(76, 19);
            this.lblExcelPath.TabIndex = 11;
            this.lblExcelPath.Text = "テストデータ:";
            //
            // txtExcelPath
            //
            this.txtExcelPath.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtExcelPath.Location = new System.Drawing.Point(120, 134);
            this.txtExcelPath.Name = "txtExcelPath";
            this.txtExcelPath.ReadOnly = true;
            this.txtExcelPath.Size = new System.Drawing.Size(300, 25);
            this.txtExcelPath.TabIndex = 12;
            //
            // btnBrowseExcel
            //
            this.btnBrowseExcel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnBrowseExcel.Location = new System.Drawing.Point(430, 133);
            this.btnBrowseExcel.Name = "btnBrowseExcel";
            this.btnBrowseExcel.Size = new System.Drawing.Size(70, 27);
            this.btnBrowseExcel.TabIndex = 13;
            this.btnBrowseExcel.Text = "参照...";
            this.btnBrowseExcel.Click += new System.EventHandler(this.btnBrowseExcel_Click);
            //
            // splitterMain
            // 
            this.splitterMain.BackColor = System.Drawing.SystemColors.ControlDark;
            this.splitterMain.Location = new System.Drawing.Point(520, 0);
            this.splitterMain.MinExtra = 300;
            this.splitterMain.MinSize = 350;
            this.splitterMain.Name = "splitterMain";
            this.splitterMain.Size = new System.Drawing.Size(6, 738);
            this.splitterMain.TabIndex = 1;
            this.splitterMain.TabStop = false;
            // 
            // webView
            // 
            this.webView.AllowExternalDrop = true;
            this.webView.CreationProperties = null;
            this.webView.DefaultBackgroundColor = System.Drawing.Color.White;
            this.webView.Dock = System.Windows.Forms.DockStyle.Fill;
            this.webView.Location = new System.Drawing.Point(526, 0);
            this.webView.Name = "webView";
            this.webView.Size = new System.Drawing.Size(674, 738);
            this.webView.TabIndex = 0;
            this.webView.ZoomFactor = 1D;
            // 
            // MainForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 12F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1200, 738);
            this.Controls.Add(this.webView);
            this.Controls.Add(this.splitterMain);
            this.Controls.Add(this.panelLeft);
            this.MinimumSize = new System.Drawing.Size(700, 465);
            this.Name = "MainForm";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "税公金AI-OCR テスト自動実行";
            string icoPath = System.IO.Path.Combine(System.AppDomain.CurrentDomain.BaseDirectory, "app.ico");
            if (System.IO.File.Exists(icoPath))
            {
                this.Icon = new System.Drawing.Icon(icoPath);
            }
            this.panelLeft.ResumeLayout(false);
            this.panelResults.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvResults)).EndInit();
            this.grpExec.ResumeLayout(false);
            this.grpExec.PerformLayout();
            this.grpSettings.ResumeLayout(false);
            this.grpSettings.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.webView)).EndInit();
            this.ResumeLayout(false);

        }

        private System.Windows.Forms.Panel panelLeft;
        private System.Windows.Forms.Splitter splitterMain;
        private Microsoft.Web.WebView2.WinForms.WebView2 webView;
        private System.Windows.Forms.GroupBox grpSettings;
        private System.Windows.Forms.GroupBox grpExec;
        private System.Windows.Forms.Label lblUrl;
        private System.Windows.Forms.TextBox txtUrl;
        private System.Windows.Forms.Label lblLoginId;
        private System.Windows.Forms.TextBox txtLoginId;
        private System.Windows.Forms.Label lblPassword;
        private System.Windows.Forms.TextBox txtPassword;
        private System.Windows.Forms.Label lblSheet;
        private System.Windows.Forms.ComboBox cmbSheet;
        private System.Windows.Forms.Button btnLogin;
        private System.Windows.Forms.Button btnRunSheet;
        private System.Windows.Forms.Button btnStop;
        private System.Windows.Forms.Button btnExport;
        private System.Windows.Forms.ProgressBar progressBar;
        private System.Windows.Forms.Label lblStatus;
        private System.Windows.Forms.Panel panelResults;
        private System.Windows.Forms.Splitter splitterLog;
        private System.Windows.Forms.RichTextBox txtLog;
        private System.Windows.Forms.DataGridView dgvResults;
        private System.Windows.Forms.DataGridViewTextBoxColumn colNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn colTestCase;
        private System.Windows.Forms.DataGridViewTextBoxColumn colSheet;
        private System.Windows.Forms.DataGridViewTextBoxColumn colExpected;
        private System.Windows.Forms.DataGridViewTextBoxColumn colActual;
        private System.Windows.Forms.DataGridViewTextBoxColumn colPass;
        private System.Windows.Forms.Label lblExcelPath;
        private System.Windows.Forms.TextBox txtExcelPath;
        private System.Windows.Forms.Button btnBrowseExcel;
        private System.Windows.Forms.Button btnSvConfirm;
        private System.Windows.Forms.Label lblOrganization;
        private System.Windows.Forms.ComboBox cmbOrganization;
    }
}
