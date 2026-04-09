using System;
using System.Collections.Generic;
using System.Windows.Forms;
using AutoTestRunner.Models;

namespace AutoTestRunner
{
    /// <summary>
    /// 事前登録ユーザーアカウントの管理ダイアログ
    /// ラベル/ログインID/パスワードを複数登録・編集・削除できる
    /// </summary>
    public class UserAccountsDialog : Form
    {
        private DataGridView _grid;
        public List<UserAccount> Result { get; private set; }

        public UserAccountsDialog(List<UserAccount> accounts)
        {
            this.Text = "ログインアカウント管理";
            this.Width = 640;
            this.Height = 420;
            this.StartPosition = FormStartPosition.CenterParent;

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = true,
                AllowUserToDeleteRows = true,
                AutoGenerateColumns = false,
                RowHeadersVisible = true,
                SelectionMode = DataGridViewSelectionMode.RowHeaderSelect
            };
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Label", HeaderText = "表示名", Width = 180 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "LoginId", HeaderText = "ログインID", Width = 180 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Password", HeaderText = "パスワード", Width = 220 });

            if (accounts != null)
            {
                foreach (var a in accounts)
                {
                    _grid.Rows.Add(a.Label, a.LoginId, a.Password);
                }
            }

            var pnl = new Panel { Dock = DockStyle.Bottom, Height = 50 };
            var btnOk = new Button { Text = "保存", Left = 410, Top = 10, Width = 90, DialogResult = DialogResult.OK };
            btnOk.Click += (s, e) => { Result = Collect(); };
            var btnCancel = new Button { Text = "キャンセル", Left = 510, Top = 10, Width = 90, DialogResult = DialogResult.Cancel };
            pnl.Controls.Add(btnOk);
            pnl.Controls.Add(btnCancel);

            this.Controls.Add(_grid);
            this.Controls.Add(pnl);
            this.AcceptButton = btnOk;
            this.CancelButton = btnCancel;
        }

        private List<UserAccount> Collect()
        {
            var list = new List<UserAccount>();
            foreach (DataGridViewRow row in _grid.Rows)
            {
                if (row.IsNewRow) continue;
                var label = Convert.ToString(row.Cells["Label"].Value) ?? "";
                var id = Convert.ToString(row.Cells["LoginId"].Value) ?? "";
                var pw = Convert.ToString(row.Cells["Password"].Value) ?? "";
                if (string.IsNullOrEmpty(id) && string.IsNullOrEmpty(label)) continue;
                list.Add(new UserAccount { Label = label, LoginId = id, Password = pw });
            }
            return list;
        }
    }
}
