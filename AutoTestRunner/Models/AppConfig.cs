using System.Collections.Generic;
using System.IO;
using Newtonsoft.Json;

namespace AutoTestRunner.Models
{
    /// <summary>
    /// 事前登録ユーザーアカウント
    /// </summary>
    public class UserAccount
    {
        public string Label { get; set; }
        public string LoginId { get; set; }
        public string Password { get; set; }

        public UserAccount() { Label = ""; LoginId = ""; Password = ""; }

        public override string ToString()
        {
            if (!string.IsNullOrEmpty(Label)) return Label + " (" + LoginId + ")";
            return LoginId ?? "";
        }
    }

    // ============================================================================
    // 【設定ファイル仕様】
    //
    // ■ ファイル: appsettings.json (実行ディレクトリ直下)
    //
    // ■ SOCKSプロキシ設定
    //   ・UseSocksProxy / SocksProxyHost / SocksProxyPort は設定ファイルに保持
    //   ・UIには表示しない（画面からは削除済み）
    //   ・プロキシ有効/無効はコンピュータ名で自動判定:
    //     Environment.MachineName == "tsr-new" → 有効、それ以外 → 無効
    //
    // ■ TargetOrganization
    //   ・最後に選択した団体名を保持
    //   ・次回起動時にプルダウンの初期選択に使用
    // ============================================================================
    /// <summary>
    /// appsettings.json から読み込むアプリケーション設定
    /// </summary>
    public class AppConfig
    {
        public string LoginUrl { get; set; }
        public string LoginId { get; set; }
        public string Password { get; set; }
        public bool UseSocksProxy { get; set; }
        public string SocksProxyHost { get; set; }
        public int SocksProxyPort { get; set; }
        public string TargetOrganization { get; set; }
        public string TestDataExcelPath { get; set; }
        public string TestResultOutputDir { get; set; }
        public int DefaultWaitMs { get; set; }
        public List<UserAccount> UserAccounts { get; set; }
        public string SelectedUserAccountLabel { get; set; }

        public AppConfig()
        {
            UserAccounts = new List<UserAccount>();
            SelectedUserAccountLabel = "";
            LoginUrl = "";
            LoginId = "";
            Password = "";
            UseSocksProxy = true;
            SocksProxyHost = "127.0.0.1";
            SocksProxyPort = 8080;
            TargetOrganization = "";
            TestDataExcelPath = "";
            TestResultOutputDir = "TestResults";
            DefaultWaitMs = 3000;
        }

        /// <summary>
        /// JSONファイルから設定を読み込む
        /// </summary>
        public static AppConfig Load(string path)
        {
            if (!File.Exists(path))
            {
                return new AppConfig();
            }
            string json = File.ReadAllText(path);
            AppConfig config = JsonConvert.DeserializeObject<AppConfig>(json);
            if (config == null) config = new AppConfig();
            if (config.UserAccounts == null) config.UserAccounts = new List<UserAccount>();
            return config;
        }

        /// <summary>
        /// JSONファイルに設定を保存
        /// </summary>
        public void Save(string path)
        {
            string json = JsonConvert.SerializeObject(this, Formatting.Indented);
            File.WriteAllText(path, json);
        }
    }
}
