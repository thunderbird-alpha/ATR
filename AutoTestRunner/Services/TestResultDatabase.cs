using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【テスト結果DB仕様】
    //
    // ■ DBファイル: test_results.db（実行ディレクトリに自動作成）
    //
    // ■ テーブル構成
    //   test_runs: テスト実行単位の管理
    //     - run_id, organization, started_at, finished_at
    //     - excel_path, sheet_name, form_name, payment_date
    //     - total_cases, passed, failed, skipped
    //
    //   test_results: 個別テスト結果
    //     - id, run_id, organization, test_case_no, sheet_name
    //     - batch_seq_no_excel, batch_seq_no_actual
    //     - category, normal_or_abnormal, target_no, target_item, check_content
    //     - input_values (JSON文字列), expected_result, actual_result
    //     - is_pass, error_detail, cd_retry_result, cd_rewrite_note
    //     - executed_at, duration_ms
    //
    // ■ 団体と空文字の扱い
    //   ・GetOrganizationList(): WHERE organization <> '' （空文字を除外）
    //   ・GetResultsByOrganization(): WHERE organization=@org OR organization=''
    //     → 団体名が空のレコードも含めて取得（過去データの互換性確保）
    //   ・GetExistingTestCaseNos(): 同上
    //
    // ■ レポート出力時のフォールバック
    //   ・btnExport_Click で団体が未選択の場合、空文字でも検索する
    // ============================================================================
    /// <summary>
    /// テスト結果をSQLiteデータベースに記録するサービス
    /// 団体名 + テストケース番号の組み合わせで一意に管理する
    /// </summary>
    public class TestResultDatabase
    {
        private readonly string _dbPath;
        private readonly string _connectionString;

        public string DbPath { get { return _dbPath; } }

        public TestResultDatabase(string dbPath)
        {
            _dbPath = dbPath;
            _connectionString = string.Format("Data Source={0};Version=3;", dbPath);
            InitializeDatabase();
        }

        private void InitializeDatabase()
        {
            if (!File.Exists(_dbPath))
            {
                SQLiteConnection.CreateFile(_dbPath);
            }

            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"
                    CREATE TABLE IF NOT EXISTS test_runs (
                        run_id INTEGER PRIMARY KEY AUTOINCREMENT,
                        organization TEXT NOT NULL DEFAULT '',
                        started_at TEXT NOT NULL,
                        finished_at TEXT,
                        excel_file TEXT,
                        sheet_name TEXT,
                        form_name TEXT,
                        payment_date TEXT,
                        total_cases INTEGER DEFAULT 0,
                        passed INTEGER DEFAULT 0,
                        failed INTEGER DEFAULT 0,
                        skipped INTEGER DEFAULT 0
                    );
                    CREATE TABLE IF NOT EXISTS test_results (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        run_id INTEGER NOT NULL,
                        organization TEXT NOT NULL DEFAULT '',
                        test_case_no TEXT,
                        sheet_name TEXT,
                        form_name TEXT,
                        payment_date TEXT,
                        batch_seq_no_excel TEXT,
                        batch_seq_no_actual TEXT,
                        category TEXT,
                        normal_or_abnormal TEXT,
                        target_no TEXT,
                        target_item TEXT,
                        check_content TEXT,
                        input_values TEXT,
                        expected_result TEXT,
                        actual_result TEXT,
                        is_pass INTEGER,
                        error_detail TEXT,
                        cd_retry_result TEXT,
                        cd_rewrite_note TEXT,
                        executed_at TEXT,
                        duration_ms INTEGER,
                        FOREIGN KEY (run_id) REFERENCES test_runs(run_id)
                    );
                ";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                // 既存DBにカラムがない場合の安全な追加
                SafeAddColumn(conn, "test_runs", "organization", "TEXT NOT NULL DEFAULT ''");
                SafeAddColumn(conn, "test_results", "organization", "TEXT NOT NULL DEFAULT ''");
                SafeAddColumn(conn, "test_results", "cd_rewrite_note", "TEXT");
                SafeAddColumn(conn, "test_results", "is_edited", "INTEGER DEFAULT 0");

                // シート選択状態の永続化テーブル
                string sql2 = @"
                    CREATE TABLE IF NOT EXISTS sheet_selections (
                        organization TEXT NOT NULL,
                        sheet_name TEXT NOT NULL,
                        updated_at TEXT,
                        PRIMARY KEY (organization, sheet_name)
                    );
                ";
                using (var cmd = new SQLiteCommand(sql2, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                // 団体一覧キャッシュテーブル（前回ログイン時の一覧を保存）
                string sql3 = @"
                    CREATE TABLE IF NOT EXISTS cached_organizations (
                        name TEXT PRIMARY KEY,
                        updated_at TEXT
                    );
                ";
                using (var cmd = new SQLiteCommand(sql3, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                // テストデータ取り込みテーブル
                string sql4 = @"
                    CREATE TABLE IF NOT EXISTS imported_sheets (
                        organization TEXT NOT NULL,
                        sheet_name TEXT NOT NULL,
                        form_id TEXT,
                        check_type TEXT,
                        imported_at TEXT,
                        PRIMARY KEY (organization, sheet_name)
                    );
                    CREATE TABLE IF NOT EXISTS imported_test_cases (
                        organization TEXT NOT NULL,
                        test_case_no TEXT NOT NULL,
                        sheet_name TEXT NOT NULL,
                        form_name TEXT,
                        payment_date TEXT,
                        batch_seq_no TEXT,
                        category TEXT,
                        normal_or_abnormal TEXT,
                        target_no TEXT,
                        target_item TEXT,
                        check_content TEXT,
                        input_values TEXT,
                        expected_result TEXT,
                        imported_at TEXT,
                        PRIMARY KEY (organization, test_case_no)
                    );
                ";
                using (var cmd = new SQLiteCommand(sql4, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                // 公金日オーバーライドテーブル（シートごとの公金日変更を永続化）
                string sql5 = @"
                    CREATE TABLE IF NOT EXISTS payment_date_overrides (
                        organization TEXT NOT NULL,
                        sheet_name TEXT NOT NULL,
                        payment_date TEXT NOT NULL,
                        updated_at TEXT,
                        PRIMARY KEY (organization, sheet_name)
                    );
                ";
                using (var cmd = new SQLiteCommand(sql5, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ================================================
        // シート選択状態の永続化 (団体ごと)
        // ================================================

        /// <summary>
        /// 指定団体の保存済みシート選択を読み込む
        /// </summary>
        public List<string> LoadSelectedSheets(string organization)
        {
            var result = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = "SELECT sheet_name FROM sheet_selections WHERE organization=@org";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            result.Add(r.GetString(0));
                        }
                    }
                }
            }
            return result;
        }

        /// <summary>
        /// 指定団体のシート選択を上書き保存する
        /// </summary>
        public void SaveSelectedSheets(string organization, IEnumerable<string> sheetNames)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    using (var del = new SQLiteCommand("DELETE FROM sheet_selections WHERE organization=@org", conn, tx))
                    {
                        del.Parameters.AddWithValue("@org", organization ?? "");
                        del.ExecuteNonQuery();
                    }
                    if (sheetNames != null)
                    {
                        string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                        using (var ins = new SQLiteCommand(
                            "INSERT OR REPLACE INTO sheet_selections (organization, sheet_name, updated_at) VALUES (@org, @s, @u)",
                            conn, tx))
                        {
                            ins.Parameters.Add("@org", System.Data.DbType.String);
                            ins.Parameters.Add("@s", System.Data.DbType.String);
                            ins.Parameters.Add("@u", System.Data.DbType.String);
                            foreach (var s in sheetNames)
                            {
                                if (string.IsNullOrEmpty(s)) continue;
                                ins.Parameters["@org"].Value = organization ?? "";
                                ins.Parameters["@s"].Value = s;
                                ins.Parameters["@u"].Value = now;
                                ins.ExecuteNonQuery();
                            }
                        }
                    }
                    tx.Commit();
                }
            }
        }

        // ================================================
        // 団体一覧キャッシュ (ログイン時に保存、起動時に復元)
        // ================================================

        /// <summary>
        /// 前回ログイン時の団体一覧をDBに保存する（全件置換）
        /// </summary>
        public void SaveCachedOrganizations(List<string> names)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    using (var del = new SQLiteCommand("DELETE FROM cached_organizations", conn, tx))
                    {
                        del.ExecuteNonQuery();
                    }
                    if (names != null)
                    {
                        string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                        using (var ins = new SQLiteCommand(
                            "INSERT INTO cached_organizations (name, updated_at) VALUES (@n, @u)",
                            conn, tx))
                        {
                            ins.Parameters.Add("@n", System.Data.DbType.String);
                            ins.Parameters.Add("@u", System.Data.DbType.String);
                            foreach (var n in names)
                            {
                                if (string.IsNullOrEmpty(n)) continue;
                                ins.Parameters["@n"].Value = n;
                                ins.Parameters["@u"].Value = now;
                                ins.ExecuteNonQuery();
                            }
                        }
                    }
                    tx.Commit();
                }
            }
        }

        /// <summary>
        /// キャッシュ済みの団体一覧を取得する
        /// </summary>
        public List<string> GetCachedOrganizations()
        {
            var list = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "SELECT name FROM cached_organizations ORDER BY name", conn))
                {
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            return list;
        }

        // ================================================
        // テストデータ取り込み (Excel → DB)
        // ================================================

        /// <summary>
        /// 取り込みシートのメタデータを保存（INSERT OR REPLACE）
        /// </summary>
        public void SaveImportedSheet(string organization, string sheetName, string formId, string checkType)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"INSERT OR REPLACE INTO imported_sheets
                    (organization, sheet_name, form_id, check_type, imported_at)
                    VALUES (@org, @sn, @fid, @ct, @at)";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    cmd.Parameters.AddWithValue("@fid", formId ?? "");
                    cmd.Parameters.AddWithValue("@ct", checkType ?? "");
                    cmd.Parameters.AddWithValue("@at", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 取り込み済みシート一覧を返す
        /// </summary>
        public List<string> GetImportedSheetNames(string organization)
        {
            var list = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = "SELECT sheet_name FROM imported_sheets WHERE organization=@org ORDER BY sheet_name";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read()) list.Add(reader.GetString(0));
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// 取り込みシートのメタデータを取得
        /// </summary>
        public ImportedSheetInfo GetImportedSheet(string organization, string sheetName)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = "SELECT form_id, check_type FROM imported_sheets WHERE organization=@org AND sheet_name=@sn";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        if (!reader.Read()) return null;
                        var info = new ImportedSheetInfo();
                        info.FormId = reader["form_id"] as string ?? "";
                        info.CheckType = reader["check_type"] as string ?? "";
                        return info;
                    }
                }
            }
        }

        /// <summary>
        /// テストケースを1件保存（INSERT OR REPLACE）
        /// </summary>
        public void SaveImportedTestCase(string organization, string testCaseNo, string sheetName,
            string formName, string paymentDate, string batchSeqNo, string category,
            string normalOrAbnormal, string targetNo, string targetItem,
            string checkContent, string inputValuesJson, string expectedResult)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"INSERT OR REPLACE INTO imported_test_cases
                    (organization, test_case_no, sheet_name, form_name, payment_date,
                     batch_seq_no, category, normal_or_abnormal, target_no, target_item,
                     check_content, input_values, expected_result, imported_at)
                    VALUES (@org, @tcn, @sn, @fn, @pd, @bsn, @cat, @na, @tno, @ti,
                            @cc, @iv, @er, @at)";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@tcn", testCaseNo ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    cmd.Parameters.AddWithValue("@fn", formName ?? "");
                    cmd.Parameters.AddWithValue("@pd", paymentDate ?? "");
                    cmd.Parameters.AddWithValue("@bsn", batchSeqNo ?? "");
                    cmd.Parameters.AddWithValue("@cat", category ?? "");
                    cmd.Parameters.AddWithValue("@na", normalOrAbnormal ?? "");
                    cmd.Parameters.AddWithValue("@tno", targetNo ?? "");
                    cmd.Parameters.AddWithValue("@ti", targetItem ?? "");
                    cmd.Parameters.AddWithValue("@cc", checkContent ?? "");
                    cmd.Parameters.AddWithValue("@iv", inputValuesJson ?? "");
                    cmd.Parameters.AddWithValue("@er", expectedResult ?? "");
                    cmd.Parameters.AddWithValue("@at", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 指定団体・シートの取り込み済みテストケース一覧を返す
        /// </summary>
        public List<ImportedTestCaseRecord> GetImportedTestCases(string organization, string sheetName)
        {
            var list = new List<ImportedTestCaseRecord>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"SELECT test_case_no, sheet_name, form_name, payment_date,
                    batch_seq_no, category, normal_or_abnormal, target_no, target_item,
                    check_content, input_values, expected_result
                    FROM imported_test_cases
                    WHERE organization=@org AND sheet_name=@sn
                    ORDER BY test_case_no";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            var rec = new ImportedTestCaseRecord();
                            rec.TestCaseNo = reader["test_case_no"] as string ?? "";
                            rec.SheetName = reader["sheet_name"] as string ?? "";
                            rec.FormName = reader["form_name"] as string ?? "";
                            rec.PaymentDate = reader["payment_date"] as string ?? "";
                            rec.BatchSeqNo = reader["batch_seq_no"] as string ?? "";
                            rec.Category = reader["category"] as string ?? "";
                            rec.NormalOrAbnormal = reader["normal_or_abnormal"] as string ?? "";
                            rec.TargetNo = reader["target_no"] as string ?? "";
                            rec.TargetItem = reader["target_item"] as string ?? "";
                            rec.CheckContent = reader["check_content"] as string ?? "";
                            rec.InputValuesJson = reader["input_values"] as string ?? "";
                            rec.ExpectedResult = reader["expected_result"] as string ?? "";
                            list.Add(rec);
                        }
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// 指定団体に取り込み済みデータが存在するか
        /// </summary>
        public bool HasImportedData(string organization)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "SELECT COUNT(*) FROM imported_test_cases WHERE organization=@org", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    return Convert.ToInt64(cmd.ExecuteScalar()) > 0;
                }
            }
        }

        // ================================================
        // 公金日オーバーライド (永続化)
        // ================================================

        /// <summary>
        /// 公金日オーバーライドを保存
        /// </summary>
        public void SavePaymentDateOverride(string organization, string sheetName, string paymentDate)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"INSERT OR REPLACE INTO payment_date_overrides
                    (organization, sheet_name, payment_date, updated_at)
                    VALUES (@org, @sn, @pd, @at)";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    cmd.Parameters.AddWithValue("@pd", paymentDate ?? "");
                    cmd.Parameters.AddWithValue("@at", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 公金日オーバーライドを削除
        /// </summary>
        public void DeletePaymentDateOverride(string organization, string sheetName)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "DELETE FROM payment_date_overrides WHERE organization=@org AND sheet_name=@sn", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 指定団体の全公金日オーバーライドを取得
        /// </summary>
        public Dictionary<string, string> LoadPaymentDateOverrides(string organization)
        {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "SELECT sheet_name, payment_date FROM payment_date_overrides WHERE organization=@org", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            string sn = reader["sheet_name"] as string ?? "";
                            string pd = reader["payment_date"] as string ?? "";
                            if (!string.IsNullOrEmpty(sn)) map[sn] = pd;
                        }
                    }
                }
            }
            return map;
        }

        /// <summary>
        /// 指定団体のシートごとの公金日を取得（オーバーライド優先、なければ imported_test_cases から）
        /// </summary>
        public string GetPaymentDateForSheet(string organization, string sheetName)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                // まずオーバーライドをチェック
                using (var cmd = new SQLiteCommand(
                    "SELECT payment_date FROM payment_date_overrides WHERE organization=@org AND sheet_name=@sn", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    object val = cmd.ExecuteScalar();
                    if (val != null && val != DBNull.Value)
                    {
                        string pd = val as string;
                        if (!string.IsNullOrEmpty(pd)) return pd;
                    }
                }
                // なければ imported_test_cases の先頭ケースから取得
                using (var cmd = new SQLiteCommand(
                    @"SELECT payment_date FROM imported_test_cases
                      WHERE organization=@org AND sheet_name=@sn AND payment_date <> ''
                      LIMIT 1", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@sn", sheetName ?? "");
                    object val = cmd.ExecuteScalar();
                    if (val != null && val != DBNull.Value) return val as string ?? "";
                }
            }
            return "";
        }

        /// <summary>
        /// カラムが存在しない場合のみ追加する（マイグレーション用）
        /// </summary>
        private void SafeAddColumn(SQLiteConnection conn, string table, string column, string typeDef)
        {
            try
            {
                string checkSql = string.Format("SELECT {0} FROM {1} LIMIT 0", column, table);
                using (var cmd = new SQLiteCommand(checkSql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
            catch
            {
                // カラムが存在しない → 追加
                string alterSql = string.Format("ALTER TABLE {0} ADD COLUMN {1} {2}", table, column, typeDef);
                using (var cmd = new SQLiteCommand(alterSql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ================================================
        // テスト実行(Run)管理
        // ================================================

        /// <summary>
        /// テスト実行(run)を作成し、run_idを返す
        /// </summary>
        public long CreateRun(string organization, string excelFile, string sheetName,
            string formName, string paymentDate)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"INSERT INTO test_runs
                    (organization, started_at, excel_file, sheet_name, form_name, payment_date)
                    VALUES (@org, @started, @excel, @sheet, @form, @pay);
                    SELECT last_insert_rowid();";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.Parameters.AddWithValue("@started", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.Parameters.AddWithValue("@excel", excelFile ?? "");
                    cmd.Parameters.AddWithValue("@sheet", sheetName ?? "");
                    cmd.Parameters.AddWithValue("@form", formName ?? "");
                    cmd.Parameters.AddWithValue("@pay", paymentDate ?? "");
                    return (long)cmd.ExecuteScalar();
                }
            }
        }

        /// <summary>
        /// テスト実行(run)のサマリを更新
        /// </summary>
        public void UpdateRunSummary(long runId, int total, int passed, int failed, int skipped)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"UPDATE test_runs
                    SET finished_at=@fin, total_cases=@t, passed=@p, failed=@f, skipped=@s
                    WHERE run_id=@id";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@fin", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.Parameters.AddWithValue("@t", total);
                    cmd.Parameters.AddWithValue("@p", passed);
                    cmd.Parameters.AddWithValue("@f", failed);
                    cmd.Parameters.AddWithValue("@s", skipped);
                    cmd.Parameters.AddWithValue("@id", runId);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ================================================
        // テスト結果の挿入
        // ================================================

        /// <summary>
        /// テスト結果を1件挿入
        /// </summary>
        public void InsertResult(long runId, TestResultRecord rec)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"INSERT INTO test_results
                    (run_id, organization, test_case_no, sheet_name, form_name, payment_date,
                     batch_seq_no_excel, batch_seq_no_actual, category, normal_or_abnormal,
                     target_no, target_item, check_content, input_values,
                     expected_result, actual_result, is_pass, error_detail,
                     cd_retry_result, cd_rewrite_note, executed_at, duration_ms)
                    VALUES
                    (@run, @org, @tc, @sheet, @form, @pay,
                     @batchExcel, @batchActual, @cat, @na,
                     @tno, @titem, @check, @input,
                     @exp, @act, @pass, @err,
                     @cd, @cdnote, @exec, @dur)";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@run", runId);
                    cmd.Parameters.AddWithValue("@org", rec.Organization ?? "");
                    cmd.Parameters.AddWithValue("@tc", rec.TestCaseNo ?? "");
                    cmd.Parameters.AddWithValue("@sheet", rec.SheetName ?? "");
                    cmd.Parameters.AddWithValue("@form", rec.FormName ?? "");
                    cmd.Parameters.AddWithValue("@pay", rec.PaymentDate ?? "");
                    cmd.Parameters.AddWithValue("@batchExcel", rec.BatchSeqNoExcel ?? "");
                    cmd.Parameters.AddWithValue("@batchActual", rec.BatchSeqNoActual ?? "");
                    cmd.Parameters.AddWithValue("@cat", rec.Category ?? "");
                    cmd.Parameters.AddWithValue("@na", rec.NormalOrAbnormal ?? "");
                    cmd.Parameters.AddWithValue("@tno", rec.TargetNo ?? "");
                    cmd.Parameters.AddWithValue("@titem", rec.TargetItem ?? "");
                    cmd.Parameters.AddWithValue("@check", rec.CheckContent ?? "");
                    cmd.Parameters.AddWithValue("@input", rec.InputValues ?? "");
                    cmd.Parameters.AddWithValue("@exp", rec.ExpectedResult ?? "");
                    cmd.Parameters.AddWithValue("@act", rec.ActualResult ?? "");
                    cmd.Parameters.AddWithValue("@pass", rec.IsPass ? 1 : 0);
                    cmd.Parameters.AddWithValue("@err", rec.ErrorDetail ?? "");
                    cmd.Parameters.AddWithValue("@cd", rec.CdRetryResult ?? "");
                    cmd.Parameters.AddWithValue("@cdnote", rec.CdRewriteNote ?? "");
                    cmd.Parameters.AddWithValue("@exec", rec.ExecutedAt.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.Parameters.AddWithValue("@dur", (int)rec.Duration.TotalMilliseconds);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ================================================
        // 重複チェック・リセット
        // ================================================

        /// <summary>
        /// 指定の団体名で既にテスト結果が存在するテストケース番号一覧を返す
        /// </summary>
        public List<string> GetExistingTestCaseNos(string organization)
        {
            var list = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"SELECT DISTINCT test_case_no FROM test_results
                    WHERE organization=@org OR organization='' ORDER BY test_case_no";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// 指定の団体名のテスト結果をすべて削除する
        /// </summary>
        public int DeleteResultsByOrganization(string organization)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                // 関連する run も削除
                string sqlRuns = @"DELETE FROM test_runs WHERE organization=@org";
                string sqlResults = @"DELETE FROM test_results WHERE organization=@org";
                int deleted = 0;
                using (var cmd = new SQLiteCommand(sqlResults, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    deleted = cmd.ExecuteNonQuery();
                }
                using (var cmd = new SQLiteCommand(sqlRuns, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    cmd.ExecuteNonQuery();
                }
                return deleted;
            }
        }

        /// <summary>
        /// 指定IDの結果を削除
        /// </summary>
        public int DeleteResultById(long id)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand("DELETE FROM test_results WHERE id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    return cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 指定IDのリストを一括削除
        /// </summary>
        public int DeleteResultsByIds(IEnumerable<long> ids)
        {
            int total = 0;
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                using (var cmd = new SQLiteCommand("DELETE FROM test_results WHERE id=@id", conn, tx))
                {
                    var p = cmd.Parameters.Add("@id", System.Data.DbType.Int64);
                    foreach (var id in ids)
                    {
                        p.Value = id;
                        total += cmd.ExecuteNonQuery();
                    }
                    tx.Commit();
                }
            }
            return total;
        }

        /// <summary>
        /// 既に実行済みの (organization, sheet_name, test_case_no) セットを返す
        /// </summary>
        public HashSet<string> GetExecutedKeySet(string organization)
        {
            var set = new HashSet<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "SELECT DISTINCT sheet_name, test_case_no FROM test_results WHERE organization=@org", conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            string sn = reader["sheet_name"] as string ?? "";
                            string tn = reader["test_case_no"] as string ?? "";
                            set.Add(sn + "|" + tn);
                        }
                    }
                }
            }
            return set;
        }

        /// <summary>
        /// 指定IDの InputValues (JSON) を更新
        /// </summary>
        public int UpdateInputValuesById(long id, string inputValuesJson)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    "UPDATE test_results SET input_values=@iv WHERE id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@iv", inputValuesJson ?? "");
                    cmd.Parameters.AddWithValue("@id", id);
                    return cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 投入データ・正常異常区分・期待結果(エラー内容)をまとめて更新
        /// </summary>
        public int UpdateInputAndExpectedById(long id, string inputValuesJson, string normalOrAbnormal, string expectedResult, string paymentDate = null)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = "UPDATE test_results SET input_values=@iv, normal_or_abnormal=@na, expected_result=@exp, is_edited=1";
                if (paymentDate != null) sql += ", payment_date=@pd";
                sql += " WHERE id=@id";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@iv", inputValuesJson ?? "");
                    cmd.Parameters.AddWithValue("@na", normalOrAbnormal ?? "");
                    cmd.Parameters.AddWithValue("@exp", expectedResult ?? "");
                    if (paymentDate != null) cmd.Parameters.AddWithValue("@pd", paymentDate);
                    cmd.Parameters.AddWithValue("@id", id);
                    return cmd.ExecuteNonQuery();
                }
            }
        }

        /// <summary>
        /// 指定IDの完全な結果レコードを取得（InputValues含む）
        /// </summary>
        public TestResultRecord GetResultById(long id)
        {
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(
                    @"SELECT id, test_case_no, sheet_name, form_name, payment_date,
                      batch_seq_no_excel, batch_seq_no_actual, category, normal_or_abnormal,
                      target_no, target_item, check_content, input_values,
                      expected_result, actual_result, is_pass, error_detail,
                      cd_retry_result, cd_rewrite_note, executed_at, duration_ms, organization
                      FROM test_results WHERE id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    using (var reader = cmd.ExecuteReader())
                    {
                        if (!reader.Read()) return null;
                        var rec = new TestResultRecord();
                        rec.Id = Convert.ToInt64(reader["id"]);
                        rec.TestCaseNo = reader["test_case_no"] as string ?? "";
                        rec.SheetName = reader["sheet_name"] as string ?? "";
                        rec.FormName = reader["form_name"] as string ?? "";
                        rec.PaymentDate = reader["payment_date"] as string ?? "";
                        rec.BatchSeqNoExcel = reader["batch_seq_no_excel"] as string ?? "";
                        rec.BatchSeqNoActual = reader["batch_seq_no_actual"] as string ?? "";
                        rec.Category = reader["category"] as string ?? "";
                        rec.NormalOrAbnormal = reader["normal_or_abnormal"] as string ?? "";
                        rec.TargetNo = reader["target_no"] as string ?? "";
                        rec.TargetItem = reader["target_item"] as string ?? "";
                        rec.CheckContent = reader["check_content"] as string ?? "";
                        rec.InputValues = reader["input_values"] as string ?? "";
                        rec.ExpectedResult = reader["expected_result"] as string ?? "";
                        rec.ActualResult = reader["actual_result"] as string ?? "";
                        rec.IsPass = Convert.ToInt32(reader["is_pass"]) == 1;
                        rec.ErrorDetail = reader["error_detail"] as string ?? "";
                        rec.CdRetryResult = reader["cd_retry_result"] as string ?? "";
                        rec.CdRewriteNote = reader["cd_rewrite_note"] as string ?? "";
                        rec.Organization = reader["organization"] as string ?? "";
                        return rec;
                    }
                }
            }
        }

        /// <summary>
        /// 結果照会用: 条件で絞り込み (LIKE 部分一致)
        /// </summary>
        public List<TestResultRecord> QueryResults(string organization, string sheetName, string testCaseNo)
        {
            var list = new List<TestResultRecord>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                // 同一 (organization, sheet_name, test_case_no) は最新の id のみ
                string sql = @"SELECT id, test_case_no, sheet_name, form_name, category,
                    normal_or_abnormal, target_no, target_item, expected_result, actual_result,
                    is_pass, executed_at, organization, COALESCE(is_edited,0) AS is_edited
                    FROM test_results
                    WHERE id IN (
                        SELECT MAX(id) FROM test_results
                        GROUP BY organization, sheet_name, test_case_no
                    )";
                if (!string.IsNullOrEmpty(organization)) sql += " AND organization LIKE @org";
                if (!string.IsNullOrEmpty(sheetName)) sql += " AND sheet_name LIKE @sn";
                if (!string.IsNullOrEmpty(testCaseNo)) sql += " AND test_case_no LIKE @tcn";
                sql += " ORDER BY id DESC";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    if (!string.IsNullOrEmpty(organization)) cmd.Parameters.AddWithValue("@org", "%" + organization + "%");
                    if (!string.IsNullOrEmpty(sheetName)) cmd.Parameters.AddWithValue("@sn", "%" + sheetName + "%");
                    if (!string.IsNullOrEmpty(testCaseNo)) cmd.Parameters.AddWithValue("@tcn", "%" + testCaseNo + "%");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            var rec = new TestResultRecord();
                            rec.Id = Convert.ToInt64(reader["id"]);
                            rec.TestCaseNo = reader["test_case_no"] as string ?? "";
                            rec.SheetName = reader["sheet_name"] as string ?? "";
                            rec.FormName = reader["form_name"] as string ?? "";
                            rec.Category = reader["category"] as string ?? "";
                            rec.NormalOrAbnormal = reader["normal_or_abnormal"] as string ?? "";
                            rec.TargetNo = reader["target_no"] as string ?? "";
                            rec.TargetItem = reader["target_item"] as string ?? "";
                            rec.ExpectedResult = reader["expected_result"] as string ?? "";
                            rec.ActualResult = reader["actual_result"] as string ?? "";
                            rec.IsPass = Convert.ToInt32(reader["is_pass"]) == 1;
                            rec.Organization = reader["organization"] as string ?? "";
                            try { rec.IsEdited = Convert.ToInt32(reader["is_edited"]) == 1; } catch { }
                            string execStr = reader["executed_at"] as string ?? "";
                            DateTime dt;
                            if (DateTime.TryParse(execStr, out dt)) rec.ExecutedAt = dt;
                            list.Add(rec);
                        }
                    }
                }
            }
            return list;
        }

        // ================================================
        // レポート出力用クエリ
        // ================================================

        /// <summary>
        /// 指定団体の全テスト結果を取得（レポート出力用）
        /// </summary>
        public List<TestResultRecord> GetResultsByOrganization(string organization)
        {
            var list = new List<TestResultRecord>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                // 同一 (organization, sheet_name, test_case_no) は最新の id のみ採用
                string sql = @"SELECT
                    test_case_no, sheet_name, form_name, payment_date,
                    batch_seq_no_excel, batch_seq_no_actual,
                    category, normal_or_abnormal, target_no, target_item,
                    check_content, input_values,
                    expected_result, actual_result, is_pass,
                    error_detail, cd_retry_result, cd_rewrite_note,
                    executed_at, duration_ms, organization
                    FROM test_results
                    WHERE (organization=@org OR organization='')
                      AND id IN (
                        SELECT MAX(id) FROM test_results
                        WHERE (organization=@org OR organization='')
                        GROUP BY organization, sheet_name, test_case_no
                      )
                    ORDER BY id";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            var rec = new TestResultRecord();
                            rec.TestCaseNo = reader["test_case_no"] as string ?? "";
                            rec.SheetName = reader["sheet_name"] as string ?? "";
                            rec.FormName = reader["form_name"] as string ?? "";
                            rec.PaymentDate = reader["payment_date"] as string ?? "";
                            rec.BatchSeqNoExcel = reader["batch_seq_no_excel"] as string ?? "";
                            rec.BatchSeqNoActual = reader["batch_seq_no_actual"] as string ?? "";
                            rec.Category = reader["category"] as string ?? "";
                            rec.NormalOrAbnormal = reader["normal_or_abnormal"] as string ?? "";
                            rec.TargetNo = reader["target_no"] as string ?? "";
                            rec.TargetItem = reader["target_item"] as string ?? "";
                            rec.CheckContent = reader["check_content"] as string ?? "";
                            rec.InputValues = reader["input_values"] as string ?? "";
                            rec.ExpectedResult = reader["expected_result"] as string ?? "";
                            rec.ActualResult = reader["actual_result"] as string ?? "";
                            rec.IsPass = Convert.ToInt32(reader["is_pass"]) == 1;
                            rec.ErrorDetail = reader["error_detail"] as string ?? "";
                            rec.CdRetryResult = reader["cd_retry_result"] as string ?? "";
                            rec.CdRewriteNote = reader["cd_rewrite_note"] as string ?? "";
                            rec.Organization = reader["organization"] as string ?? "";

                            string execStr = reader["executed_at"] as string ?? "";
                            DateTime execDt;
                            if (DateTime.TryParse(execStr, out execDt))
                                rec.ExecutedAt = execDt;

                            object durObj = reader["duration_ms"];
                            if (durObj != null && durObj != DBNull.Value)
                                rec.Duration = TimeSpan.FromMilliseconds(Convert.ToInt32(durObj));

                            list.Add(rec);
                        }
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// 指定団体の最新テスト結果の Pass/Fail を test_case_no をキーにして返す。
        /// true=Pass, false=Fail。存在しないケースは未実行扱い(呼出側で判定)。
        /// </summary>
        public Dictionary<string, bool> GetLatestPassMap(string organization)
        {
            var map = new Dictionary<string, bool>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"SELECT test_case_no, is_pass FROM test_results
                    WHERE id IN (
                        SELECT MAX(id) FROM test_results
                        WHERE (organization=@org OR organization='')
                        GROUP BY organization, sheet_name, test_case_no
                    )";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@org", organization ?? "");
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            string tcn = reader["test_case_no"] as string ?? "";
                            if (string.IsNullOrEmpty(tcn)) continue;
                            bool pass = Convert.ToInt32(reader["is_pass"]) == 1;
                            map[tcn] = pass;
                        }
                    }
                }
            }
            return map;
        }

        /// <summary>
        /// DBに存在するシート名の一覧を返す (団体絞り込み可)
        /// </summary>
        public List<string> GetSheetNameList(string organization)
        {
            var list = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = "SELECT DISTINCT sheet_name FROM test_results WHERE sheet_name <> ''";
                if (!string.IsNullOrEmpty(organization))
                    sql += " AND (organization=@org OR organization='')";
                sql += " ORDER BY sheet_name";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    if (!string.IsNullOrEmpty(organization))
                        cmd.Parameters.AddWithValue("@org", organization);
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read()) list.Add(reader.GetString(0));
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// DBに存在する団体名の一覧を返す
        /// </summary>
        public List<string> GetOrganizationList()
        {
            var list = new List<string>();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                string sql = @"SELECT DISTINCT organization FROM test_results
                    WHERE organization <> '' ORDER BY organization";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            return list;
        }
    }

    /// <summary>
    /// データベース保存用のテスト結果レコード
    /// </summary>
    public class TestResultRecord
    {
        public long Id;
        public string Organization;
        public string TestCaseNo;
        public string SheetName;
        public string FormName;
        public string PaymentDate;
        public string BatchSeqNoExcel;
        public string BatchSeqNoActual;
        public string Category;
        public string NormalOrAbnormal;
        public string TargetNo;
        public string TargetItem;
        public string CheckContent;
        public string InputValues;
        public string ExpectedResult;
        public string ActualResult;
        public bool IsPass;
        public bool IsEdited;
        public string ErrorDetail;
        public string CdRetryResult;
        public string CdRewriteNote;
        public DateTime ExecutedAt;
        public TimeSpan Duration;

        public TestResultRecord()
        {
            Organization = "";
            TestCaseNo = "";
            SheetName = "";
            FormName = "";
            PaymentDate = "";
            BatchSeqNoExcel = "";
            BatchSeqNoActual = "";
            Category = "";
            NormalOrAbnormal = "";
            TargetNo = "";
            TargetItem = "";
            CheckContent = "";
            InputValues = "";
            ExpectedResult = "";
            ActualResult = "";
            ErrorDetail = "";
            CdRetryResult = "";
            CdRewriteNote = "";
            ExecutedAt = DateTime.Now;
        }
    }

    /// <summary>
    /// 取り込みシートのメタデータ
    /// </summary>
    public class ImportedSheetInfo
    {
        public string FormId;
        public string CheckType;
    }

    /// <summary>
    /// 取り込み済みテストケースレコード
    /// </summary>
    public class ImportedTestCaseRecord
    {
        public string TestCaseNo;
        public string SheetName;
        public string FormName;
        public string PaymentDate;
        public string BatchSeqNo;
        public string Category;
        public string NormalOrAbnormal;
        public string TargetNo;
        public string TargetItem;
        public string CheckContent;
        public string InputValuesJson;
        public string ExpectedResult;
    }
}
