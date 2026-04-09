using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using Newtonsoft.Json;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【レポート出力仕様】
    //
    // ■ ファイル名: TestReport_{団体名}_{yyyyMMdd_HHmmss}.xlsx
    //   ・団体名が空の場合は "unknown" になるが、SetOrganization で対策済み
    //
    // ■ シート構成
    //
    //   【サマリシート】
    //     ・上部: 全体統計（合計/Pass/Fail/スキップ）
    //     ・下部: ピボットテーブル
    //       行: シート名 × 対象No × 対象項目名
    //       列: 固定順序の種別カテゴリ（以下12列）
    //         正常値, 最小桁数, 最大桁数, 最大桁数+1,
    //         バリデーション内最小桁数-1, 未入力,
    //         文字種混在(aを入力), 文字種混在(-を入力),
    //         半角スペース1文字, 入力条件を満たしていない値,
    //         CDのNGパターン, 西暦変換のNGパターン
    //       値: Pass/Fail/NT (Not Tested)
    //       集約ルール: 同一セルに複数ケースがある場合、1つでもFailならFail
    //     ・「正常/異常」列はサマリには含めない
    //
    //   【詳細結果シート】
    //     ・固定列: No, テストケース番号, シート名, 公金日, バッチ連番,
    //       種別, 正常/異常, 対象No, 対象項目名, 期待結果, 合否, エラー詳細,
    //       実行時刻, 実行時間(秒)
    //     ・動的列: 入力値（1フィールド1セル、#N 形式のヘッダ付き）
    //       - CD書き換えされたフィールドは赤字で表示
    //     ・備考列: CD書き換え内容（"CD書換: CD1: 8→4(正解値), ..."）
    //     ・「CD書き換え備考」「実際の結果」列は不要（含めない）
    //
    //   【エラー一覧シート】
    //     ・詳細結果と同構造だが、Failのケースのみ抽出
    //
    // ■ CD書き換え備考のパース (ParseCdRewriteNote)
    //     ・"CD書換: " プレフィクスを除去してからパース
    //     ・形式: "CD1: 8→4(正解値), CD2: 5→0(正解値)"
    //
    // ■ PivotColumnDef のエイリアス
    //     ・テストデータの種別名にばらつきがあるため、エイリアスで吸収
    //     ・例: "文字種混在(aを入力)" も "文字種混在 (aを入力)" もマッチ
    // ============================================================================
    /// <summary>
    /// テスト結果をExcelレポートとして出力
    /// DBに蓄積されたTestResultRecordを使用する
    /// </summary>
    public class ReportWriter
    {
        private readonly string _outputDir;

        public ReportWriter(string outputDir)
        {
            _outputDir = outputDir;
            Directory.CreateDirectory(_outputDir);
        }

        /// <summary>
        /// DBから取得したテスト結果をExcelレポートとして出力
        /// </summary>
        public string WriteReportFromDb(string organization, List<TestResultRecord> results)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            string safeOrg = SanitizeFileName(organization);
            string fileName = string.Format("TestReport_{0}_{1}.xlsx", safeOrg, timestamp);
            string filePath = Path.Combine(_outputDir, fileName);

            using (var wb = new XLWorkbook())
            {
                CreateSummarySheet(wb, organization, results);

                // シート（テストシート名）ごとにヘッダー（入力項目）が異なるため、シートを分けて出力する
                var grouped = results
                    .GroupBy(r => r.SheetName ?? "")
                    .OrderBy(g => g.Key)
                    .ToList();
                foreach (var g in grouped)
                {
                    string grpSheetName = string.IsNullOrEmpty(g.Key) ? "(シート名なし)" : g.Key;
                    CreateDetailSheet(wb, g.ToList(), grpSheetName);
                }
                wb.SaveAs(filePath);
            }
            return filePath;
        }

        /// <summary>
        /// 旧互換: メモリ内TestResultリストからレポートを出力
        /// </summary>
        public string WriteReport(List<AutoTestRunner.Models.TestResult> results)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            string fileName = string.Format("TestReport_{0}.xlsx", timestamp);
            string filePath = Path.Combine(_outputDir, fileName);

            using (var wb = new XLWorkbook())
            {
                CreateLegacySummarySheet(wb, results);
                CreateLegacyDetailSheet(wb, results);
                wb.SaveAs(filePath);
            }
            return filePath;
        }

        // ================================================
        // DBベースレポート（新形式）
        // ================================================

        /// <summary>
        /// サマリーシート: 全体統計 + ピボットテーブル（シート名×正常/異常×対象No×対象項目名 vs カテゴリ）
        /// セル値: Pass / Fail / NT
        /// </summary>
        private void CreateSummarySheet(XLWorkbook wb, string organization,
            List<TestResultRecord> results)
        {
            var ws = wb.AddWorksheet("サマリ");

            ws.Cell(1, 1).Value = "テスト自動実行結果サマリ";
            ws.Cell(1, 1).Style.Font.Bold = true;
            ws.Cell(1, 1).Style.Font.FontSize = 14;

            ws.Cell(2, 1).Value = string.Format("団体名: {0}", organization);
            ws.Cell(3, 1).Value = string.Format("出力日時: {0}",
                DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"));

            // 全体統計
            ws.Cell(5, 1).Value = "項目";
            ws.Cell(5, 2).Value = "件数";
            SetHeaderStyle(ws.Range("A5:B5"));

            int total = results.Count;
            int passed = results.Count(r => r.IsPass);
            int failed = total - passed;

            ws.Cell(6, 1).Value = "総テストケース数";
            ws.Cell(6, 2).Value = total;
            ws.Cell(7, 1).Value = "成功 (Pass)";
            ws.Cell(7, 2).Value = passed;
            ws.Cell(7, 2).Style.Font.FontColor = XLColor.Green;
            ws.Cell(8, 1).Value = "失敗 (Fail)";
            ws.Cell(8, 2).Value = failed;
            if (failed > 0) ws.Cell(8, 2).Style.Font.FontColor = XLColor.Red;
            ws.Cell(9, 1).Value = "合格率";
            ws.Cell(9, 2).Value = total > 0
                ? string.Format("{0:F1}%", (double)passed / total * 100) : "N/A";

            // ================================================
            // ピボットテーブル
            // 行: シート名, 対象No, 対象項目名
            // 列: 固定カテゴリ順
            // 値: Pass / Fail / NT
            // 同一セルに複数ケースが集約される場合、1つでもFailならFail
            // ================================================
            ws.Cell(11, 1).Value = "テスト結果マトリクス";
            ws.Cell(11, 1).Style.Font.Bold = true;
            ws.Cell(11, 1).Style.Font.FontSize = 12;

            // 固定カテゴリ列（表示名）と、テストデータ側カテゴリ名のマッピング
            // 表示名 → マッチするテストデータ上のカテゴリ名群
            var columnDefs = new List<PivotColumnDef>();
            columnDefs.Add(new PivotColumnDef("正常値",
                new string[] { "正常値", "正常系" }));
            columnDefs.Add(new PivotColumnDef("最小桁数",
                new string[] { "最小桁数" }));
            columnDefs.Add(new PivotColumnDef("最大桁数",
                new string[] { "最大桁数" }));
            columnDefs.Add(new PivotColumnDef("最大桁数+1",
                new string[] { "最大桁数+1" }));
            columnDefs.Add(new PivotColumnDef("バリデーション内最小桁数-1",
                new string[] { "バリデーション内最小桁数-1", "最小桁数-1" }));
            columnDefs.Add(new PivotColumnDef("未入力",
                new string[] { "未入力" }));
            columnDefs.Add(new PivotColumnDef("文字種混在 (aを入力)",
                new string[] { "文字種混在 (aを入力)", "文字種混在(a)", "文字種混在(aを入力)" }));
            columnDefs.Add(new PivotColumnDef("文字種混在 (-を入力)",
                new string[] { "文字種混在 (-を入力)", "文字種混在(-)", "文字種混在(-を入力)" }));
            columnDefs.Add(new PivotColumnDef("半角スペース1文字",
                new string[] { "半角スペース1文字", "半角スペース" }));
            columnDefs.Add(new PivotColumnDef("入力条件を満たしていない値",
                new string[] { "入力条件を満たしていない値", "入力条件NG" }));
            columnDefs.Add(new PivotColumnDef("CDのNGパターン",
                new string[] { "CDのNGパターン" }));
            columnDefs.Add(new PivotColumnDef("西暦変換のNGパターン",
                new string[] { "西暦変換のNGパターン", "西暦変換NG", "西暦変換NGパターン", "西暦変換のNG" }));

            // テストデータのカテゴリ名 → 列インデックスの逆引き
            var catToColIndex = new Dictionary<string, int>();
            for (int ci = 0; ci < columnDefs.Count; ci++)
            {
                foreach (string alias in columnDefs[ci].Aliases)
                {
                    catToColIndex[alias] = ci;
                }
            }

            // ヘッダ行
            int pivotStartRow = 13;
            ws.Cell(pivotStartRow, 1).Value = "シート名";
            ws.Cell(pivotStartRow, 2).Value = "対象No";
            ws.Cell(pivotStartRow, 3).Value = "対象項目名";
            for (int c = 0; c < columnDefs.Count; c++)
            {
                ws.Cell(pivotStartRow, 4 + c).Value = columnDefs[c].DisplayName;
            }
            SetHeaderStyle(ws.Range(pivotStartRow, 1, pivotStartRow, 3 + columnDefs.Count));

            // ピボット行を構築
            // キー: "シート名|対象No|対象項目名"
            // 値: string[列数] — 各セルは null(NT), "Pass", "Fail"
            var pivotData = new Dictionary<string, string[]>();
            var pivotKeyOrder = new List<string>();

            foreach (var r in results)
            {
                string key = string.Format("{0}|{1}|{2}",
                    r.SheetName ?? "", r.TargetNo ?? "", r.TargetItem ?? "");
                string cat = (r.Category ?? "").Trim();

                // カテゴリを列インデックスに変換
                int colIdx = -1;
                if (!string.IsNullOrEmpty(cat) && catToColIndex.ContainsKey(cat))
                {
                    colIdx = catToColIndex[cat];
                }
                // マッチしないカテゴリ: 正常系/異常系の区分名そのものの場合
                if (colIdx < 0 && !string.IsNullOrEmpty(cat))
                {
                    // "正常系"カテゴリのテストケースは「正常値」列にマッピング
                    string normAbn = (r.NormalOrAbnormal ?? "").Trim();
                    if (normAbn == "正常系")
                    {
                        colIdx = 0; // 正常値列
                    }
                }
                if (colIdx < 0) continue;

                if (!pivotData.ContainsKey(key))
                {
                    pivotData[key] = new string[columnDefs.Count];
                    pivotKeyOrder.Add(key);
                }

                string[] cells = pivotData[key];
                string newVal = r.IsPass ? "Pass" : "Fail";

                // 集約ルール: 1つでもFailがあればFail
                if (cells[colIdx] == null)
                {
                    cells[colIdx] = newVal;
                }
                else if (newVal == "Fail")
                {
                    cells[colIdx] = "Fail";
                }
                // 既にPassで新しくPassの場合はそのまま
            }

            // データ行
            int row = pivotStartRow + 1;
            foreach (var key in pivotKeyOrder)
            {
                string[] parts = key.Split('|');
                ws.Cell(row, 1).Value = parts[0];
                ws.Cell(row, 2).Value = parts[1];
                ws.Cell(row, 3).Value = parts[2];

                string[] cells = pivotData[key];
                for (int c = 0; c < columnDefs.Count; c++)
                {
                    string val = cells[c] ?? "NT";

                    var cell = ws.Cell(row, 4 + c);
                    cell.Value = val;

                    if (val == "Pass")
                        cell.Style.Font.FontColor = XLColor.Green;
                    else if (val == "Fail")
                        cell.Style.Font.FontColor = XLColor.Red;
                    else
                        cell.Style.Font.FontColor = XLColor.Gray;
                }
                row++;
            }

            ws.Columns().AdjustToContents();
        }

        /// <summary>
        /// 詳細結果シート
        /// 固定列 + 動的入力値列（1項目1セル）+ 備考列
        /// CD変更値は赤字で表示
        /// </summary>
        private void CreateDetailSheet(XLWorkbook wb, List<TestResultRecord> results, string sheetName = "詳細結果")
        {
            var ws = wb.AddWorksheet(SanitizeSheetName(sheetName));

            // 全テスト結果から入力値の最大フィールド数を求める
            int maxFields = 0;
            var allInputDicts = new List<Dictionary<string, string>>();
            foreach (var r in results)
            {
                var dict = ParseInputValues(r.InputValues);
                allInputDicts.Add(dict);
                if (dict.Count > maxFields) maxFields = dict.Count;
            }

            // 固定ヘッダ
            string[] fixedHeaders = {
                "No", "テストケース番号", "シート名", "公金日", "バッチ連番",
                "種別", "正常/異常",
                "対象No", "対象項目名",
                "期待結果",
                "合否", "実際の結果(エラーメッセージ)", "エラー詳細",
                "実行時刻", "実行時間(秒)"
            };
            int fixedColCount = fixedHeaders.Length;

            // ヘッダ書き込み
            for (int c = 0; c < fixedHeaders.Length; c++)
                ws.Cell(1, c + 1).Value = fixedHeaders[c];

            // 入力値の動的ヘッダ（#1, #2, ...）
            // フィールド名は最初の非空レコードから取得
            var fieldNames = GetFieldNamesFromResults(results, allInputDicts, maxFields);
            for (int f = 0; f < maxFields; f++)
            {
                string header;
                if (f < fieldNames.Count && !string.IsNullOrEmpty(fieldNames[f]))
                {
                    header = string.Format("#{0} {1}", f + 1, fieldNames[f]);
                }
                else
                {
                    header = string.Format("#{0}", f + 1);
                }
                ws.Cell(1, fixedColCount + 1 + f).Value = header;
            }

            // 備考列（入力値列の後）
            int remarkCol = fixedColCount + maxFields + 1;
            ws.Cell(1, remarkCol).Value = "備考";

            // ヘッダスタイル
            SetHeaderStyle(ws.Range(1, 1, 1, remarkCol));

            // CD変更情報をパース: テストケース番号 → Set<フィールド名>
            // cd_rewrite_noteの形式例: "CD1: 5→3, CD2: 7→1"
            var cdChangeMap = new Dictionary<string, Dictionary<string, string>>();
            foreach (var r in results)
            {
                if (!string.IsNullOrEmpty(r.CdRewriteNote))
                {
                    cdChangeMap[r.TestCaseNo] = ParseCdRewriteNote(r.CdRewriteNote);
                }
            }

            // データ行
            for (int i = 0; i < results.Count; i++)
            {
                var r = results[i];
                int row = i + 2;
                int col = 1;
                var inputDict = allInputDicts[i];

                ws.Cell(row, col++).Value = i + 1;
                ws.Cell(row, col++).Value = r.TestCaseNo;
                ws.Cell(row, col++).Value = r.SheetName;
                ws.Cell(row, col++).Value = r.PaymentDate;
                ws.Cell(row, col++).Value = r.BatchSeqNoActual;
                ws.Cell(row, col++).Value = r.Category;
                ws.Cell(row, col++).Value = r.NormalOrAbnormal;
                ws.Cell(row, col++).Value = r.TargetNo;
                ws.Cell(row, col++).Value = r.TargetItem;

                ws.Cell(row, col++).Value = r.ExpectedResult;

                string passStr = r.IsPass ? "Pass" : "Fail";
                ws.Cell(row, col).Value = passStr;
                ws.Cell(row, col).Style.Font.FontColor = r.IsPass ? XLColor.Green : XLColor.Red;
                col++;

                ws.Cell(row, col).Value = r.ActualResult ?? "";
                if (!r.IsPass) ws.Cell(row, col).Style.Font.FontColor = XLColor.Red;
                col++;
                ws.Cell(row, col++).Value = r.ErrorDetail;
                ws.Cell(row, col++).Value = r.ExecutedAt.ToString("yyyy/MM/dd HH:mm:ss");
                ws.Cell(row, col++).Value = Math.Round(r.Duration.TotalSeconds, 1);

                // 入力値: 1項目1セル
                // CD変更があるフィールドは赤字
                Dictionary<string, string> cdChanges = null;
                if (cdChangeMap.ContainsKey(r.TestCaseNo))
                {
                    cdChanges = cdChangeMap[r.TestCaseNo];
                }

                int fieldIdx = 0;
                foreach (var kv in inputDict)
                {
                    int inputCol = fixedColCount + 1 + fieldIdx;
                    ws.Cell(row, inputCol).Value = kv.Value ?? "";

                    // CD変更されたフィールドは赤字
                    if (cdChanges != null && cdChanges.ContainsKey(kv.Key))
                    {
                        ws.Cell(row, inputCol).Style.Font.FontColor = XLColor.Red;
                    }

                    fieldIdx++;
                }

                // 備考: CD変更の詳細
                if (cdChanges != null && cdChanges.Count > 0)
                {
                    var remarkParts = new List<string>();
                    foreach (var cd in cdChanges)
                    {
                        remarkParts.Add(string.Format("{0}: {1}", cd.Key, cd.Value));
                    }
                    ws.Cell(row, remarkCol).Value = "CD書換: " + string.Join(", ", remarkParts);
                }
            }

            ws.Columns().AdjustToContents();
            // 幅の上限設定
            for (int c = fixedColCount + 1; c <= fixedColCount + maxFields; c++)
            {
                if (ws.Column(c).Width > 20)
                    ws.Column(c).Width = 20;
            }
            if (ws.Column(11).Width > 60)
                ws.Column(11).Width = 60; // 実際の結果列
        }

        /// <summary>
        /// エラー一覧シート（失敗のみ抽出）
        /// </summary>
        private void CreateErrorSheet(XLWorkbook wb, List<TestResultRecord> results, string sheetName = "エラー一覧")
        {
            var failed = results.Where(r => !r.IsPass).ToList();
            var ws = wb.AddWorksheet(SanitizeSheetName(sheetName));

            ws.Cell(1, 1).Value = string.Format("エラー件数: {0}件", failed.Count);
            ws.Cell(1, 1).Style.Font.Bold = true;
            ws.Cell(1, 1).Style.Font.FontColor = failed.Count > 0 ? XLColor.Red : XLColor.Green;

            if (failed.Count == 0)
            {
                ws.Cell(3, 1).Value = "エラーはありません";
                return;
            }

            // 入力値の最大フィールド数
            int maxFields = 0;
            var allInputDicts = new List<Dictionary<string, string>>();
            foreach (var r in failed)
            {
                var dict = ParseInputValues(r.InputValues);
                allInputDicts.Add(dict);
                if (dict.Count > maxFields) maxFields = dict.Count;
            }

            string[] fixedHeaders = {
                "No", "テストケース番号", "シート名", "公金日", "バッチ連番",
                "種別", "正常/異常",
                "対象No", "対象項目名",
                "期待結果", "実際の結果(エラーメッセージ)",
                "CD書き換え備考"
            };
            int fixedColCount = fixedHeaders.Length;

            for (int c = 0; c < fixedHeaders.Length; c++)
                ws.Cell(3, c + 1).Value = fixedHeaders[c];

            // 動的入力値ヘッダ
            var fieldNames = GetFieldNamesFromResults(failed, allInputDicts, maxFields);
            for (int f = 0; f < maxFields; f++)
            {
                string header;
                if (f < fieldNames.Count && !string.IsNullOrEmpty(fieldNames[f]))
                {
                    header = string.Format("#{0} {1}", f + 1, fieldNames[f]);
                }
                else
                {
                    header = string.Format("#{0}", f + 1);
                }
                ws.Cell(3, fixedColCount + 1 + f).Value = header;
            }

            int remarkCol = fixedColCount + maxFields + 1;
            ws.Cell(3, remarkCol).Value = "備考";
            SetHeaderStyle(ws.Range(3, 1, 3, remarkCol));

            // CD変更マップ
            var cdChangeMap = new Dictionary<string, Dictionary<string, string>>();
            foreach (var r in failed)
            {
                if (!string.IsNullOrEmpty(r.CdRewriteNote))
                {
                    cdChangeMap[r.TestCaseNo] = ParseCdRewriteNote(r.CdRewriteNote);
                }
            }

            for (int i = 0; i < failed.Count; i++)
            {
                var r = failed[i];
                int row = i + 4;
                int col = 1;
                var inputDict = allInputDicts[i];

                ws.Cell(row, col++).Value = i + 1;
                ws.Cell(row, col++).Value = r.TestCaseNo;
                ws.Cell(row, col++).Value = r.SheetName;
                ws.Cell(row, col++).Value = r.PaymentDate;
                ws.Cell(row, col++).Value = r.BatchSeqNoActual;
                ws.Cell(row, col++).Value = r.Category;
                ws.Cell(row, col++).Value = r.NormalOrAbnormal;
                ws.Cell(row, col++).Value = r.TargetNo;
                ws.Cell(row, col++).Value = r.TargetItem;
                ws.Cell(row, col++).Value = r.ExpectedResult;
                ws.Cell(row, col++).Value = r.ActualResult;
                ws.Cell(row, col++).Value = r.CdRewriteNote;

                // 入力値: 1項目1セル
                Dictionary<string, string> cdChanges = null;
                if (cdChangeMap.ContainsKey(r.TestCaseNo))
                {
                    cdChanges = cdChangeMap[r.TestCaseNo];
                }

                int fieldIdx = 0;
                foreach (var kv in inputDict)
                {
                    int inputCol = fixedColCount + 1 + fieldIdx;
                    ws.Cell(row, inputCol).Value = kv.Value ?? "";

                    if (cdChanges != null && cdChanges.ContainsKey(kv.Key))
                    {
                        ws.Cell(row, inputCol).Style.Font.FontColor = XLColor.Red;
                    }

                    fieldIdx++;
                }

                // 備考
                if (cdChanges != null && cdChanges.Count > 0)
                {
                    var remarkParts = new List<string>();
                    foreach (var cd in cdChanges)
                    {
                        remarkParts.Add(string.Format("{0}: {1}", cd.Key, cd.Value));
                    }
                    ws.Cell(row, remarkCol).Value = "CD書換: " + string.Join(", ", remarkParts);
                }
            }

            ws.Columns().AdjustToContents();
            for (int c = fixedColCount + 1; c <= fixedColCount + maxFields; c++)
            {
                if (ws.Column(c).Width > 20)
                    ws.Column(c).Width = 20;
            }
        }

        // ================================================
        // ヘルパー
        // ================================================

        /// <summary>
        /// JSON形式のInputValuesをDictionary に変換
        /// </summary>
        private static Dictionary<string, string> ParseInputValues(string inputJson)
        {
            if (string.IsNullOrEmpty(inputJson))
                return new Dictionary<string, string>();
            try
            {
                var dict = JsonConvert.DeserializeObject<Dictionary<string, string>>(inputJson);
                return dict ?? new Dictionary<string, string>();
            }
            catch
            {
                return new Dictionary<string, string>();
            }
        }

        /// <summary>
        /// 結果リストからフィールド名の一覧を取得する（最初の非空入力値レコードを基準）
        /// </summary>
        private static List<string> GetFieldNamesFromResults(
            List<TestResultRecord> results,
            List<Dictionary<string, string>> allInputDicts,
            int maxFields)
        {
            var names = new List<string>();
            // 最初の非空入力値辞書からキー名を取得
            for (int i = 0; i < allInputDicts.Count; i++)
            {
                if (allInputDicts[i].Count > 0)
                {
                    foreach (var kv in allInputDicts[i])
                    {
                        names.Add(kv.Key);
                    }
                    break;
                }
            }
            // maxFieldsまでパディング
            while (names.Count < maxFields)
            {
                names.Add("");
            }
            return names;
        }

        /// <summary>
        /// CD書き換え備考をパース
        /// 入力形式例: "CD1: 5→3, CD2: 7→1"  または  "ＣＤ１: 5→3"
        /// 戻り値: フィールド名 → "元値→新値"
        /// </summary>
        private static Dictionary<string, string> ParseCdRewriteNote(string note)
        {
            var result = new Dictionary<string, string>();
            if (string.IsNullOrEmpty(note)) return result;

            // "CD書換: CD1: 5→3(正解値), CD2: 7→1(正解値)" のプレフィクスを除去
            string body = note;
            if (body.StartsWith("CD書換:"))
            {
                body = body.Substring("CD書換:".Length).Trim();
            }
            else if (body.StartsWith("CD書換: "))
            {
                body = body.Substring("CD書換: ".Length).Trim();
            }

            // "CD1: 5→3(正解値), CD2: 7→1(正解値)" をカンマで分割
            string[] parts = body.Split(',');
            foreach (string part in parts)
            {
                string trimmed = part.Trim();
                int colonIdx = trimmed.IndexOf(':');
                if (colonIdx > 0)
                {
                    string fieldName = trimmed.Substring(0, colonIdx).Trim();
                    string change = trimmed.Substring(colonIdx + 1).Trim();
                    result[fieldName] = change;
                }
            }
            return result;
        }

        /// <summary>
        /// Excelのシート名として使える文字列に整形する (31文字以内、禁止文字除去)
        /// </summary>
        private static string SanitizeSheetName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "Sheet";
            char[] invalid = { ':', '\\', '/', '?', '*', '[', ']' };
            var sb = new System.Text.StringBuilder();
            foreach (var ch in name)
            {
                sb.Append(Array.IndexOf(invalid, ch) >= 0 ? '_' : ch);
            }
            string s = sb.ToString().Trim();
            if (s.Length > 31) s = s.Substring(0, 31);
            return string.IsNullOrEmpty(s) ? "Sheet" : s;
        }

        private static string SanitizeFileName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "unknown";
            char[] invalid = Path.GetInvalidFileNameChars();
            foreach (char c in invalid)
            {
                name = name.Replace(c, '_');
            }
            return name.Length > 30 ? name.Substring(0, 30) : name;
        }

        private void SetHeaderStyle(IXLRange range)
        {
            range.Style.Font.Bold = true;
            range.Style.Fill.BackgroundColor = XLColor.LightGray;
        }

        // ================================================
        // 旧互換（メモリ内TestResultリスト用）
        // ================================================

        private void CreateLegacySummarySheet(XLWorkbook wb,
            List<AutoTestRunner.Models.TestResult> results)
        {
            var ws = wb.AddWorksheet("サマリ");
            ws.Cell(1, 1).Value = "テスト自動実行結果サマリ";
            ws.Cell(1, 1).Style.Font.Bold = true;
            ws.Cell(2, 1).Value = string.Format("実行日時: {0}",
                DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"));

            int total = results.Count;
            int passed = results.Count(r => r.IsPass);
            ws.Cell(4, 1).Value = "総数";
            ws.Cell(4, 2).Value = total;
            ws.Cell(5, 1).Value = "Pass";
            ws.Cell(5, 2).Value = passed;
            ws.Cell(6, 1).Value = "Fail";
            ws.Cell(6, 2).Value = total - passed;
            ws.Columns().AdjustToContents();
        }

        private void CreateLegacyDetailSheet(XLWorkbook wb,
            List<AutoTestRunner.Models.TestResult> results)
        {
            var ws = wb.AddWorksheet("詳細結果");
            string[] headers = { "No", "テストケース番号", "合否", "実際の結果" };
            for (int c = 0; c < headers.Length; c++)
                ws.Cell(1, c + 1).Value = headers[c];
            SetHeaderStyle(ws.Range(1, 1, 1, headers.Length));

            for (int i = 0; i < results.Count; i++)
            {
                var r = results[i];
                ws.Cell(i + 2, 1).Value = i + 1;
                ws.Cell(i + 2, 2).Value = r.TestCaseNo;
                ws.Cell(i + 2, 3).Value = r.IsPass ? "Pass" : "Fail";
                ws.Cell(i + 2, 4).Value = r.ActualResult;
            }
            ws.Columns().AdjustToContents();
        }

        /// <summary>
        /// ピボットテーブルの列定義（表示名とテストデータ側のカテゴリ名エイリアス）
        /// </summary>
        private class PivotColumnDef
        {
            public string DisplayName;
            public string[] Aliases;

            public PivotColumnDef(string displayName, string[] aliases)
            {
                DisplayName = displayName;
                Aliases = aliases;
            }
        }
    }
}
