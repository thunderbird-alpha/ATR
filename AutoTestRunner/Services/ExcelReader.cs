using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using AutoTestRunner.Models;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【テストデータExcel読み込み仕様】
    //
    // ■ シート名規則
    //   ・T_ プレフィクス: トッパンバリデーション (T_VAL_*) またはプルーフ (T_PRF_*)
    //   ・D_ プレフィクス: 団体バリデーション (D_VAL_*) またはプルーフ (D_PRF_*)
    //
    // ■ シート構造
    //   ・ヘッダ部: 帳票名、帳票ID、公金日、バッチ連番 等
    //   ・「■ 項目一覧」セクション: フィールド定義 (No, 項目名, 桁数, チェック内容 等)
    //   ・「■ テストケース一覧」セクション: テストケースデータ
    //
    // ■ テストケース一覧の列構造
    //   No | 正常/異常 | 対象No | 対象項目名 | 種別 | チェック内容 | 期待結果 |
    //   以降: 入力値列（各フィールドに対応する値）
    //
    // ■ 重複フィールド名の処理
    //   ・同じフィールド名（例: "納付区分"）が複数存在する場合、
    //     2つ目以降に "_2", "_3" のサフィックスを付与して辞書キーの衝突を回避
    //   ・例: "納付区分", "納付区分_2"
    //   ・CD書き換え検出はサフィックス付き名前でも正規化比較で機能する
    //
    // ■ 日付フォーマット
    //   ・Excelのシリアル日付値を "yyyy/MM/dd" 形式に変換
    // ============================================================================
    /// <summary>
    /// Excelテストデータファイルを読み込むサービス
    /// </summary>
    public class ExcelReader
    {
        private readonly string _filePath;

        public ExcelReader(string filePath)
        {
            _filePath = filePath;
            if (!File.Exists(_filePath))
            {
                throw new FileNotFoundException(
                    string.Format("テストデータファイルが見つかりません: {0}", _filePath));
            }
        }

        /// <summary>
        /// 全テストシートの名前一覧を取得
        /// ※ D_ プレフィクスのシート（団体バリデーション/プルーフ）は現在スキップ対象。
        ///   将来実装時はフィルタ条件を解除すること。
        /// </summary>
        public List<string> GetTestSheetNames()
        {
            using (var wb = new XLWorkbook(_filePath))
            {
                return wb.Worksheets
                    .Select(ws => ws.Name)
                    .Where(name => name.StartsWith("T_"))
                    // TODO: D_ シートを有効にする場合は下記コメントを解除
                    // .Where(name => name.StartsWith("T_") || name.StartsWith("D_"))
                    .ToList();
            }
        }

        /// <summary>
        /// シート名からチェック種別を判定
        /// </summary>
        public static CheckCategory ParseCheckCategory(string sheetName)
        {
            if (sheetName.StartsWith("T_VAL_")) return CheckCategory.ToppanValidation;
            if (sheetName.StartsWith("T_PRF_")) return CheckCategory.ToppanProof;
            if (sheetName.StartsWith("D_VAL_")) return CheckCategory.DantaiValidation;
            if (sheetName.StartsWith("D_PRF_")) return CheckCategory.DantaiProof;
            return CheckCategory.ToppanValidation; // デフォルト
        }

        /// <summary>
        /// 指定シートからテストデータを読み込む
        /// </summary>
        public TestSheetData ReadSheet(string sheetName)
        {
            using (var wb = new XLWorkbook(_filePath))
            {
                IXLWorksheet ws;
                if (!wb.TryGetWorksheet(sheetName, out ws))
                {
                    throw new InvalidOperationException(
                        string.Format("シート '{0}' が見つかりません", sheetName));
                }

                var data = new TestSheetData();
                data.SheetName = sheetName;
                data.CheckType = ParseCheckCategory(sheetName);
                data.FormId = ExtractFormId(GetCellString(ws, 1, 1));

                // ■ 項目一覧セクション
                int fieldSectionRow = FindSectionRow(ws, "■ 項目一覧");
                if (fieldSectionRow > 0)
                {
                    ReadFieldDefinitions(ws, fieldSectionRow, data);
                }

                // ■ テストケース一覧セクション
                int caseSectionRow = FindSectionRow(ws, "■ テストケース一覧");
                if (caseSectionRow > 0)
                {
                    ReadTestCases(ws, caseSectionRow, data);
                }

                return data;
            }
        }

        /// <summary>
        /// 項目一覧を読み込む
        /// </summary>
        private void ReadFieldDefinitions(IXLWorksheet ws, int sectionRow, TestSheetData data)
        {
            int headerRow = sectionRow + 1;
            int row = headerRow + 1;
            int lastRow = ws.LastRowUsed() != null ? ws.LastRowUsed().RowNumber() : 0;

            while (row <= lastRow)
            {
                string noStr = GetCellString(ws, row, 1);
                if (string.IsNullOrEmpty(noStr) || noStr.StartsWith("■")) break;

                int no;
                if (int.TryParse(noStr, out no))
                {
                    var field = new FieldDefinition();
                    field.No = no;
                    field.FieldName = GetCellString(ws, row, 2);
                    int dc;
                    field.DigitCount = int.TryParse(GetCellString(ws, row, 3), out dc) ? dc : 0;
                    field.CheckContent = GetCellString(ws, row, 4);
                    field.NormalValue = GetCellString(ws, row, 5);
                    field.TestFlag = GetCellString(ws, row, 6);
                    data.Fields.Add(field);
                }
                row++;
            }
        }

        /// <summary>
        /// テストケース一覧を読み込む
        /// </summary>
        private void ReadTestCases(IXLWorksheet ws, int sectionRow, TestSheetData data)
        {
            int headerRow = sectionRow + 1;
            int lastCol = ws.LastColumnUsed() != null ? ws.LastColumnUsed().ColumnNumber() : 1;
            int lastRow = ws.LastRowUsed() != null ? ws.LastRowUsed().RowNumber() : 0;

            // ヘッダ行から入力値列のマッピングを構築（列10以降）
            // 同名の項目が複数存在する場合（例: 「納付区分」がNo8とNo14にある）、
            // 2つ目以降に連番サフィックスを付与してキーを一意にする
            var columnFieldMap = new Dictionary<int, string>();
            int expectedResultCol = lastCol;
            var usedNames = new Dictionary<string, int>(); // フィールド名 → 出現回数

            for (int col = 10; col <= lastCol; col++)
            {
                string headerText = GetCellString(ws, headerRow, col);
                if (!string.IsNullOrEmpty(headerText))
                {
                    if (headerText.Contains("期待結果"))
                    {
                        expectedResultCol = col;
                    }
                    else
                    {
                        // "No1\nOCR帳票バッチ数" → "OCR帳票バッチ数"
                        string fieldName = ExtractFieldNameFromHeader(headerText);

                        // 同名重複チェック
                        if (usedNames.ContainsKey(fieldName))
                        {
                            usedNames[fieldName]++;
                            // 2回目以降: "納付区分_2" のようにサフィックスを付与
                            fieldName = string.Format("{0}_{1}", fieldName, usedNames[fieldName]);
                        }
                        else
                        {
                            usedNames[fieldName] = 1;
                        }

                        columnFieldMap[col] = fieldName;
                    }
                }
            }

            // テストケースデータ読み込み
            int row = headerRow + 1;
            while (row <= lastRow)
            {
                string testCaseNo = GetCellString(ws, row, 1);
                if (string.IsNullOrEmpty(testCaseNo)) break;

                var tc = new TestCase();
                tc.TestCaseNo = testCaseNo;
                tc.FormName = GetCellString(ws, row, 2);
                tc.PaymentDate = GetCellString(ws, row, 3);
                tc.BatchSeqNo = GetCellString(ws, row, 4);
                tc.Category = GetCellString(ws, row, 5);
                tc.NormalOrAbnormal = GetCellString(ws, row, 6);
                tc.TargetNo = GetCellString(ws, row, 7);
                tc.TargetItem = GetCellString(ws, row, 8);
                tc.CheckContent = GetCellString(ws, row, 9);
                tc.ExpectedResult = GetCellString(ws, row, expectedResultCol);

                // 各入力値列
                foreach (var kv in columnFieldMap)
                {
                    if (kv.Key == expectedResultCol) continue;
                    string value = GetCellString(ws, row, kv.Key);
                    tc.InputValues[kv.Value] = value;
                }

                data.Cases.Add(tc);
                row++;
            }
        }

        // --- ヘルパーメソッド ---

        private string GetCellString(IXLWorksheet ws, int row, int col)
        {
            var cell = ws.Cell(row, col);
            if (cell == null || cell.IsEmpty()) return "";

            // 日付型のセルは YYYY/MM/DD 形式で返す
            if (cell.DataType == XLDataType.DateTime)
            {
                try
                {
                    DateTime dt = cell.GetDateTime();
                    return dt.ToString("yyyy/MM/dd");
                }
                catch { }
            }

            // NumberFormatに日付パターンが含まれる場合もチェック
            string fmt = cell.Style.NumberFormat.Format;
            if (fmt != null && (fmt.Contains("YY") || fmt.Contains("yy") || fmt.Contains("MM") || fmt.Contains("DD") || fmt.Contains("dd")))
            {
                try
                {
                    DateTime dt = cell.GetDateTime();
                    return dt.ToString("yyyy/MM/dd");
                }
                catch { }
            }

            return cell.GetString().Trim();
        }

        private int FindSectionRow(IXLWorksheet ws, string prefix)
        {
            int lastRow = ws.LastRowUsed() != null ? ws.LastRowUsed().RowNumber() : 0;
            for (int row = 1; row <= lastRow; row++)
            {
                string text = GetCellString(ws, row, 1);
                if (text.StartsWith(prefix)) return row;
            }
            return -1;
        }

        private string ExtractFormId(string title)
        {
            var match = Regex.Match(title, @"(ID[\w△\-]+)");
            return match.Success ? match.Groups[1].Value : "";
        }

        private string ExtractFieldNameFromHeader(string headerText)
        {
            string[] lines = headerText.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
            return lines.Length > 1 ? lines[lines.Length - 1].Trim() : headerText.Trim();
        }
    }
}
