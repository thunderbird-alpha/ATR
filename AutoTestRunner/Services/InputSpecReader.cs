using System;
using System.Collections.Generic;
using System.IO;
using ClosedXML.Excel;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【入力仕様書読み取り仕様】
    //
    // ■ ファイル配置
    //   ・Specs/ フォルダ内に団体ごとの入力仕様書(.xlsm)を配置
    //   ・ファイル名に団体名を含む（例: 外部設計書（入力編）_豊田市_帳票データ入力仕様_1.00.xlsm）
    //   ・ビルド時に出力フォルダにコピーされる (CopyToOutputDirectory=PreserveNewest)
    //
    // ■ 読み取り対象
    //   ・「入力物一覧」シート（全団体で共通構造）
    //   ・7行目: ヘッダ行
    //   ・8行目以降: データ行
    //     - S列(19): 帳票名（例: "収納合計票", "税（正規ＯＣＲ）", "個人市民税"）
    //     - BO列(67): 帳票種類マスタ名（4種類のみ: 合計票/収納日報/パンチ済通/OCR済通）
    //     - AO列(41): シート名（入力データ仕様のシート名）
    //
    // ■ マッピングルール
    //   帳票種類マスタ名 → ダッシュボードのエントリーボタン:
    //     合計票 → 合計票エントリー (idx=1)
    //     収納日報 → 日報エントリー (idx=0)
    //     パンチ済通 → パンチ済通エントリー (idx=2)
    //     OCR済通 → OCR済通エントリー (idx=3)
    //
    // ■ 帳票名の検索方式
    //   ・完全一致を優先
    //   ・不一致時: 先頭8文字一致 or 部分一致(contains) でフォールバック
    //
    // ■ 利用タイミング
    //   ・テスト実行時に団体が確定した時点でロード
    //   ・MainForm._inputSpec および TestEngine._inputSpec として保持
    //   ・エントリーボタンクリック時とシステムエラーリカバリ時に参照
    // ============================================================================
    /// <summary>
    /// 入力仕様書（外部設計書）を読み取り、帳票名→帳票種類マスタ名のマッピングを提供する。
    /// 「入力物一覧」シートの S列(19)=帳票名、BO列(67)=帳票種類マスタ名 を使用。
    /// 帳票種類マスタ名: 合計票 / 収納日報 / パンチ済通 / OCR済通
    /// </summary>
    public class InputSpecReader
    {
        /// <summary>帳票名 → 帳票種類マスタ名</summary>
        private readonly Dictionary<string, string> _formTypeMap;

        /// <summary>シート名(AO列) → 帳票種類マスタ名</summary>
        private readonly Dictionary<string, string> _sheetTypeMap;

        /// <summary>読み込んだファイルパス</summary>
        public string FilePath { get; private set; }

        /// <summary>対象団体名</summary>
        public string OrganizationName { get; private set; }

        public InputSpecReader()
        {
            _formTypeMap = new Dictionary<string, string>();
            _sheetTypeMap = new Dictionary<string, string>();
            FilePath = "";
            OrganizationName = "";
        }

        /// <summary>
        /// 指定団体の入力仕様書を Specs フォルダから検索して読み込む
        /// ファイル名に団体名を含むものを検索する
        /// </summary>
        /// <param name="specsFolder">Specs フォルダのパス</param>
        /// <param name="orgName">団体名（例: "豊田市"）</param>
        /// <returns>読み込み成功ならtrue</returns>
        public bool LoadByOrganization(string specsFolder, string orgName)
        {
            _formTypeMap.Clear();
            _sheetTypeMap.Clear();
            OrganizationName = orgName;

            if (!Directory.Exists(specsFolder)) return false;

            // ファイル名に団体名を含むものを検索
            string[] files = Directory.GetFiles(specsFolder, "*.xlsm");
            string targetFile = null;
            foreach (string f in files)
            {
                string fileName = Path.GetFileName(f);
                if (fileName.Contains(orgName))
                {
                    targetFile = f;
                    break;
                }
            }

            if (targetFile == null) return false;

            return LoadFromFile(targetFile);
        }

        /// <summary>
        /// 指定ファイルから入力物一覧を読み込む
        /// </summary>
        public bool LoadFromFile(string filePath)
        {
            _formTypeMap.Clear();
            _sheetTypeMap.Clear();
            FilePath = filePath;

            try
            {
                using (var wb = new XLWorkbook(filePath))
                {
                    IXLWorksheet ws;
                    if (!wb.TryGetWorksheet("入力物一覧", out ws))
                    {
                        return false;
                    }

                    // 7行目がヘッダ、8行目以降がデータ
                    int lastRow = ws.LastRowUsed() != null ? ws.LastRowUsed().RowNumber() : 50;

                    for (int r = 8; r <= lastRow; r++)
                    {
                        // S列(19) = 帳票名
                        string formName = GetCellString(ws, r, 19);
                        // BO列(67) = 帳票種類マスタ名
                        string formType = GetCellString(ws, r, 67);
                        // AO列(41) = シート名
                        string sheetName = GetCellString(ws, r, 41);

                        if (string.IsNullOrEmpty(formType)) continue;

                        // 帳票名→帳票種類（同名帳票は最初のものを優先）
                        if (!string.IsNullOrEmpty(formName) && !_formTypeMap.ContainsKey(formName))
                        {
                            _formTypeMap[formName] = formType;
                        }

                        // シート名→帳票種類
                        if (!string.IsNullOrEmpty(sheetName) && !_sheetTypeMap.ContainsKey(sheetName))
                        {
                            _sheetTypeMap[sheetName] = formType;
                        }
                    }
                }
                return _formTypeMap.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 帳票名からエントリーボタン種別を取得する
        /// 戻り値: "合計票" / "日報" / "パンチ" / "OCR" / null(不明)
        /// </summary>
        public string GetEntryButtonType(string formName)
        {
            if (string.IsNullOrEmpty(formName)) return null;

            // まず完全一致
            string formType = null;
            if (_formTypeMap.ContainsKey(formName))
            {
                formType = _formTypeMap[formName];
            }
            else
            {
                // 部分一致（帳票名の先頭が一致するものを探す）
                foreach (var kv in _formTypeMap)
                {
                    // 先頭8文字の一致で検索（テストデータ側の帳票名が短縮されている場合に対応）
                    string key8 = kv.Key.Length > 8 ? kv.Key.Substring(0, 8) : kv.Key;
                    string form8 = formName.Length > 8 ? formName.Substring(0, 8) : formName;
                    if (key8 == form8 || kv.Key.Contains(formName) || formName.Contains(kv.Key))
                    {
                        formType = kv.Value;
                        break;
                    }
                }
            }

            if (formType == null) return null;

            return MapFormTypeToButtonType(formType);
        }

        /// <summary>
        /// 帳票種類マスタ名からダッシュボードのボタン種別に変換
        /// </summary>
        public static string MapFormTypeToButtonType(string formTypeMasterName)
        {
            if (string.IsNullOrEmpty(formTypeMasterName)) return null;

            if (formTypeMasterName.Contains("合計票")) return "合計票";
            if (formTypeMasterName.Contains("収納日報") || formTypeMasterName.Contains("日報")) return "日報";
            if (formTypeMasterName.Contains("パンチ")) return "パンチ";
            if (formTypeMasterName.Contains("OCR")) return "OCR";

            return null;
        }

        /// <summary>
        /// 読み込み済みの帳票名→種類マッピングを返す（デバッグ用）
        /// </summary>
        public Dictionary<string, string> GetFormTypeMap()
        {
            return new Dictionary<string, string>(_formTypeMap);
        }

        private static string GetCellString(IXLWorksheet ws, int row, int col)
        {
            var cell = ws.Cell(row, col);
            if (cell == null || cell.IsEmpty()) return "";
            return cell.GetString().Trim();
        }
    }
}