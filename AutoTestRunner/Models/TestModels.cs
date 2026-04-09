using System;
using System.Collections.Generic;

namespace AutoTestRunner.Models
{
    // ============================================================================
    // 【データモデル仕様】
    //
    // ■ TestCase.InputValues (Dictionary<string, string>)
    //   ・キー: Excelの列ヘッダ名（フィールド名）
    //   ・値: テストケースの入力値
    //   ・列挙順 = Excel列順 = Web sortNo順のインデックスに対応（重要）
    //   ・重複キーは "_2" サフィックスで回避（例: "納付区分", "納付区分_2"）
    //   ・CD書き換え時はこの辞書の値が直接書き換えられる
    //
    // ■ TestResult
    //   ・テスト結果のUI表示用モデル（DataGridView表示に使用）
    //   ・DB保存は TestResultRecord（TestResultDatabase内）を使用
    //
    // ■ LogLevel
    //   ・Info(白), Warn(黄), Error(赤), Success(緑) でログの色分けに使用
    // ============================================================================

    /// <summary>
    /// チェック種別
    /// </summary>
    public enum CheckCategory
    {
        ToppanValidation,   // T_VAL_ : TOPPANバリデーション
        ToppanProof,        // T_PRF_ : TOPPANプルーフ
        DantaiValidation,   // D_VAL_ : 団体バリデーション
        DantaiProof         // D_PRF_ : 団体プルーフ
    }

    /// <summary>
    /// テスト対象の項目定義（■ 項目一覧セクション）
    /// </summary>
    public class FieldDefinition
    {
        public int No { get; set; }
        public string FieldName { get; set; }
        public int DigitCount { get; set; }
        public string CheckContent { get; set; }
        public string NormalValue { get; set; }
        public string TestFlag { get; set; }

        public FieldDefinition()
        {
            FieldName = "";
            CheckContent = "";
            NormalValue = "";
            TestFlag = "";
        }
    }

    /// <summary>
    /// テストケース（■ テストケース一覧セクション）
    /// </summary>
    public class TestCase
    {
        public string TestCaseNo { get; set; }
        public string FormName { get; set; }
        public string PaymentDate { get; set; }
        public string BatchSeqNo { get; set; }
        public string Category { get; set; }
        public string NormalOrAbnormal { get; set; }
        public string TargetNo { get; set; }
        public string TargetItem { get; set; }
        public string CheckContent { get; set; }
        public Dictionary<string, string> InputValues { get; set; }
        public string ExpectedResult { get; set; }

        public TestCase()
        {
            TestCaseNo = "";
            FormName = "";
            PaymentDate = "";
            BatchSeqNo = "";
            Category = "";
            NormalOrAbnormal = "";
            TargetNo = "";
            TargetItem = "";
            CheckContent = "";
            InputValues = new Dictionary<string, string>();
            ExpectedResult = "";
        }
    }

    /// <summary>
    /// テストシート全体のデータ
    /// </summary>
    public class TestSheetData
    {
        public string SheetName { get; set; }
        public string FormId { get; set; }
        public CheckCategory CheckType { get; set; }
        public List<FieldDefinition> Fields { get; set; }
        public List<TestCase> Cases { get; set; }

        public TestSheetData()
        {
            SheetName = "";
            FormId = "";
            Fields = new List<FieldDefinition>();
            Cases = new List<TestCase>();
        }

        /// <summary>
        /// バリデーション系かどうか
        /// </summary>
        public bool IsValidation
        {
            get
            {
                return CheckType == CheckCategory.ToppanValidation
                    || CheckType == CheckCategory.DantaiValidation;
            }
        }

        /// <summary>
        /// プルーフ系かどうか
        /// </summary>
        public bool IsProof
        {
            get
            {
                return CheckType == CheckCategory.ToppanProof
                    || CheckType == CheckCategory.DantaiProof;
            }
        }
    }

    /// <summary>
    /// テスト実行結果
    /// </summary>
    public class TestResult
    {
        public string TestCaseNo { get; set; }
        public string SheetName { get; set; }
        public string Category { get; set; }
        public string NormalOrAbnormal { get; set; }
        public string ExpectedResult { get; set; }
        public string ActualResult { get; set; }
        public bool IsPass { get; set; }
        public string ErrorDetail { get; set; }
        public string ScreenshotPath { get; set; }
        public DateTime ExecutedAt { get; set; }
        public TimeSpan Duration { get; set; }

        public TestResult()
        {
            TestCaseNo = "";
            SheetName = "";
            Category = "";
            NormalOrAbnormal = "";
            ExpectedResult = "";
            ActualResult = "";
            ErrorDetail = "";
            ScreenshotPath = "";
            ExecutedAt = DateTime.Now;
        }
    }

    /// <summary>
    /// ログレベル
    /// </summary>
    public enum LogLevel
    {
        Info,
        Warn,
        Error,
        Success
    }
}
