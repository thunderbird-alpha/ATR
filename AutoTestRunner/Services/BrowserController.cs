using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Web.WebView2.Core;

namespace AutoTestRunner.Services
{
    // ============================================================================
    // 【ブラウザ操作仕様】
    //
    // ■ 初期化 (InitializeAsync)
    //   ・SOCKSプロキシ: 設定ファイルの値を使用（UIには非表示）
    //     - Environment.MachineName == "tsr-new" なら自動有効、それ以外は無効
    //   ・SSL証明書エラーは自動スキップ
    //
    // ■ React互換の入力方式
    //   ・Reactアプリのため、単純にel.value=xでは状態が更新されない
    //   ・nativeInputValueSetter パターンを使用:
    //     Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value').set
    //     → el.dispatchEvent(new Event('input', {bubbles: true}))
    //
    // ■ フィールド入力 (FillEntryFieldsNormalizedAsync)
    //   ・Excel InputValues の列挙順 と Web の sortNo 順を 1:1 で対応
    //   ・limit = Min(webFieldCount, excelValueCount) で入力
    //     → Excelの項目数がWebより多くても、Web分だけ入力される
    //
    // ■ エントリーボタン (ClickEntryButtonAsync)
    //   ・引数 buttonType で押下ボタンを指定: "日報"/"合計票"/"パンチ"/"OCR"/null
    //   ・ダッシュボードのボタン順: 0=日報, 1=合計票, 2=パンチ帳票, 3=OCR帳票
    //   ・buttonType=null の場合はOCR(idx=3)→パンチ(idx=2)の順で自動試行
    //   ・buttonType は InputSpecReader の結果から決定される（帳票名ではない）
    //
    // ■ フィールド別エラー取得 (GetAllFieldValidationErrorsAsync)
    //   ・sortNo順の各フィールドを走査し、エラーがあるフィールド情報を返す
    //   ・FieldError: Index(0始まり), Label, FieldId, ErrorMessage
    //
    // ■ システムエラーページ検出 (IsOnSystemErrorPageAsync)
    //   ・form[action="/error/redirect"] の存在で検出
    //   ・フォールバック: 「予期しないエラーが発生しました」テキストで検出
    //
    // ■ 文字列正規化 (NormalizeToHalfWidth)
    //   ・全角英数→半角、全角カナ→半角カナ への変換
    //   ・CD項目の比較やフィールド名マッチングで使用
    // ============================================================================
    /// <summary>
    /// WebView2を使用してブラウザ操作を行うコントローラ
    /// ページ遷移・フォーム入力・ボタンクリック・エラー取得等を提供
    /// </summary>
    public class BrowserController
    {
        private readonly WebView2 _webView;
        private int _defaultWaitMs;
        public Action<string> Logger { get; set; }

        public BrowserController(WebView2 webView, int defaultWaitMs)
        {
            _webView = webView;
            _defaultWaitMs = defaultWaitMs;
        }

        /// <summary>
        /// WebView2をSOCKSプロキシ付きで初期化
        /// </summary>
        public async Task InitializeAsync(bool useSocksProxy, string proxyHost, int proxyPort)
        {
            string args = useSocksProxy
                ? string.Format("--proxy-server=socks5://{0}:{1}", proxyHost, proxyPort)
                : "";

            // 証明書エラーを無視するフラグを追加
            if (!string.IsNullOrEmpty(args))
            {
                args += " --ignore-certificate-errors";
            }
            else
            {
                args = "--ignore-certificate-errors";
            }

            var env = await CoreWebView2Environment.CreateAsync(
                null, null, new CoreWebView2EnvironmentOptions(args));

            await _webView.EnsureCoreWebView2Async(env);

            // ServerCertificateErrorDetected イベントで証明書エラーを許可
            _webView.CoreWebView2.ServerCertificateErrorDetected += OnCertificateError;
        }

        /// <summary>
        /// WebView2をプロキシなしで初期化
        /// </summary>
        public async Task InitializeAsync()
        {
            var env = await CoreWebView2Environment.CreateAsync(
                null, null, new CoreWebView2EnvironmentOptions("--ignore-certificate-errors"));

            await _webView.EnsureCoreWebView2Async(env);

            _webView.CoreWebView2.ServerCertificateErrorDetected += OnCertificateError;
        }

        /// <summary>
        /// SSL証明書エラーを無視して接続を許可
        /// </summary>
        private void OnCertificateError(object sender, CoreWebView2ServerCertificateErrorDetectedEventArgs e)
        {
            e.Action = CoreWebView2ServerCertificateErrorAction.AlwaysAllow;
        }

        /// <summary>
        /// WebView2のキャッシュ・Cookie・閲覧データをすべて削除する
        /// </summary>
        public async Task ClearBrowsingDataAsync()
        {
            if (_webView != null && _webView.CoreWebView2 != null)
            {
                await _webView.CoreWebView2.Profile.ClearBrowsingDataAsync();
            }
        }

        /// <summary>
        /// 指定URLに遷移して読み込み完了まで待機（タイムアウト付き）
        /// </summary>
        public async Task NavigateAsync(string url, int timeoutMs = 120000)
        {
            var tcs = new TaskCompletionSource<bool>();
            EventHandler<CoreWebView2NavigationCompletedEventArgs> handler = null;
            handler = (s, e) =>
            {
                _webView.NavigationCompleted -= handler;
                tcs.TrySetResult(e.IsSuccess);
            };
            _webView.NavigationCompleted += handler;
            _webView.Source = new Uri(url);

            // タイムアウト付きで待機
            var completed = await Task.WhenAny(tcs.Task, Task.Delay(timeoutMs));
            if (completed != tcs.Task)
            {
                // タイムアウト: ハンドラ除去
                _webView.NavigationCompleted -= handler;
            }

            await Task.Delay(_defaultWaitMs);
        }

        /// <summary>
        /// 現在のURLを取得
        /// </summary>
        public string GetCurrentUrl()
        {
            return _webView.Source != null ? _webView.Source.ToString() : "";
        }

        /// <summary>
        /// URLが指定パターンを含むまで待機
        /// </summary>
        public async Task<bool> WaitForUrlContainsAsync(string urlPart, int timeoutMs,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken))
        {
            int elapsed = 0;
            int interval = 300;
            while (elapsed < timeoutMs)
            {
                ct.ThrowIfCancellationRequested();
                string current = GetCurrentUrl();
                if (current.Contains(urlPart)) return true;
                await Task.Delay(interval, ct);
                elapsed += interval;
            }
            return false;
        }

        /// <summary>
        /// JavaScript実行（戻り値あり）
        /// </summary>
        public async Task<string> ExecuteScriptAsync(string script)
        {
            return await _webView.CoreWebView2.ExecuteScriptAsync(script);
        }

        // ================================================
        // ログインページ操作
        // ================================================

        /// <summary>
        /// ログインIDとパスワードを入力してログインボタンをクリック
        /// React対応: nativeInputValueSetter で値を設定し、React が検知する input イベントを発火
        /// </summary>
        public async Task LoginAsync(string loginId, string password)
        {
            // React の input に値を設定するヘルパー関数を注入
            string setValueScript = @"
                (function() {
                    window.__setReactValue = function(el, value) {
                        var nativeSetter = Object.getOwnPropertyDescriptor(
                            window.HTMLInputElement.prototype, 'value').set;
                        nativeSetter.call(el, value);
                        el.dispatchEvent(new Event('input', {bubbles: true}));
                        el.dispatchEvent(new Event('change', {bubbles: true}));
                    };
                    return 'ready';
                })();
            ";
            await ExecuteScriptAsync(setValueScript);

            // ログインID を入力
            string idScript = string.Format(@"
                (function() {{
                    var el = document.getElementById('loginId');
                    if (!el) {{
                        var inputs = document.querySelectorAll('input');
                        for (var i = 0; i < inputs.length; i++) {{
                            if (inputs[i].type === 'text' || inputs[i].type === 'email') {{ el = inputs[i]; break; }}
                        }}
                    }}
                    if (el) {{ el.focus(); window.__setReactValue(el, '{0}'); el.blur(); }}
                    return el ? 'ok' : 'not_found';
                }})();
            ", EscapeJs(loginId));
            await ExecuteScriptAsync(idScript);
            await Task.Delay(300);

            // パスワード を入力
            string pwScript = string.Format(@"
                (function() {{
                    var el = document.getElementById('password');
                    if (!el) {{
                        var inputs = document.querySelectorAll('input[type=""password""]');
                        if (inputs.length > 0) el = inputs[0];
                    }}
                    if (el) {{ el.focus(); window.__setReactValue(el, '{0}'); el.blur(); }}
                    return el ? 'ok' : 'not_found';
                }})();
            ", EscapeJs(password));
            await ExecuteScriptAsync(pwScript);
            await Task.Delay(300);

            // ログインボタンをクリック
            string clickScript = @"
                (function() {
                    var btn = document.querySelector(""button[type='submit']"");
                    if (!btn) {
                        var buttons = document.querySelectorAll('button');
                        for (var i = 0; i < buttons.length; i++) {
                            if (buttons[i].textContent.indexOf('ログイン') >= 0) { btn = buttons[i]; break; }
                        }
                    }
                    if (btn && !btn.disabled) { btn.click(); return 'clicked'; }
                    if (btn && btn.disabled) { return 'disabled'; }
                    return 'not_found';
                })();
            ";
            await ExecuteScriptAsync(clickScript);
        }

        // ================================================
        // 団体選択ページ操作
        // ================================================

        /// <summary>
        /// 団体選択ページのテーブルから団体名一覧を取得
        /// 各団体の名前・公金日・エントリー/ベリファイ/SV未処理件数を返す
        /// テーブルのヘッダ行を解析して公金日列を自動検出する
        /// </summary>
        public async Task<List<OrganizationInfo>> GetOrganizationListAsync()
        {
            string script = @"
                (function() {
                    var result = [];
                    var tables = document.querySelectorAll('table');
                    if (tables.length === 0) return JSON.stringify(result);
                    var table = tables[0];
                    var rows = table.querySelectorAll('tr');
                    if (rows.length === 0) return JSON.stringify(result);

                    // ヘッダ行から公金日列のインデックスを検出
                    var headerRow = rows[0];
                    var headers = headerRow.querySelectorAll('th, td');
                    var dateColIdx = -1;
                    var orgColIdx = 1;
                    for (var h = 0; h < headers.length; h++) {
                        var ht = headers[h].textContent.trim();
                        if (ht.indexOf('公金日') >= 0 || ht.indexOf('納入日') >= 0 || ht.indexOf('日付') >= 0) {
                            dateColIdx = h;
                        }
                    }

                    // データ行を解析
                    for (var i = 1; i < rows.length; i++) {
                        var cells = rows[i].querySelectorAll('td');
                        if (cells.length < 3) continue;
                        var orgName = cells[orgColIdx] ? cells[orgColIdx].textContent.trim() : '';
                        if (!orgName || orgName.length === 0) continue;

                        // 公金日を取得
                        // 実際のDOM: cells[3]が公金日列
                        var payDate = '';
                        if (dateColIdx >= 0 && dateColIdx < cells.length) {
                            payDate = cells[dateColIdx].textContent.trim();
                        }

                        // ヘッダから見つからなかった場合はcells[3]を直接チェック
                        if (!payDate && cells.length > 3) {
                            var ct = cells[3].textContent.trim();
                            if (/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(ct)) {
                                payDate = ct;
                            }
                        }

                        // それでも見つからなければ日付形式の値を探す
                        if (!payDate) {
                            for (var c = 2; c < Math.min(cells.length, 7); c++) {
                                var ct = cells[c].textContent.trim();
                                if (/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(ct)) {
                                    payDate = ct;
                                    break;
                                }
                            }
                        }

                        var entry = 0; var verify = 0; var sv = 0;
                        if (cells.length >= 11) {
                            entry = parseInt(cells[8] ? cells[8].textContent.trim() : '0') || 0;
                            verify = parseInt(cells[9] ? cells[9].textContent.trim() : '0') || 0;
                            sv = parseInt(cells[10] ? cells[10].textContent.trim() : '0') || 0;
                        }

                        result.push({
                            name: orgName,
                            paymentDate: payDate,
                            entryCount: entry,
                            verifyCount: verify,
                            svCount: sv,
                            rowIndex: i
                        });
                    }
                    return JSON.stringify(result);
                })();
            ";
            string json = CleanScriptResult(await ExecuteScriptAsync(script));
            try
            {
                var list = Newtonsoft.Json.JsonConvert.DeserializeObject<List<OrganizationInfo>>(json);
                return list ?? new List<OrganizationInfo>();
            }
            catch
            {
                return new List<OrganizationInfo>();
            }
        }

        /// <summary>
        /// 団体選択ページで、団体名と公金日に一致する行をクリック
        /// paymentDate が空の場合は団体名のみで判定
        /// </summary>
        public async Task<bool> ClickOrganizationRowByDateAsync(string orgName, string paymentDate)
        {
            // paymentDate の各種フォーマットに対応（"2024/04/01" → "2024/4/1" や "2024-04-01" にもマッチ）
            string script = string.Format(@"
                (function() {{
                    var targetOrg = '{0}';
                    var targetDate = '{1}';

                    // 日付正規化: 0埋めなし形式も比較対象にする
                    function normalizeDate(d) {{
                        if (!d) return '';
                        d = d.replace(/-/g, '/').trim();
                        // 0埋め除去: 2024/04/01 → 2024/4/1
                        var parts = d.split('/');
                        if (parts.length === 3) {{
                            return parseInt(parts[0]) + '/' + parseInt(parts[1]) + '/' + parseInt(parts[2]);
                        }}
                        return d;
                    }}
                    var normTarget = normalizeDate(targetDate);

                    var tables = document.querySelectorAll('table');
                    if (tables.length === 0) return 'no_table';
                    var rows = tables[0].querySelectorAll('tr');

                    for (var i = 1; i < rows.length; i++) {{
                        var cells = rows[i].querySelectorAll('td');
                        if (cells.length < 3) continue;
                        var orgCell = cells[1] ? cells[1].textContent.trim() : '';
                        if (orgCell.indexOf(targetOrg) < 0) continue;

                        // 公金日が指定されている場合はマッチを試みる
                        if (targetDate) {{
                            var found = false;
                            for (var c = 2; c < Math.min(cells.length, 7); c++) {{
                                var ct = cells[c].textContent.trim();
                                if (normalizeDate(ct) === normTarget || ct === targetDate) {{
                                    found = true;
                                    break;
                                }}
                            }}
                            if (!found) continue;
                        }}

                        // マッチした行をクリック
                        var btn = cells[0].querySelector('span, a, button, [role=""button""]');
                        if (btn) {{ btn.click(); return 'clicked'; }}
                        cells[0].click();
                        return 'clicked';
                    }}
                    return 'not_found';
                }})();
            ", EscapeJs(orgName), EscapeJs(paymentDate));

            string result = await ExecuteScriptAsync(script);
            return result != null && result.Contains("clicked");
        }

        /// <summary>
        /// 団体選択ページで、指定条件に合う行の要確認ボタンをクリック
        /// clickType: "entry"(エントリー未処理>=1), "verify"(ベリファイ未処理>=1), "sv"(SV未処理>=1)
        /// </summary>
        public async Task<bool> ClickOrganizationRowAsync(string orgName, string clickType)
        {
            // テーブルの各行を走査し、団体名と未処理件数の条件に合う行を探す
            // 実際のDOM列: 0=要確認, 1=団体名, 2=時限, 3=公金日, 4=総数,
            //   5=日報, 6=OCR帳票, 7=パンチ帳票, 8=エントリー未処理, 9=ベリファイ未処理, 10=SV未処理
            string colIndex;
            switch (clickType)
            {
                case "entry": colIndex = "8"; break;    // エントリー未処理列
                case "verify": colIndex = "9"; break;   // ベリファイ未処理列
                case "sv": colIndex = "10"; break;      // SV未処理列
                default: colIndex = "8"; break;
            }

            string script = string.Format(@"
                (function() {{
                    var rows = document.querySelectorAll('tr');
                    for (var i = 0; i < rows.length; i++) {{
                        var cells = rows[i].querySelectorAll('td');
                        if (cells.length < 11) continue;
                        var orgCell = cells[1] ? cells[1].textContent.trim() : '';
                        var countCell = cells[{1}] ? cells[{1}].textContent.trim() : '0';
                        var count = parseInt(countCell) || 0;
                        if (orgCell.indexOf('{0}') >= 0 && count >= 1) {{
                            var btn = cells[0].querySelector('span, a, button, [role=""button""]');
                            if (btn) {{ btn.click(); return 'clicked'; }}
                            cells[0].click();
                            return 'clicked';
                        }}
                    }}
                    return 'not_found';
                }})();
            ", EscapeJs(orgName), colIndex);

            string result = await ExecuteScriptAsync(script);
            return result != null && result.Contains("clicked");
        }

        // ================================================
        // ダッシュボードページ操作
        // ================================================

        /// <summary>
        /// ダッシュボードのエントリー/ベリファイ/SV確認ボタンをクリック
        /// formType: "日報", "合計票", "パンチ帳票", "OCR帳票"
        /// buttonType: "entry", "verify", "sv"
        /// </summary>
        public async Task ClickDashboardButtonAsync(string formType, string buttonType)
        {
            string buttonLabel;
            switch (buttonType)
            {
                case "entry": buttonLabel = "エントリー"; break;
                case "verify": buttonLabel = "ベリファイ"; break;
                case "sv": buttonLabel = "SV確認"; break;
                default: buttonLabel = "エントリー"; break;
            }

            string script = string.Format(@"
                (function() {{
                    var allText = document.body.querySelectorAll('*');
                    var sectionFound = false;
                    for (var i = 0; i < allText.length; i++) {{
                        var el = allText[i];
                        if (el.textContent.trim() === '{0}') sectionFound = true;
                        if (sectionFound && el.tagName === 'BUTTON' && el.textContent.trim().indexOf('{1}') >= 0) {{
                            el.click();
                            return 'clicked';
                        }}
                    }}
                    return 'not_found';
                }})();
            ", EscapeJs(formType), EscapeJs(buttonLabel));

            await ExecuteScriptAsync(script);
        }

        /// <summary>
        /// ダッシュボードの「整合性チェック」ボタンをクリック
        /// </summary>
        public async Task ClickConsistencyCheckAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        if (buttons[i].textContent.indexOf('整合性チェック') >= 0) {
                            buttons[i].click();
                            return 'clicked';
                        }
                    }
                    return 'not_found';
                })();
            ";
            await ExecuteScriptAsync(script);
        }

        /// <summary>
        /// ダッシュボードの「整合性チェックエラー」件数を取得
        /// </summary>
        public async Task<string> GetConsistencyErrorCountAsync()
        {
            string script = @"
                (function() {
                    var els = document.body.querySelectorAll('*');
                    for (var i = 0; i < els.length; i++) {
                        var t = els[i].textContent.trim();
                        if (t.indexOf('整合性チェックエラー') >= 0) {
                            var m = t.match(/(\d+)\s*件/);
                            if (m) return m[1];
                        }
                    }
                    return '0';
                })();
            ";
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 整合性チェックエラー一覧のテキストを取得
        /// </summary>
        public async Task<string> GetConsistencyErrorListAsync()
        {
            // 整合性チェックエラータブをクリックしてから中身を取得
            string script = @"
                (function() {
                    var tabs = document.querySelectorAll('button, [role=""tab""], a');
                    for (var i = 0; i < tabs.length; i++) {
                        if (tabs[i].textContent.indexOf('整合性チェックエラー') >= 0) {
                            tabs[i].click();
                            break;
                        }
                    }
                    // エラーテーブルの内容を取得
                    var table = document.querySelector('table');
                    if (table) return table.innerText;
                    return document.body.innerText.substring(0, 2000);
                })();
            ";
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        // ================================================
        // 帳票判定SV確認ページ操作
        // ================================================

        /// <summary>
        /// ダッシュボードの「SV確認 N件」ボタンをクリックして帳票判定SV確認画面へ遷移
        /// </summary>
        public async Task<bool> ClickSvConfirmButtonAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        var t = buttons[i].textContent.trim();
                        if (t.indexOf('SV確認') >= 0 && t.indexOf('件') >= 0) {
                            // 件数が0件でないことを確認
                            var m = t.match(/(\d+)\s*件/);
                            if (m && parseInt(m[1]) > 0) {
                                buttons[i].click();
                                return 'clicked:' + t;
                            }
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("clicked");
        }

        /// <summary>
        /// 帳票判定SV確認画面で、現在表示中の帳票のヘッダ情報を取得
        /// (公金日、帳票区分、受付時刻、団体名)
        /// </summary>
        public async Task<Dictionary<string, string>> GetSvConfirmHeaderAsync()
        {
            string script = @"
                (function() {
                    var result = {};
                    var labels = ['公金日', '帳票区分', '受付時刻', '団体名'];
                    // ヘッダ部分はラベルとその下に値が並ぶ構造
                    var allEls = document.querySelectorAll('div, span, p, td');
                    for (var j = 0; j < labels.length; j++) {
                        for (var i = 0; i < allEls.length; i++) {
                            var t = allEls[i].textContent.trim();
                            if (t === labels[j] && allEls[i].children.length === 0) {
                                // 次の兄弟要素または親の次の兄弟要素から値を取得
                                var next = allEls[i].nextElementSibling;
                                if (!next) {
                                    var parent = allEls[i].parentElement;
                                    if (parent) next = parent.nextElementSibling;
                                }
                                if (next) result[labels[j]] = next.textContent.trim();
                                break;
                            }
                        }
                    }
                    return JSON.stringify(result);
                })();
            ";
            string json = CleanScriptResult(await ExecuteScriptAsync(script));
            try
            {
                return Newtonsoft.Json.JsonConvert.DeserializeObject<Dictionary<string, string>>(json)
                    ?? new Dictionary<string, string>();
            }
            catch
            {
                return new Dictionary<string, string>();
            }
        }

        /// <summary>
        /// 帳票判定SV確認画面の帳票種別リストから指定した帳票IDに一致する項目を選択
        /// formIdPrefix: "81", "62", "330" など（帳票IDの番号部分）
        /// formTypeName: "81_税（正規ＯＣＲ）" のようなフルネーム（部分一致で検索）
        /// どちらかが一致すればクリック。両方空の場合はリスト先頭を選択
        /// </summary>
        /// <summary>
        /// 帳票画像（2値化PNG）の背景色を検出する
        /// 戻り値: 'black' / 'white' / 'loading' / 'unknown'
        /// </summary>
        public async Task<string> DetectFormImageBgAsync()
        {
            string script = @"
                (function(){
                    // 帳票画像のみを対象にする（src に '/image?' を含むもののみ）
                    // src の変更を MutationObserver で追跡し、新しい画像の load 完了まで loading を返す
                    function trackImg(im){
                        if (im.__bgTracked) return;
                        im.__bgTracked = true;
                        im.__bgLoading = (!im.complete || !im.naturalWidth);
                        var mo = new MutationObserver(function(muts){
                            for (var j=0;j<muts.length;j++){
                                if (muts[j].attributeName==='src') {
                                    im.__bgLoading = true;
                                    im.__bgSrcChangedAt = Date.now();
                                    break;
                                }
                            }
                        });
                        mo.observe(im,{attributes:true,attributeFilter:['src']});
                        im.addEventListener('load', function(){ this.__bgLoading=false; });
                        im.addEventListener('error', function(){ this.__bgLoading=false; });
                    }
                    // ローディングスピナー / スケルトンが表示されている間は判定を保留する
                    // 当該サイトは Tailwind の animate-spin / animate-pulse を使用
                    var spinnerSelectors = [
                        '[role=progressbar]',
                        '.animate-spin','.animate-pulse',
                        '[class*=spinner]','[class*=Spinner]',
                        '[class*=loading]','[class*=Loading]',
                        '[class*=loader]','[class*=Loader]',
                        '[class*=CircularProgress]','[class*=circular-progress]',
                        '[class*=skeleton]','[class*=Skeleton]'
                    ];
                    var spinnerSeen = false;
                    for (var s=0;s<spinnerSelectors.length;s++){
                        var els = document.querySelectorAll(spinnerSelectors[s]);
                        for (var e=0;e<els.length;e++){
                            var sp = els[e];
                            // position:fixed では offsetParent が null になるので使用しない
                            var cs = window.getComputedStyle(sp);
                            if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                            var r = sp.getBoundingClientRect();
                            if (r.width < 8 || r.height < 8) continue;
                            spinnerSeen = true; break;
                        }
                        if (spinnerSeen) break;
                    }
                    if (spinnerSeen) {
                        window.__bgSpinnerLastSeen = Date.now();
                        return 'loading';
                    }
                    // スピナー消失後は1秒経過するまで判定を保留
                    if (window.__bgSpinnerLastSeen && (Date.now() - window.__bgSpinnerLastSeen) < 1000) {
                        return 'loading';
                    }
                    // 帳票画像は必ず //*[@id=""pane_left""]//img[@alt=""帳票画像""] の src から取得する
                    var pane = document.getElementById('pane_left');
                    if (!pane) return 'unknown';
                    var img = pane.querySelector('img[alt=""帳票画像""]');
                    if (!img) return 'unknown';
                    var src = img.src || '';
                    if (!src) return 'unknown';
                    // src 単位で fetch → blob → ImageBitmap → canvas で平均輝度を算出し結果をキャッシュ
                    if (!window.__bgFetchMap) window.__bgFetchMap = {};
                    var entry = window.__bgFetchMap[src];
                    if (entry && entry.status === 'done') {
                        return entry.verdict + '|' + src;
                    }
                    if (entry && entry.status === 'loading') {
                        return 'loading';
                    }
                    // 新規エントリ: fetch を起動
                    window.__bgFetchMap[src] = { status: 'loading' };
                    (function(u){
                        fetch(u, { credentials: 'include', cache: 'no-store' })
                            .then(function(r){ if (!r.ok) throw new Error('http '+r.status); return r.blob(); })
                            .then(function(b){
                                if (typeof createImageBitmap === 'function') {
                                    return createImageBitmap(b);
                                }
                                return new Promise(function(res, rej){
                                    var url = URL.createObjectURL(b);
                                    var im2 = new Image();
                                    im2.onload = function(){ res(im2); URL.revokeObjectURL(url); };
                                    im2.onerror = function(){ rej(new Error('img load')); URL.revokeObjectURL(url); };
                                    im2.src = url;
                                });
                            })
                            .then(function(bmp){
                                var W=32,H=32;
                                var cv=document.createElement('canvas');
                                cv.width=W; cv.height=H;
                                var ctx=cv.getContext('2d');
                                ctx.drawImage(bmp,0,0,W,H);
                                var data=ctx.getImageData(0,0,W,H).data;
                                var sum=0,n=0;
                                for(var p=0;p<data.length;p+=4){sum+=(data[p]+data[p+1]+data[p+2])/3;n++;}
                                var avg=sum/n;
                                window.__bgFetchMap[u] = { status:'done', verdict: (avg<128)?'black':'white' };
                            })
                            .catch(function(e){
                                window.__bgFetchMap[u] = { status:'error', verdict:'unknown' };
                            });
                    })(src);
                    return 'loading';
                })();
            ";
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 背景色を 2 回サンプリングして一致した場合のみ確定する（画像読込中の誤判定対策）
        /// 一致するまで最大 maxRetries 回試行
        /// </summary>
        public async Task<string> DetectFormImageBgStableAsync(int maxWaitMs = 120000)
        {
            // 帳票画像のロード完了 + src が安定 + 3 回連続同一判定 が取れるまで待機
            // ※ 前ページの画像が残っている場合の誤判定を完全に排除するため、
            //   src と verdict の両方が 3 連続一致した場合のみ確定とする
            int elapsed = 0;
            string lastVerdict = null, lastSrc = null;
            int agreeCount = 0;
            while (elapsed < maxWaitMs)
            {
                string raw = await DetectFormImageBgAsync();
                if (raw == "loading" || raw == "unknown" || string.IsNullOrEmpty(raw))
                {
                    if (Logger != null) Logger(string.Format("帳票背景判定: {0} (経過 {1}ms)", string.IsNullOrEmpty(raw) ? "empty" : raw, elapsed));
                    agreeCount = 0;
                    lastVerdict = null; lastSrc = null;
                    await Task.Delay(400);
                    elapsed += 400;
                    continue;
                }
                int sep = raw.IndexOf('|');
                string verdict = sep > 0 ? raw.Substring(0, sep) : raw;
                string src = sep > 0 ? raw.Substring(sep + 1) : "";
                if (verdict == lastVerdict && src == lastSrc)
                {
                    agreeCount++;
                    if (agreeCount >= 2) return verdict; // 初回 + 一致 2 回 = 計 3 回
                }
                else
                {
                    agreeCount = 0;
                }
                lastVerdict = verdict;
                lastSrc = src;
                await Task.Delay(350);
                elapsed += 350;
            }
            return lastVerdict ?? "unknown";
        }

        public async Task<string> SelectSvFormTypeAsync(string formIdPrefix, string formTypeName)
        {
            // 背景色は呼び出し元で確定済みの値を使う
            return await SelectSvFormTypeAsync(formIdPrefix, formTypeName, "");
        }

        public async Task<string> SelectSvFormTypeAsync(string formIdPrefix, string formTypeName, string bgOverride)
        {
            string script;
            if (!string.IsNullOrEmpty(formIdPrefix) || !string.IsNullOrEmpty(formTypeName))
            {
                script = string.Format(@"
                    (function() {{
                        var prefix = '{0}';
                        var fullName = '{1}';
                        var bg = '{2}';
                        // 帳票種別選択リストの項目を探す（右側のリスト）
                        // 実際のDOM: 「330 _税納付書」「81  _税（正規ＯＣＲ）」のように番号と_の間にスペースあり
                        var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                        var candidates = [];
                        for (var i = 0; i < items.length; i++) {{
                            var t = items[i].textContent.trim();
                            // 「NNN_xxxx」「NNN _xxxx」「NNN  _xxxx」形式（スペース有無両対応）
                            if (t.match(/^\d+\s*[_＿]/) && t.length <= 80) {{
                                if (items[i].children.length <= 3) {{
                                    candidates.push({{el: items[i], text: t}});
                                }}
                            }}
                        }}
                        if (candidates.length === 0) {{
                            return 'no_candidates';
                        }}
                        // 親要素を除外: 別候補を子孫に含む要素は除外（最深の項目だけ残す）
                        var leaves = [];
                        for (var i = 0; i < candidates.length; i++) {{
                            var hasInner = false;
                            for (var j = 0; j < candidates.length; j++) {{
                                if (i !== j && candidates[i].el !== candidates[j].el
                                    && candidates[i].el.contains(candidates[j].el)) {{
                                    hasInner = true; break;
                                }}
                            }}
                            if (!hasInner) leaves.push(candidates[i]);
                        }}
                        candidates = leaves;
                        if (candidates.length === 0) {{
                            return 'no_candidates';
                        }}
                        // スペースを正規化するヘルパー: '81  _税' → '81_税'
                        function norm(s) {{
                            return s.replace(/\s+/g, '').replace(/＿/g, '_').replace(/（/g, '(').replace(/）/g, ')');
                        }}
                        // 候補テキストの番号部分から数字のみ抽出するヘルパー
                        // 「_」で分割して番号部分を取得し、非数字を除去して数字だけ連結
                        // 例: '200 _収納合計票' → '200', '0100 _xxx' → '0100'
                        // ※ 0100 と 010 は別帳票。全桁の数字を保持して完全一致で比較する
                        function extractDigits(s) {{
                            var parts = s.split(/[_＿]/);
                            var numPart = parts[0] || '';
                            return numPart.replace(/[^0-9]/g, '');
                        }}
                        // 選択した要素にスクロールしてからクリックするヘルパー
                        function selectAndScroll(el) {{
                            try {{ el.scrollIntoView({{block: 'center', inline: 'nearest', behavior: 'auto'}}); }} catch(e) {{}}
                            el.click();
                        }}
                        // 背景色 (bg) は呼び出し元 (C# 側) で 2 回サンプリング一致確認済みの値を使用する
                        // 黒背景 → 「合計票」を含むものだけ
                        // 白背景 → 「合計票」を含まないものだけ
                        if (bg === 'black') {{
                            var filtered = [];
                            for (var c = 0; c < candidates.length; c++) {{
                                if (candidates[c].text.indexOf('合計票') >= 0) filtered.push(candidates[c]);
                            }}
                            if (filtered.length > 0) candidates = filtered;
                        }} else if (bg === 'white') {{
                            var filtered = [];
                            for (var c = 0; c < candidates.length; c++) {{
                                if (candidates[c].text.indexOf('合計票') < 0) filtered.push(candidates[c]);
                            }}
                            if (filtered.length > 0) candidates = filtered;
                        }}
                        // Step 0: fullName を最優先でマッチング
                        // 候補テキストと fullName の正規化後の共通部分長でスコアリングし、最良候補を選ぶ
                        // 括弧内の特定文字列等は判定に使わない（帳票ごとに異なるため汎用的な類似度で比較）
                        if (fullName) {{
                            var normFull0 = norm(fullName);
                            var best = null;
                            var bestScore = -1;
                            for (var c = 0; c < candidates.length; c++) {{
                                var nt = norm(candidates[c].text);
                                var score = 0;
                                if (normFull0 && nt.indexOf(normFull0) >= 0) score += 10000;
                                if (prefix && extractDigits(candidates[c].text) === prefix) score += 100;
                                // 最長一致長(連続部分文字列)をスコアに加算
                                if (normFull0) {{
                                    var maxLen = 0;
                                    for (var L = Math.min(normFull0.length, 40); L >= 2; L--) {{
                                        var found = false;
                                        for (var s = 0; s + L <= normFull0.length; s++) {{
                                            if (nt.indexOf(normFull0.substr(s, L)) >= 0) {{ maxLen = L; found = true; break; }}
                                        }}
                                        if (found) break;
                                    }}
                                    score += maxLen;
                                }}
                                if (score > bestScore) {{ bestScore = score; best = candidates[c]; }}
                            }}
                            // 十分な一致長(>=4文字)があれば確定
                            if (best && bestScore >= 4) {{
                                // 同一テキストの候補が複数あるかチェック（ID・帳票名が完全一致する重複）
                                var bestNorm = norm(best.text);
                                var dupCount = 0;
                                for (var c = 0; c < candidates.length; c++) {{
                                    if (norm(candidates[c].text) === bestNorm) dupCount++;
                                }}
                                if (dupCount > 1) {{
                                    // 重複あり → クリックせずに呼び出し元に通知
                                    return 'duplicate:' + dupCount + ':' + best.text;
                                }}
                                selectAndScroll(best.el);
                                return 'selected:' + best.text;
                            }}
                        }}
                        // Step 1: prefix でマッチ（候補の番号部分を数字のみに正規化して完全一致）
                        // 例: prefix='0100', 候補='0100 _xxx' → extractDigits='0100' → 一致
                        // 同一 prefix の候補が複数ある場合は fullName（括弧内含む）で絞り込む
                        if (prefix) {{
                            var prefMatches = [];
                            for (var c = 0; c < candidates.length; c++) {{
                                if (extractDigits(candidates[c].text) === prefix) {{
                                    prefMatches.push(candidates[c]);
                                }}
                            }}
                            if (prefMatches.length === 1) {{
                                selectAndScroll(prefMatches[0].el);
                                return 'selected:' + prefMatches[0].text;
                            }} else if (prefMatches.length > 1) {{
                                // 複数ヒット: fullName の正規化後部分一致で絞り込む
                                var normFullP = norm(fullName || '');
                                if (normFullP) {{
                                    for (var c = 0; c < prefMatches.length; c++) {{
                                        if (norm(prefMatches[c].text).indexOf(normFullP) >= 0) {{
                                            selectAndScroll(prefMatches[c].el);
                                            return 'selected:' + prefMatches[c].text;
                                        }}
                                    }}
                                }}
                                // 曖昧なのでマッチなしとして返す（誤クリック回避）
                                var dbg = '';
                                for (var c = 0; c < prefMatches.length; c++) dbg += prefMatches[c].text + '|';
                                return 'ambiguous_prefix:' + prefix + ':' + dbg;
                            }}
                            // Step 1b: 前方一致でフォールバック（正規化後）
                            var fwdMatches = [];
                            for (var c = 0; c < candidates.length; c++) {{
                                var nt = norm(candidates[c].text);
                                if (nt.indexOf(prefix + '_') === 0) fwdMatches.push(candidates[c]);
                            }}
                            if (fwdMatches.length === 1) {{
                                selectAndScroll(fwdMatches[0].el);
                                return 'selected:' + fwdMatches[0].text;
                            }} else if (fwdMatches.length > 1) {{
                                var normFullP2 = norm(fullName || '');
                                if (normFullP2) {{
                                    for (var c = 0; c < fwdMatches.length; c++) {{
                                        if (norm(fwdMatches[c].text).indexOf(normFullP2) >= 0) {{
                                            selectAndScroll(fwdMatches[c].el);
                                            return 'selected:' + fwdMatches[c].text;
                                        }}
                                    }}
                                }}
                            }}
                        }}
                        // Step 2: fullName で部分一致（Excel帳票名がWeb項目に含まれるか）
                        if (fullName) {{
                            for (var c = 0; c < candidates.length; c++) {{
                                if (candidates[c].text.indexOf(fullName) >= 0) {{
                                    selectAndScroll(candidates[c].el);
                                    return 'selected:' + candidates[c].text;
                                }}
                            }}
                            // Step 2b: 正規化して再試行
                            var normFull = norm(fullName);
                            for (var c = 0; c < candidates.length; c++) {{
                                if (norm(candidates[c].text).indexOf(normFull) >= 0) {{
                                    selectAndScroll(candidates[c].el);
                                    return 'selected:' + candidates[c].text;
                                }}
                            }}
                        }}
                        // ※ マッチしない場合は何も選択せずスキップ（前方一致等のフォールバックは行わない）
                        // デバッグ情報
                        var clist = '';
                        for (var c = 0; c < candidates.length && c < 5; c++) {{
                            clist += candidates[c].text + '|';
                        }}
                        return 'not_found:bg=' + bg + ':candidates=' + candidates.length + ':' + clist;
                    }})();
                ", EscapeJs(formIdPrefix), EscapeJs(formTypeName), EscapeJs(bgOverride ?? ""));
            }
            else
            {
                // 指定なし → リスト先頭を選択
                script = @"
                    (function() {
                        var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                        for (var i = 0; i < items.length; i++) {
                            var t = items[i].textContent.trim();
                            if (t.match(/^\d+\s*[_＿]/) && items[i].children.length <= 3) {
                                try { items[i].scrollIntoView({block: 'center', inline: 'nearest'}); } catch(e) {}
                                items[i].click();
                                return 'selected:' + t;
                            }
                        }
                        return 'not_found';
                    })();
                ";
            }
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 帳票種別リストの先頭項目を選択する（マッチする候補が無い場合のフォールバック用）
        /// </summary>
        public async Task<string> SelectFirstSvFormTypeAsync()
        {
            return await SelectFirstSvFormTypeAsync("");
        }

        public async Task<string> SelectFirstSvFormTypeAsync(string bgOverride)
        {
            string script = string.Format(@"
                (function() {{
                    var bg = '{0}';
                    var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                    var list = [];
                    for (var i = 0; i < items.length; i++) {{
                        var t = items[i].textContent.trim();
                        if (t.match(/^\d+\s*[_＿]/) && t.length <= 80 && items[i].children.length <= 3) {{
                            list.push({{el: items[i], text: t}});
                        }}
                    }}
                    // 親要素を除外: 別候補を子孫に含む要素は除外
                    var leaves = [];
                    for (var i = 0; i < list.length; i++) {{
                        var hasInner = false;
                        for (var j = 0; j < list.length; j++) {{
                            if (i !== j && list[i].el !== list[j].el && list[i].el.contains(list[j].el)) {{
                                hasInner = true; break;
                            }}
                        }}
                        if (!hasInner) leaves.push(list[i]);
                    }}
                    list = leaves;
                    // 背景色フィルタ
                    if (bg === 'black') {{
                        var f = []; for (var c=0;c<list.length;c++) if (list[c].text.indexOf('合計票')>=0) f.push(list[c]);
                        if (f.length>0) list = f;
                    }} else if (bg === 'white') {{
                        var f = []; for (var c=0;c<list.length;c++) if (list[c].text.indexOf('合計票')<0) f.push(list[c]);
                        if (f.length>0) list = f;
                    }}
                    if (list.length === 0) return 'no_candidates';
                    try {{ list[0].el.scrollIntoView({{block: 'center', inline: 'nearest'}}); }} catch(e) {{}}
                    list[0].el.click();
                    return 'selected:' + list[0].text;
                }})();
            ", EscapeJs(bgOverride ?? ""));
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 帳票判定SV確認画面の「帳票種別を確定」ボタンをクリック
        /// </summary>
        public async Task<bool> ClickConfirmFormTypeAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        if (buttons[i].textContent.indexOf('帳票種別を確定') >= 0) {
                            buttons[i].click();
                            return 'confirmed';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("confirmed");
        }

        /// <summary>
        /// 帳票判定SV確認画面の「帳票スキップ」ボタンをクリック
        /// </summary>
        public async Task<bool> ClickSkipFormAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        if (buttons[i].textContent.indexOf('帳票スキップ') >= 0) {
                            buttons[i].click();
                            return 'skipped';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("skipped");
        }

        /// <summary>
        /// 帳票判定SV確認画面で現在のURLからページ状態を判定
        /// form-decision-sv-confirm パスが含まれるか
        /// </summary>
        public bool IsOnSvConfirmPage()
        {
            string url = GetCurrentUrl();
            return url.Contains("form-decision-sv-confirm");
        }

        /// <summary>
        /// 「処理可能な帳票がありません。作業お疲れさまでした。」ダイアログが表示されているか確認
        /// </summary>
        public async Task<bool> HasNoMoreFormsDialogAsync()
        {
            string script = @"
                (function() {
                    var allEls = document.querySelectorAll('*');
                    for (var i = 0; i < allEls.length; i++) {
                        var t = allEls[i].textContent || '';
                        if (t.indexOf('処理可能な帳票がありません') >= 0 && allEls[i].children.length <= 5) {
                            return 'found';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("found") && !result.Contains("not_found");
        }

        /// <summary>
        /// 「帳票の割り当ては解除されています」ダイアログが表示されているか確認
        /// </summary>
        /// <summary>
        /// エントリー画面でローディングスピナー(animate-spin/animate-pulse 等)が表示されていないか
        /// </summary>
        public async Task<bool> IsEntryPageLoadingAsync()
        {
            string script = @"
                (function(){
                    var sels = ['[role=progressbar]','.animate-spin','.animate-pulse',
                                '[class*=spinner]','[class*=Spinner]',
                                '[class*=loading]','[class*=Loading]',
                                '[class*=loader]','[class*=Loader]',
                                '[class*=skeleton]','[class*=Skeleton]'];
                    for (var s=0;s<sels.length;s++){
                        var els = document.querySelectorAll(sels[s]);
                        for (var e=0;e<els.length;e++){
                            var sp = els[e];
                            // position:fixed の場合 offsetParent が null になるため使わない
                            var cs = window.getComputedStyle(sp);
                            if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                            var r = sp.getBoundingClientRect();
                            if (r.width < 8 || r.height < 8) continue;
                            return 'loading';
                        }
                    }
                    return 'idle';
                })();
            ";
            string r = CleanScriptResult(await ExecuteScriptAsync(script));
            return r.Contains("loading");
        }

        /// <summary>
        /// エントリー画面の描画が落ち着くまで待機:
        ///   ・スピナーが消えていること
        ///   ・帳票名が空でないこと
        ///   ・上記の状態が連続でN回確認できること
        /// </summary>
        public async Task WaitForEntryPageReadyAsync(int maxWaitMs = 30000,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken))
        {
            int elapsed = 0;
            int stableCount = 0;
            string lastName = null;
            while (elapsed < maxWaitMs)
            {
                ct.ThrowIfCancellationRequested();
                bool loading = await IsEntryPageLoadingAsync();
                if (loading) { stableCount = 0; lastName = null; await Task.Delay(300, ct); elapsed += 300; continue; }
                var info = await GetEntryPageInfoAsync();
                string name = info.formName ?? "";
                if (string.IsNullOrWhiteSpace(name)) { stableCount = 0; lastName = null; await Task.Delay(300, ct); elapsed += 300; continue; }
                if (name == lastName) { stableCount++; if (stableCount >= 2) return; }
                else { stableCount = 1; lastName = name; }
                await Task.Delay(300, ct);
                elapsed += 300;
            }
        }

        /// <summary>
        /// SV確認画面で帳票種別リスト (数字_帳票名 パターン) が描画されるまで待機する。
        /// 固定時間待機の代わりに、DOM上に候補要素が出現するのをポーリングで検知する。
        /// 連続 2 回 候補が見つかれば「表示完了」とみなす。
        /// </summary>
        public async Task WaitForSvFormListReadyAsync(int maxWaitMs = 15000,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken))
        {
            int elapsed = 0;
            int stableCount = 0;
            while (elapsed < maxWaitMs)
            {
                ct.ThrowIfCancellationRequested();
                string count = CleanScriptResult(await ExecuteScriptAsync(@"
                    (function() {
                        var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                        var n = 0;
                        for (var i = 0; i < items.length; i++) {
                            var t = items[i].textContent.trim();
                            if (/^\d+\s*[_＿]/.test(t) && t.length <= 80 && items[i].children.length <= 3) n++;
                        }
                        return '' + n;
                    })();
                "));
                int cnt = 0;
                int.TryParse(count, out cnt);
                if (cnt > 0)
                {
                    stableCount++;
                    if (stableCount >= 2) return;
                }
                else
                {
                    stableCount = 0;
                }
                await Task.Delay(200, ct);
                elapsed += 200;
            }
        }

        /// <summary>
        /// ローディングスピナーが安定して消えるまで待機
        /// (連続2回 idle が観測されるまで。最大 maxWaitMs)
        /// </summary>
        public async Task WaitForLoadingClearedAsync(int maxWaitMs = 30000,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken))
        {
            int elapsed = 0;
            int idleCount = 0;
            while (elapsed < maxWaitMs)
            {
                ct.ThrowIfCancellationRequested();
                bool loading = await IsEntryPageLoadingAsync();
                if (loading) { idleCount = 0; }
                else { idleCount++; if (idleCount >= 2) return; }
                await Task.Delay(300, ct);
                elapsed += 300;
            }
        }

        /// <summary>
        /// 「予期しないエラーが発生しました」エラー画面 (EX-999-999-001 等) が表示されているか確認
        /// </summary>
        public async Task<bool> HasUnexpectedErrorPageAsync()
        {
            string script = @"
                (function() {
                    var body = document.body ? document.body.textContent || '' : '';
                    if (body.indexOf('予期しないエラーが発生しました') >= 0) return 'found';
                    if (body.indexOf('EX-999-999-001') >= 0) return 'found';
                    var forms = document.querySelectorAll('form[action*=""error/redirect""]');
                    if (forms.length > 0) return 'found';
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("found") && !result.Contains("not_found");
        }

        public async Task<bool> HasFormUnassignedDialogAsync()
        {
            string script = @"
                (function() {
                    var allEls = document.querySelectorAll('*');
                    for (var i = 0; i < allEls.length; i++) {
                        var t = allEls[i].textContent || '';
                        if (t.indexOf('帳票の割り当ては解除されています') >= 0 && allEls[i].children.length <= 5) {
                            return 'found';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("found") && !result.Contains("not_found");
        }

        /// <summary>
        /// 完了ダイアログ内の「ダッシュボードへ」ボタンをクリック
        /// </summary>
        public async Task<bool> ClickDialogDashboardButtonAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button, a');
                    for (var i = 0; i < buttons.length; i++) {
                        var t = buttons[i].textContent.trim();
                        if (t === 'ダッシュボードへ') {
                            buttons[i].click();
                            return 'clicked';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("clicked");
        }

        /// <summary>
        /// 帳票種別リストから同一テキストの候補のうち N 番目(1-origin)をクリックする
        /// </summary>
        public async Task<string> ClickSvFormTypeByOccurrenceAsync(string candidateText, int occurrence, string bgOverride)
        {
            string script = string.Format(@"
                (function() {{
                    var targetText = '{0}';
                    var occ = {1};
                    var bg = '{2}';
                    var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                    var candidates = [];
                    for (var i = 0; i < items.length; i++) {{
                        var t = items[i].textContent.trim();
                        if (t.match(/^\d+\s*[_＿]/) && t.length <= 80 && items[i].children.length <= 3) {{
                            candidates.push({{el: items[i], text: t}});
                        }}
                    }}
                    var leaves = [];
                    for (var i = 0; i < candidates.length; i++) {{
                        var hasInner = false;
                        for (var j = 0; j < candidates.length; j++) {{
                            if (i !== j && candidates[i].el !== candidates[j].el
                                && candidates[i].el.contains(candidates[j].el)) {{ hasInner = true; break; }}
                        }}
                        if (!hasInner) leaves.push(candidates[i]);
                    }}
                    candidates = leaves;
                    function norm(s) {{ return s.replace(/\s+/g,'').replace(/＿/g,'_').replace(/（/g,'(').replace(/）/g,')').toLowerCase(); }}
                    if (bg === 'black') {{
                        var f = []; for (var c=0;c<candidates.length;c++) if (candidates[c].text.indexOf('合計票')>=0) f.push(candidates[c]);
                        if (f.length>0) candidates = f;
                    }} else if (bg === 'white') {{
                        var f = []; for (var c=0;c<candidates.length;c++) if (candidates[c].text.indexOf('合計票')<0) f.push(candidates[c]);
                        if (f.length>0) candidates = f;
                    }}
                    var tNorm = norm(targetText);
                    var hit = 0;
                    for (var c = 0; c < candidates.length; c++) {{
                        if (norm(candidates[c].text) === tNorm) {{
                            hit++;
                            if (hit === occ) {{
                                try {{ candidates[c].el.scrollIntoView({{block:'center', inline:'nearest'}}); }} catch(e) {{}}
                                candidates[c].el.click();
                                return 'selected:' + candidates[c].text;
                            }}
                        }}
                    }}
                    return 'not_found:hit=' + hit;
                }})();
            ", EscapeJs(candidateText), occurrence, EscapeJs(bgOverride ?? ""));
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 帳票判定SV確認を1件実行する
        /// formIdPrefix: 帳票ID番号（"81", "330" 等）。空なら帳票種別リスト先頭を自動選択
        /// 戻り値: 選択した帳票種別名（成功時）または空文字（失敗時）
        /// </summary>
        /// <summary>
        /// 帳票種別リストに同一ID・同一名の重複候補があった場合に呼ばれるリゾルバ。
        /// 引数: (候補テキスト, 重複件数) / 戻り値: 1..件数 の選択番号 (0以下ならキャンセル)
        /// </summary>
        public Func<string, int, int> DuplicateFormResolver { get; set; }

        public async Task<string> ProcessOneSvConfirmAsync(string formIdPrefix, string formTypeName)
        {
            return await ProcessOneSvConfirmAsync(formIdPrefix, formTypeName, false);
        }

        // ============================================================
        // 判定基準.xlsx に基づく帳票選択
        //
        // 入力:
        //   formTypeName : テストデータの帳票名 (例: "200_収納合計票（一般用）", "05_TTTT", "TTTT")
        //   isSummary    : true=入力仕様書上「合計票」、false=「済通(パンチ/OCR)」
        //
        // 判定:
        //   背景色 (黒地/白地) を検出 → 候補を「合計票」グループと「済通(非合計票)」グループに分類
        //
        //   isSummary=true (テストデータが合計票):
        //     ・黒地 → 合計票グループから formTypeName と一致するもの (一致なし=スキップ)
        //     ・白地 → 済通グループの一番上 (常に成功扱い)
        //
        //   isSummary=false (テストデータが済通):
        //     ・黒地 → 合計票グループの一番上 (常に成功扱い)
        //     ・白地 → 済通グループから formTypeName と一致するもの (一致なし=スキップ)
        //
        // 戻り値: "selected:<text>" / "not_found" / "no_candidates" / "image_loading"
        // ============================================================
        public async Task<string> SelectSvByCriteriaAsync(string formTypeName, bool isSummary, string bgOverride)
        {
            string script = string.Format(@"
                (function() {{
                    var bg = '{0}';
                    var target = '{1}';
                    var isSummary = {2};
                    var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                    var list = [];
                    for (var i = 0; i < items.length; i++) {{
                        var t = items[i].textContent.trim();
                        if (t.match(/^\d+\s*[_＿]/) && t.length <= 80 && items[i].children.length <= 3) {{
                            list.push({{el: items[i], text: t}});
                        }}
                    }}
                    var leaves = [];
                    for (var i = 0; i < list.length; i++) {{
                        var hasInner = false;
                        for (var j = 0; j < list.length; j++) {{
                            if (i !== j && list[i].el !== list[j].el && list[i].el.contains(list[j].el)) {{ hasInner = true; break; }}
                        }}
                        if (!hasInner) leaves.push(list[i]);
                    }}
                    list = leaves;
                    if (list.length === 0) return 'no_candidates';
                    var summaryGroup = [];
                    var slipGroup = [];
                    for (var c = 0; c < list.length; c++) {{
                        if (list[c].text.indexOf('合計票') >= 0) summaryGroup.push(list[c]);
                        else slipGroup.push(list[c]);
                    }}
                    function norm(s) {{ return s.replace(/\s+/g,'').replace(/＿/g,'_').replace(/（/g,'(').replace(/）/g,')').toLowerCase(); }}
                    function digits(s) {{ var m = s.match(/\d+/g); return m ? m.join('') : ''; }}
                    function lcs(a, b) {{
                        if (!a || !b) return 0;
                        var n = a.length, m = b.length, best = 0;
                        var prev = new Array(m+1).fill(0), cur = new Array(m+1).fill(0);
                        for (var i = 1; i <= n; i++) {{
                            for (var j = 1; j <= m; j++) {{
                                if (a.charAt(i-1) === b.charAt(j-1)) {{ cur[j] = prev[j-1] + 1; if (cur[j] > best) best = cur[j]; }}
                                else cur[j] = 0;
                            }}
                            var tmp = prev; prev = cur; cur = tmp;
                            for (var k = 0; k <= m; k++) cur[k] = 0;
                        }}
                        return best;
                    }}
                    function pickFirst(grp) {{
                        if (grp.length === 0) return 'no_candidates';
                        try {{ grp[0].el.scrollIntoView({{block:'center', inline:'nearest'}}); }} catch(e) {{}}
                        grp[0].el.click();
                        return 'selected:' + grp[0].text;
                    }}
                    // ID と帳票名はアンダーバー+半角スペースで区切られる仕様
                    // 例: 005_ 法人市民税納付通知書 -> code=005, body=法人市民税納付通知書
                    // 全角アンダーバー/全角スペースや、スペースが欠落しているケースにも対応
                    function splitIdName(raw) {{
                        if (!raw) return {{code:'', body:''}};
                        var s = raw.replace(/＿/g,'_').replace(/\u3000/g,' ');
                        var m = s.match(/^\s*(\d+)\s*_\s*(.*)$/);
                        if (m) return {{code: m[1], body: m[2].trim()}};
                        var m2 = s.match(/^\s*(\d+)/);
                        return {{code: m2 ? m2[1] : '', body: s.trim()}};
                    }}
                    function leadCode(s) {{ return splitIdName(s).code; }}
                    function nameBody(s) {{ return norm(splitIdName(s).body); }}
                    function pickMatch(grp, tgt) {{
                        if (grp.length === 0) return 'no_candidates';
                        var tn = norm(tgt);
                        var tBody = nameBody(tgt);
                        var tCode = leadCode(tgt);
                        // スコア計算: 厳格な包含関係のみを許可
                        //   +10: 正規化完全一致
                        //   +8 : コード完全一致 かつ 名前本体の包含関係あり
                        //   +6 : 正規化文字列での双方向包含 (target ⊆ candidate または candidate ⊆ target)
                        //   +5 : コード完全一致のみ (名前本体は不一致でも、コードで一意特定できる場合)
                        //   それ以下のスコアは not_found 扱い
                        var scored = [];
                        for (var i = 0; i < grp.length; i++) {{
                            var cn = norm(grp[i].text);
                            var cBody = nameBody(grp[i].text);
                            var cCode = leadCode(grp[i].text);
                            var score = 0;
                            if (cn === tn) score = 10;
                            else if (tCode && cCode && tCode === cCode
                                && tBody && cBody && (tBody.indexOf(cBody) >= 0 || cBody.indexOf(tBody) >= 0)) score = 8;
                            else if (tn && cn && tn.length >= 3 && cn.length >= 3
                                && (cn.indexOf(tn) >= 0 || tn.indexOf(cn) >= 0)) score = 6;
                            else if (tCode && cCode && tCode === cCode) score = 5;
                            if (score > 0) scored.push({{el: grp[i].el, text: grp[i].text, norm: cn, score: score}});
                        }}
                        scored.sort(function(a,b){{ return b.score - a.score; }});
                        if (scored.length === 0) return 'not_found';
                        // 最高スコアと同じ正規化テキストの候補数をカウント
                        var bestNorm = scored[0].norm;
                        var dupCount = 0;
                        for (var i = 0; i < scored.length; i++) {{
                            if (scored[i].norm === bestNorm && scored[i].score === scored[0].score) dupCount++;
                        }}
                        if (dupCount > 1) {{
                            return 'duplicate:' + dupCount + ':' + scored[0].text;
                        }}
                        try {{ scored[0].el.scrollIntoView({{block:'center', inline:'nearest'}}); }} catch(e) {{}}
                        scored[0].el.click();
                        return 'selected:' + scored[0].text;
                    }}
                    // 指定グループ内に target と一致しうる候補が存在するかチェック
                    // (判定基準.xlsx のスキップ条件: 対応する帳票が WEB選択肢にない場合はスキップ)
                    function hasMatchCandidate(grp, tgt) {{
                        if (!tgt || grp.length === 0) return false;
                        var tn = norm(tgt);
                        var tBody = nameBody(tgt);
                        var tCode = leadCode(tgt);
                        for (var i = 0; i < grp.length; i++) {{
                            var cn = norm(grp[i].text);
                            var cBody = nameBody(grp[i].text);
                            var cCode = leadCode(grp[i].text);
                            if (cn === tn) return true;
                            if (tCode && cCode && tCode === cCode
                                && tBody && cBody && (tBody.indexOf(cBody) >= 0 || cBody.indexOf(tBody) >= 0)) return true;
                            if (tn && cn && tn.length >= 3 && cn.length >= 3
                                && (cn.indexOf(tn) >= 0 || tn.indexOf(cn) >= 0)) return true;
                            if (tCode && cCode && tCode === cCode) return true;
                        }}
                        return false;
                    }}
                    if (isSummary) {{
                        if (bg === 'black') return pickMatch(summaryGroup, target);
                        if (bg === 'white') {{
                            // 合計票+白地: 一番上を選ぶが、そもそも合計票候補に target が存在しなければスキップ
                            if (!hasMatchCandidate(summaryGroup, target)) return 'not_found';
                            return pickFirst(list);
                        }}
                        return pickMatch(summaryGroup, target);
                    }} else {{
                        if (bg === 'black') {{
                            // 済通+黒地: 合計票の一番上を選ぶが、そもそも済通候補に target が存在しなければスキップ
                            if (!hasMatchCandidate(slipGroup, target)) return 'not_found';
                            return pickFirst(summaryGroup);
                        }}
                        if (bg === 'white') return pickMatch(slipGroup, target);
                        return pickMatch(slipGroup, target);
                    }}
                }})();
            ", EscapeJs(bgOverride ?? ""), EscapeJs(formTypeName ?? ""), isSummary ? "true" : "false");
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// 判定基準.xlsx 仕様に基づく SV確認 1件実行
        /// </summary>
        /// <summary>
        /// 帳票種別リストに target と一致しうる候補が存在するかを事前にチェックする
        /// (isSummary=true → 合計票グループ、false → 済通グループ を対象にする)
        /// 戻り値: "exists" / "missing" / "no_candidates"
        /// </summary>
        public async Task<string> PreCheckSvTargetExistsAsync(string formTypeName, bool isSummary)
        {
            string script = string.Format(@"
                (function() {{
                    var target = '{0}';
                    var isSummary = {1};
                    var items = document.querySelectorAll('div, li, span, a, button, label, p, td');
                    var list = [];
                    for (var i = 0; i < items.length; i++) {{
                        var t = items[i].textContent.trim();
                        if (t.match(/^\d+\s*[_＿]/) && t.length <= 80 && items[i].children.length <= 3) {{
                            list.push({{el: items[i], text: t}});
                        }}
                    }}
                    var leaves = [];
                    for (var i = 0; i < list.length; i++) {{
                        var hasInner = false;
                        for (var j = 0; j < list.length; j++) {{
                            if (i !== j && list[i].el !== list[j].el && list[i].el.contains(list[j].el)) {{ hasInner = true; break; }}
                        }}
                        if (!hasInner) leaves.push(list[i]);
                    }}
                    list = leaves;
                    if (list.length === 0) return 'no_candidates';
                    var grp = [];
                    for (var c = 0; c < list.length; c++) {{
                        var isSum = list[c].text.indexOf('合計票') >= 0;
                        if (isSummary && isSum) grp.push(list[c]);
                        else if (!isSummary && !isSum) grp.push(list[c]);
                    }}
                    if (grp.length === 0) return 'missing';
                    function norm(s) {{ return s.replace(/\s+/g,'').replace(/＿/g,'_').replace(/（/g,'(').replace(/）/g,')').toLowerCase(); }}
                    function digits(s) {{ var m = s.match(/\d+/g); return m ? m.join('') : ''; }}
                    function lcs(a, b) {{
                        if (!a || !b) return 0;
                        var n = a.length, m = b.length, best = 0;
                        var prev = new Array(m+1).fill(0), cur = new Array(m+1).fill(0);
                        for (var i = 1; i <= n; i++) {{
                            for (var j = 1; j <= m; j++) {{
                                if (a.charAt(i-1) === b.charAt(j-1)) {{ cur[j] = prev[j-1] + 1; if (cur[j] > best) best = cur[j]; }}
                                else cur[j] = 0;
                            }}
                            var tmp = prev; prev = cur; cur = tmp;
                            for (var k = 0; k <= m; k++) cur[k] = 0;
                        }}
                        return best;
                    }}
                    function splitIdName(raw) {{
                        if (!raw) return {{code:'', body:''}};
                        var s = raw.replace(/＿/g,'_').replace(/\u3000/g,' ');
                        var m = s.match(/^\s*(\d+)\s*_\s*(.*)$/);
                        if (m) return {{code: m[1], body: m[2].trim()}};
                        var m2 = s.match(/^\s*(\d+)/);
                        return {{code: m2 ? m2[1] : '', body: s.trim()}};
                    }}
                    function leadCode(s) {{ return splitIdName(s).code; }}
                    function nameBody(s) {{ return norm(splitIdName(s).body); }}
                    var tn = norm(target);
                    var tBody = nameBody(target);
                    var tCode = leadCode(target);
                    for (var i = 0; i < grp.length; i++) {{
                        var cn = norm(grp[i].text);
                        var cBody = nameBody(grp[i].text);
                        var cCode = leadCode(grp[i].text);
                        if (cn === tn) return 'exists';
                        if (tCode && cCode && tCode === cCode
                            && tBody && cBody && (tBody.indexOf(cBody) >= 0 || cBody.indexOf(tBody) >= 0)) return 'exists';
                        if (tn && cn && tn.length >= 3 && cn.length >= 3
                            && (cn.indexOf(tn) >= 0 || tn.indexOf(cn) >= 0)) return 'exists';
                        if (tCode && cCode && tCode === cCode) return 'exists';
                    }}
                    return 'missing';
                }})();
            ", EscapeJs(formTypeName ?? ""), isSummary ? "true" : "false");
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        public async Task<string> ProcessSvByCriteriaAsync(string formTypeName, bool isSummary)
        {
            // 帳票背景判定の前に、対象グループに一致候補があるかを事前チェックする。
            // 候補が描画されている状態で target が存在しなければ、背景待機を省略して即スキップ。
            // (候補自体が未描画の場合は通常の背景待機＋リトライに進む)
            string pre = await PreCheckSvTargetExistsAsync(formTypeName, isSummary);
            if (pre == "missing")
            {
                _lastSelectDebugInfo = "precheck:missing(isSummary=" + isSummary + ")";
                return "";
            }
            string bg = await DetectFormImageBgStableAsync(10000);
            string result = "";
            for (int retry = 0; retry < 15; retry++)
            {
                result = await SelectSvByCriteriaAsync(formTypeName, isSummary, bg);
                if (result.Contains("selected")) break;
                if (result.StartsWith("duplicate:"))
                {
                    string payload = result.Substring("duplicate:".Length);
                    int sepIdx = payload.IndexOf(':');
                    int dupCount = 0;
                    string dupText = "";
                    if (sepIdx > 0 && int.TryParse(payload.Substring(0, sepIdx), out dupCount))
                    {
                        dupText = payload.Substring(sepIdx + 1);
                    }
                    // 対象が合計票以外 かつ 黒地 → 収納合計票の中から選ぶ場面なので問答無用で一番上
                    if (!isSummary && bg == "black")
                    {
                        string bgForAuto = "black";
                        string autoPicked = await ClickSvFormTypeByOccurrenceAsync(dupText, 1, bgForAuto);
                        if (autoPicked.Contains("selected")) { result = autoPicked; break; }
                        _lastSelectDebugInfo = "criteria-auto-first:" + autoPicked;
                        return "";
                    }
                    int chosen = 0;
                    if (DuplicateFormResolver != null && dupCount > 1)
                    {
                        try { chosen = DuplicateFormResolver(dupText, dupCount); } catch { chosen = 0; }
                    }
                    if (chosen < 1 || chosen > dupCount)
                    {
                        _lastSelectDebugInfo = "criteria-duplicate-cancel:" + result;
                        return "";
                    }
                    // 黒地=合計票グループ、白地=済通グループ内での N 番目をクリック
                    string bgForClick = isSummary ? "black" : "white";
                    string picked = await ClickSvFormTypeByOccurrenceAsync(dupText, chosen, bgForClick);
                    if (picked.Contains("selected"))
                    {
                        result = picked;
                        break;
                    }
                    _lastSelectDebugInfo = "criteria-duplicate-click:" + picked;
                    return "";
                }
                if (result.Contains("no_candidates") || result.Contains("image_loading")) { await Task.Delay(1000); continue; }
                if (retry >= 3) break;
                await Task.Delay(300);
            }
            if (!result.Contains("selected"))
            {
                _lastSelectDebugInfo = "criteria(isSummary=" + isSummary + ",bg=" + bg + "):" + result;
                return "";
            }
            if (!await ClickConfirmFormTypeAsync()) return "";
            return result.Replace("selected:", "");
        }

        /// <summary>
        /// 帳票判定SV確認を1件実行する (パンチ帳票モード対応版)
        /// punchMode=true の場合、帳票ID/帳票名では突合せず、
        ///   黒地 → "合計票" を含むリストの先頭
        ///   白地 → "合計票" を含まないリストの先頭
        /// を選択する。
        /// </summary>
        public async Task<string> ProcessOneSvConfirmAsync(string formIdPrefix, string formTypeName, bool punchMode)
        {
            // 帳票種別リストが描画されるまでリトライ
            // ・no_candidates: リスト未描画 → 1秒待ち、最大15回
            // ・not_found    : 候補は描画済み → 部分描画の可能性に備え 300ms 待ち、最大3回
            //                  （白背景時にここで長時間待つと遅くなるため短縮）
            // 帳票画像の背景色を 2 回サンプリング一致で確定（読込中の誤判定対策）
            string bg = await DetectFormImageBgStableAsync(10000);

            // パンチ帳票モード: 帳票ID/帳票名による突合をせず、背景色によって選択
            //   黒地 → "合計票" を含む候補の先頭 (SelectFirstSvFormTypeAsync の black フィルタ)
            //   白地 → "合計票" を含まない候補の先頭 (SelectFirstSvFormTypeAsync の white フィルタ)
            if (punchMode)
            {
                string punchResult = "";
                for (int r = 0; r < 15; r++)
                {
                    punchResult = await SelectFirstSvFormTypeAsync(bg);
                    if (punchResult.Contains("selected")) break;
                    if (punchResult.Contains("no_candidates")) { await Task.Delay(1000); continue; }
                    break;
                }
                if (!punchResult.Contains("selected"))
                {
                    _lastSelectDebugInfo = "punchMode:" + punchResult;
                    return "";
                }
                await Task.Delay(500);
                if (!await ClickConfirmFormTypeAsync()) return "";
                return punchResult.Replace("selected:", "");
            }

            string selectResult = "";
            int notFoundRetry = 0;
            for (int retry = 0; retry < 15; retry++)
            {
                selectResult = await SelectSvFormTypeAsync(formIdPrefix, formTypeName, bg);
                if (selectResult.Contains("selected"))
                {
                    break;
                }
                // 同一ID・同一名の重複候補あり → ユーザーに選択してもらう
                if (selectResult.StartsWith("duplicate:"))
                {
                    // 形式: duplicate:<count>:<text>
                    string payload = selectResult.Substring("duplicate:".Length);
                    int sepIdx = payload.IndexOf(':');
                    int dupCount = 0;
                    string dupText = "";
                    if (sepIdx > 0 && int.TryParse(payload.Substring(0, sepIdx), out dupCount))
                    {
                        dupText = payload.Substring(sepIdx + 1);
                    }
                    int chosen = 0;
                    if (DuplicateFormResolver != null && dupCount > 1)
                    {
                        try { chosen = DuplicateFormResolver(dupText, dupCount); } catch { chosen = 0; }
                    }
                    if (chosen < 1 || chosen > dupCount)
                    {
                        // キャンセル / 無効 → スキップ扱い
                        _lastSelectDebugInfo = selectResult;
                        return "";
                    }
                    string picked = await ClickSvFormTypeByOccurrenceAsync(dupText, chosen, bg);
                    if (picked.Contains("selected"))
                    {
                        selectResult = picked;
                        break;
                    }
                    _lastSelectDebugInfo = picked;
                    return "";
                }
                if (selectResult.Contains("no_candidates") || selectResult.Contains("image_loading"))
                {
                    await Task.Delay(1000);
                    continue;
                }
                // not_found
                if (notFoundRetry >= 3) break;
                notFoundRetry++;
                await Task.Delay(300);
            }

            if (!selectResult.Contains("selected"))
            {
                // マッチする候補が見つからなかった → 呼び出し元にスキップさせる
                // (従来はリスト先頭や合計票を選んでいたが、誤判定防止のためスキップに変更)
                _lastSelectDebugInfo = selectResult;
                return "";
            }

            await Task.Delay(500);

            // 「帳票種別を確定」をクリック
            bool confirmed = await ClickConfirmFormTypeAsync();
            if (!confirmed)
            {
                return "";
            }

            // 選択した帳票種別名を返す
            string selectedName = selectResult.Replace("selected:", "");
            return selectedName;
        }

        /// <summary>
        /// 最後の SelectSvFormTypeAsync 失敗時のデバッグ情報
        /// </summary>
        public string LastSelectDebugInfo { get { return _lastSelectDebugInfo; } }
        private string _lastSelectDebugInfo = "";

        /// <summary>
        /// 旧互換: 帳票種別リストから指定名称を選択して確定
        /// </summary>
        public async Task SelectFormTypeAndConfirmAsync(string formTypeName)
        {
            await ProcessOneSvConfirmAsync("", formTypeName);
        }

        // ================================================
        // エントリー / ベリファイ画面操作
        // ================================================

        /// <summary>
        /// ダッシュボードのエントリーボタンをクリック
        /// formName にExcelの帳票名を渡す。
        /// "合計票" を含む場合 → 合計票エントリー (idx=1)
        /// それ以外 → OCR帳票エントリー (idx=3) を優先、無効ならパンチ帳票 (idx=2)
        /// </summary>
        /// <summary>
        /// ダッシュボードのエントリーボタンをクリック
        /// buttonType: "日報" / "合計票" / "パンチ" / "OCR" / null(OCR→パンチの順で試行)
        /// ボタン順: 0=日報, 1=合計票, 2=パンチ帳票, 3=OCR帳票
        /// </summary>
        public async Task<bool> ClickEntryButtonAsync(string buttonType)
        {
            // buttonType → mode 文字列に変換
            string mode = "default";
            if (!string.IsNullOrEmpty(buttonType))
            {
                if (buttonType.Contains("日報")) mode = "daily";
                else if (buttonType.Contains("合計票")) mode = "summary";
                else if (buttonType.Contains("パンチ")) mode = "punch";
                else if (buttonType.Contains("OCR")) mode = "ocr";
            }

            string script = string.Format(@"
                (function() {{
                    var mode = '{0}';
                    var buttons = document.querySelectorAll('button');
                    var entryBtns = [];
                    for (var i = 0; i < buttons.length; i++) {{
                        var t = buttons[i].textContent.trim().replace(/\s+/g, ' ');
                        if (t.indexOf('エントリー') >= 0 && t.indexOf('件') >= 0) {{
                            var m = t.match(/([\d,]+)\s*件/);
                            var count = m ? parseInt(m[1].replace(/,/g, '')) : 0;
                            entryBtns.push({{el: buttons[i], text: t, count: count, disabled: buttons[i].disabled}});
                        }}
                    }}
                    // ボタン順: 0=日報, 1=合計票, 2=パンチ帳票, 3=OCR帳票
                    if (entryBtns.length < 4) return 'insufficient_buttons:' + entryBtns.length;

                    var idx = -1;
                    if (mode === 'daily') idx = 0;
                    else if (mode === 'summary') idx = 1;
                    else if (mode === 'punch') idx = 2;
                    else if (mode === 'ocr') idx = 3;

                    if (idx >= 0) {{
                        if (!entryBtns[idx].disabled && entryBtns[idx].count > 0) {{
                            entryBtns[idx].el.click();
                            return 'clicked:' + mode + ':' + entryBtns[idx].count;
                        }}
                        return 'disabled:' + mode;
                    }}

                    // default: OCR(3) → パンチ(2) の順
                    if (!entryBtns[3].disabled && entryBtns[3].count > 0) {{
                        entryBtns[3].el.click();
                        return 'clicked:ocr:' + entryBtns[3].count;
                    }}
                    if (!entryBtns[2].disabled && entryBtns[2].count > 0) {{
                        entryBtns[2].el.click();
                        return 'clicked:punch:' + entryBtns[2].count;
                    }}
                    return 'disabled:default';
                }})();
            ", mode);

            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            if (Logger != null) Logger("ClickEntryButton 結果: " + result + " (mode=" + mode + ")");
            if (result.Contains("clicked")) return true;

            // 失敗した場合、ダッシュボードの描画完了を待ってリトライ
            for (int retry = 0; retry < 5; retry++)
            {
                await System.Threading.Tasks.Task.Delay(1000);
                result = CleanScriptResult(await ExecuteScriptAsync(script));
                if (Logger != null) Logger(string.Format("ClickEntryButton リトライ{0}: {1}", retry + 1, result));
                if (result.Contains("clicked")) return true;
            }
            return false;
        }

        /// <summary>
        /// エントリー画面にいるか判定 (URLに /tp/entry/ を含むか)
        /// </summary>
        public bool IsOnEntryPage()
        {
            string url = GetCurrentUrl();
            return url.Contains("/tp/entry/");
        }

        /// <summary>
        /// システムエラーページ（EX-999-999-001等）が表示されているか判定
        /// /error/redirect フォームの有無で検出
        /// </summary>
        public async Task<bool> IsOnSystemErrorPageAsync()
        {
            string script = @"
                (function() {
                    var form = document.querySelector('form[action=""/error/redirect""]');
                    if (form) return 'error_page';
                    // テキストでもフォールバック検出
                    var body = document.body ? document.body.textContent : '';
                    if (body.indexOf('予期しないエラーが発生しました') >= 0) return 'error_page';
                    return 'ok';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("error_page");
        }

        /// <summary>
        /// システムエラーページの「トップへ戻る」ボタンをクリック
        /// </summary>
        public async Task<bool> ClickErrorPageTopButtonAsync()
        {
            string script = @"
                (function() {
                    var form = document.querySelector('form[action=""/error/redirect""]');
                    if (form) {
                        var btn = form.querySelector('button[type=""submit""]');
                        if (btn) { btn.click(); return 'clicked'; }
                        form.submit(); return 'submitted';
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("clicked") || result.Contains("submitted");
        }

        /// <summary>
        /// エントリー画面のヘッダ情報をreceiptDataのhiddenフィールドとテーブルから取得
        /// 帳票名はヘッダテーブルの4番目のセルから取得
        /// </summary>
        public async Task<EntryPageInfo> GetEntryPageInfoAsync()
        {
            string script = @"
                (function() {
                    var result = {};
                    // ヘッダテーブルから取得 (table内の2行目がデータ)
                    var tables = document.querySelectorAll('table');
                    if (tables.length > 0) {
                        var cells = tables[0].querySelectorAll('td, th');
                        // ヘッダ行: バッチ連番, 公金日, 帳票種類, 帳票名, 受付時刻, 団体名
                        // データ行: 実際の値（6列目以降）
                        var labels = [];
                        var values = [];
                        for (var i = 0; i < cells.length; i++) {
                            var t = cells[i].textContent.trim();
                            if (i < 6) labels.push(t);
                            else values.push(t);
                        }
                        if (values.length >= 4) {
                            result.batchSeqNo = values[0] || '';
                            result.paymentDate = values[1] || '';
                            result.formKind = values[2] || '';
                            result.formName = values[3] || '';
                        }
                    }
                    // receiptData から項目一覧を取得
                    var rdInput = document.querySelector('input[name=""receiptData""]');
                    if (rdInput) {
                        try {
                            var rd = JSON.parse(rdInput.value);
                            var fields = [];
                            for (var f = 0; f < rd.length; f++) {
                                fields.push({sortNo: rd[f].sortNo, label: rd[f].label, id: '' + rd[f].id, value: rd[f].value || ''});
                            }
                            result.fields = fields;
                        } catch(e) {}
                    }
                    return JSON.stringify(result);
                })();
            ";
            string json = CleanScriptResult(await ExecuteScriptAsync(script));
            try
            {
                return Newtonsoft.Json.JsonConvert.DeserializeObject<EntryPageInfo>(json)
                    ?? new EntryPageInfo();
            }
            catch
            {
                return new EntryPageInfo();
            }
        }

        /// <summary>
        /// エントリー画面で、receiptData のIDを使って入力フィールドに値を設定
        /// fields: sortNo(1始まり) → 入力値 のマッピング
        /// </summary>
        public async Task FillEntryFieldsBySortNoAsync(Dictionary<int, string> fields)
        {
            // まず画面上のフィールドID一覧を取得（receiptDataから）
            string idScript = @"
                (function() {
                    var rdInput = document.querySelector('input[name=""receiptData""]');
                    if (!rdInput) return '[]';
                    try {
                        var rd = JSON.parse(rdInput.value);
                        return JSON.stringify(rd.map(function(r) { return {sortNo: r.sortNo, id: '' + r.id}; }));
                    } catch(e) { return '[]'; }
                })();
            ";
            string idJson = CleanScriptResult(await ExecuteScriptAsync(idScript));
            var fieldIds = Newtonsoft.Json.JsonConvert.DeserializeObject<List<EntryFieldId>>(idJson);
            if (fieldIds == null) return;

            foreach (var kv in fields)
            {
                int sortNo = kv.Key;
                string value = kv.Value;

                // sortNo に対応するIDを探す
                string inputId = null;
                foreach (var f in fieldIds)
                {
                    if (f.sortNo == sortNo)
                    {
                        inputId = f.id;
                        break;
                    }
                }

                if (!string.IsNullOrEmpty(inputId))
                {
                    string setScript = string.Format(@"
                        (function() {{
                            var el = document.getElementById('{0}');
                            if (el) {{
                                if (!window.__setReactValue) {{
                                    window.__setReactValue = function(e, v) {{
                                        var s = Object.getOwnPropertyDescriptor(
                                            window.HTMLInputElement.prototype, 'value').set;
                                        s.call(e, v);
                                        e.dispatchEvent(new Event('input', {{bubbles:true}}));
                                        e.dispatchEvent(new Event('change', {{bubbles:true}}));
                                    }};
                                }}
                                el.focus();
                                window.__setReactValue(el, '{1}');
                                el.blur();
                            }}
                            return el ? 'set' : 'not_found';
                        }})();
                    ", EscapeJs(inputId), EscapeJs(value));
                    await ExecuteScriptAsync(setScript);
                    await Task.Delay(100);
                }
            }
        }

        /// <summary>
        /// エントリー画面の「帳票スキップ」ボタンをクリック
        /// </summary>
        public async Task<bool> ClickEntrySkipAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        if (buttons[i].textContent.indexOf('帳票スキップ') >= 0) {
                            buttons[i].click();
                            return 'skipped';
                        }
                    }
                    return 'not_found';
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            return result.Contains("skipped");
        }

        /// <summary>
        /// エントリー画面のヘッダ情報を取得（バッチ連番、公金日、帳票名等）
        /// </summary>
        public async Task<Dictionary<string, string>> GetEntryHeaderInfoAsync()
        {
            string script = @"
                (function() {
                    var result = {};
                    var labels = ['バッチ連番', '公金日', '帳票種類', '帳票名', '受付時刻', '団体名'];
                    var allEls = document.querySelectorAll('div, span, td, p');
                    for (var j = 0; j < labels.length; j++) {
                        for (var i = 0; i < allEls.length; i++) {
                            if (allEls[i].textContent.trim() === labels[j] && allEls[i].children.length === 0) {
                                var next = allEls[i].parentElement ? allEls[i].parentElement.nextElementSibling : null;
                                if (!next) next = allEls[i].nextElementSibling;
                                if (next) result[labels[j]] = next.textContent.trim();
                                break;
                            }
                        }
                    }
                    return JSON.stringify(result);
                })();
            ";
            string json = CleanScriptResult(await ExecuteScriptAsync(script));
            try
            {
                return Newtonsoft.Json.JsonConvert.DeserializeObject<Dictionary<string, string>>(json)
                    ?? new Dictionary<string, string>();
            }
            catch
            {
                return new Dictionary<string, string>();
            }
        }

        /// <summary>
        /// エントリー画面の全入力フィールドに値を設定
        /// inputValues: フィールド名(項目名) → 入力値
        /// </summary>
        public async Task FillEntryFieldsAsync(Dictionary<string, string> inputValues)
        {
            // まず画面上のフィールドラベルとinput要素のマッピングを取得
            string mapScript = @"
                (function() {
                    var inputs = document.querySelectorAll('input[type=""text""]');
                    var map = [];
                    for (var i = 0; i < inputs.length; i++) {
                        var row = inputs[i].closest('tr') || inputs[i].closest('[class*=""flex""]');
                        var label = '';
                        if (row) {
                            var cells = row.querySelectorAll('td, div, span');
                            for (var j = 0; j < cells.length; j++) {
                                var t = cells[j].textContent.trim();
                                if (t.length > 1 && t.length < 30 && t.indexOf('?') < 0
                                    && cells[j].querySelector('input') === null) {
                                    label = t; break;
                                }
                            }
                        }
                        map.push({ id: inputs[i].id, label: label, index: i });
                    }
                    return JSON.stringify(map);
                })();
            ";
            string mapJson = CleanScriptResult(await ExecuteScriptAsync(mapScript));

            // フィールドマッピングを解析して値を入力
            var fields = Newtonsoft.Json.JsonConvert.DeserializeObject<List<FieldMapEntry>>(mapJson);
            if (fields == null) return;

            foreach (var kv in inputValues)
            {
                string fieldName = kv.Key;
                string value = kv.Value;

                // ラベル名で一致するinputを探す
                FieldMapEntry target = null;
                foreach (var f in fields)
                {
                    if (f.label == fieldName)
                    {
                        target = f;
                        break;
                    }
                }

                if (target != null && !string.IsNullOrEmpty(target.id))
                {
                    string setScript = string.Format(@"
                        (function() {{
                            var el = document.getElementById('{0}');
                            if (el) {{
                                if (!window.__setReactValue) {{
                                    window.__setReactValue = function(e, v) {{
                                        var s = Object.getOwnPropertyDescriptor(
                                            window.HTMLInputElement.prototype, 'value').set;
                                        s.call(e, v);
                                        e.dispatchEvent(new Event('input', {{bubbles:true}}));
                                        e.dispatchEvent(new Event('change', {{bubbles:true}}));
                                    }};
                                }}
                                el.focus();
                                window.__setReactValue(el, '{1}');
                                el.blur();
                            }}
                            return el ? 'set' : 'not_found';
                        }})();
                    ", EscapeJs(target.id), EscapeJs(value));
                    await ExecuteScriptAsync(setScript);
                    await Task.Delay(100);
                }
            }
        }

        /// <summary>
        /// 「確定（次へ）」ボタンをクリック
        /// </summary>
        public async Task ClickConfirmNextAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        var t = buttons[i].textContent.trim();
                        if (t.indexOf('確定') >= 0 && t.indexOf('次') >= 0) {
                            buttons[i].click();
                            return 'clicked';
                        }
                    }
                    // submit ボタンを試す
                    var submit = document.querySelector('button[type=""submit""]');
                    if (submit) { submit.click(); return 'clicked_submit'; }
                    return 'not_found';
                })();
            ";
            await ExecuteScriptAsync(script);
        }

        /// <summary>
        /// 特定フィールド（receiptData ID）の直下にバリデーションエラーがあるか確認
        /// エラーがあればそのメッセージを返す。なければ空文字を返す
        /// </summary>
        public async Task<string> GetFieldValidationErrorAsync(string fieldId)
        {
            string script = string.Format(@"
                (function() {{
                    var el = document.getElementById('{0}');
                    if (!el) return '';
                    // input要素の親や兄弟からエラーメッセージを探す
                    var container = el.parentElement;
                    if (!container) container = el;
                    // 最大3階層上まで探索
                    for (var up = 0; up < 3 && container; up++) {{
                        var errEls = container.querySelectorAll(
                            '[class*=""text-red""], [class*=""error""], [class*=""Error""], ' +
                            '[class*=""destructive""], [role=""alert""], [class*=""invalid""]');
                        for (var i = 0; i < errEls.length; i++) {{
                            var t = errEls[i].textContent.trim();
                            if (t && t.length > 0 && t.length < 200) return t;
                        }}
                        container = container.parentElement;
                    }}
                    return '';
                }})();
            ", EscapeJs(fieldId));
            return CleanScriptResult(await ExecuteScriptAsync(script));
        }

        /// <summary>
        /// エントリー画面の全入力フィールド（receiptData由来）の値をクリアする
        /// ページリロードの代わりに使うことでテスト時間を短縮する
        /// </summary>
        public async Task<int> ClearAllEntryFieldsAsync()
        {
            string script = @"
                (function() {
                    var rdInput = document.querySelector('input[name=""receiptData""]');
                    if (!rdInput) return '0';
                    try {
                        var rd = JSON.parse(rdInput.value);
                        var setter = Object.getOwnPropertyDescriptor(
                            window.HTMLInputElement.prototype, 'value').set;
                        var count = 0;
                        for (var i = 0; i < rd.length; i++) {
                            var el = document.getElementById('' + rd[i].id);
                            if (el) {
                                el.focus();
                                setter.call(el, '');
                                el.dispatchEvent(new Event('input', {bubbles:true}));
                                el.dispatchEvent(new Event('change', {bubbles:true}));
                                el.blur();
                                count++;
                            }
                        }
                        return '' + count;
                    } catch(e) { return '0'; }
                })();
            ";
            string result = CleanScriptResult(await ExecuteScriptAsync(script));
            int cleared;
            int.TryParse(result, out cleared);
            return cleared;
        }

        /// <summary>
        /// Excel列のインデックス（0始まり）に対応するWebフィールドのIDを返す
        /// Webフィールドは sortNo 順にソートされたものを使う
        /// </summary>
        public async Task<string> GetFieldIdByIndexAsync(int excelIndex)
        {
            var pageInfo = await GetEntryPageInfoAsync();
            if (pageInfo.fields == null) return "";

            var sortedFields = new List<EntryFieldInfo>(pageInfo.fields);
            sortedFields.Sort((a, b) => a.sortNo.CompareTo(b.sortNo));

            if (excelIndex >= 0 && excelIndex < sortedFields.Count)
            {
                return sortedFields[excelIndex].id;
            }
            return "";
        }

        /// <summary>
        /// エントリー画面のバリデーションエラーメッセージを取得（赤文字）
        /// </summary>
        public async Task<List<string>> GetValidationErrorsAsync()
        {
            string script = @"
                (function() {
                    var errors = [];
                    var reds = document.querySelectorAll(
                        '[class*=""text-red""], [class*=""error""], [class*=""Error""], ' +
                        '[class*=""destructive""], [role=""alert""], [class*=""invalid""]');
                    for (var i = 0; i < reds.length; i++) {
                        var t = reds[i].textContent.trim();
                        if (t && t.length > 0 && errors.indexOf(t) < 0) errors.push(t);
                    }
                    return JSON.stringify(errors);
                })();
            ";
            string json = CleanScriptResult(await ExecuteScriptAsync(script));
            try
            {
                return Newtonsoft.Json.JsonConvert.DeserializeObject<List<string>>(json)
                    ?? new List<string>();
            }
            catch
            {
                return new List<string>();
            }
        }

        /// <summary>
        /// エントリー画面の全フィールドについて、バリデーションエラーを個別に取得する。
        /// Webエントリー画面のフィールド数を返す（Excel列数ではなく実際の項目数）
        /// </summary>
        public async Task<int> GetEntryFieldCountAsync()
        {
            var pageInfo = await GetEntryPageInfoAsync();
            if (pageInfo.fields == null) return 0;
            return pageInfo.fields.Count;
        }

        /// <summary>
        /// receiptData の sortNo 順で各フィールドを走査し、エラーがあるフィールドの情報を返す。
        /// 戻り値: List of FieldError (index=0始まり, label, fieldId, errorMessage)
        /// </summary>
        public async Task<List<FieldError>> GetAllFieldValidationErrorsAsync()
        {
            var result = new List<FieldError>();
            var pageInfo = await GetEntryPageInfoAsync();
            if (pageInfo.fields == null || pageInfo.fields.Count == 0) return result;

            // sortNo順でソート
            var sortedFields = new List<EntryFieldInfo>(pageInfo.fields);
            sortedFields.Sort((a, b) => a.sortNo.CompareTo(b.sortNo));

            for (int i = 0; i < sortedFields.Count; i++)
            {
                string err = await GetFieldValidationErrorAsync(sortedFields[i].id);
                if (!string.IsNullOrEmpty(err))
                {
                    var fe = new FieldError();
                    fe.Index = i;
                    fe.Label = sortedFields[i].label ?? "";
                    fe.FieldId = sortedFields[i].id;
                    fe.ErrorMessage = err;
                    result.Add(fe);
                }
            }
            return result;
        }

        /// <summary>
        /// フィールド別エラー情報
        /// </summary>
        public class FieldError
        {
            public int Index;
            public string Label;
            public string FieldId;
            public string ErrorMessage;

            public FieldError()
            {
                Label = "";
                FieldId = "";
                ErrorMessage = "";
            }

            /// <summary>
            /// "#1 CD1: エラーメッセージ" 形式の文字列を返す (1始まり)
            /// </summary>
            public override string ToString()
            {
                return string.Format("#{0} {1}: {2}", Index + 1, Label, ErrorMessage);
            }
        }

        /// <summary>
        /// 現在のページをリロード
        /// </summary>
        public async Task ReloadPageAsync()
        {
            _webView.CoreWebView2.Reload();
            await Task.Delay(_defaultWaitMs);
        }

        /// <summary>
        /// 団体選択ページへ遷移する（/tp/lgselect へ直接移動）
        /// </summary>
        public async Task<bool> NavigateToOrgSelectAsync()
        {
            string currentUrl = GetCurrentUrl();
            // ベースURLを抽出
            string baseUrl = "";
            int tpIdx = currentUrl.IndexOf("/tp/");
            if (tpIdx >= 0)
            {
                baseUrl = currentUrl.Substring(0, tpIdx);
            }
            else
            {
                // URLからホスト部分を取得
                try
                {
                    var uri = new Uri(currentUrl);
                    baseUrl = uri.Scheme + "://" + uri.Host;
                    if (!uri.IsDefaultPort) baseUrl += ":" + uri.Port;
                }
                catch
                {
                    return false;
                }
            }

            string lgSelectUrl = baseUrl + "/tp/lgselect";
            await NavigateAsync(lgSelectUrl);

            // lgselect ページに遷移したか確認
            return await WaitForUrlContainsAsync("/tp/lgselect", 120000);
        }

        /// <summary>
        /// 「ダッシュボードへ」ボタンをクリック
        /// </summary>
        public async Task ClickBackToDashboardAsync()
        {
            string script = @"
                (function() {
                    var buttons = document.querySelectorAll('button');
                    for (var i = 0; i < buttons.length; i++) {
                        if (buttons[i].textContent.indexOf('ダッシュボード') >= 0) {
                            buttons[i].click(); return 'clicked';
                        }
                    }
                    return 'not_found';
                })();
            ";
            await ExecuteScriptAsync(script);
        }

        /// <summary>
        /// スクリーンショットを保存
        /// </summary>
        public async Task<string> TakeScreenshotAsync(string directory, string prefix)
        {
            try
            {
                System.IO.Directory.CreateDirectory(directory);
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");
                string fileName = string.Format("{0}_{1}.png", prefix, timestamp);
                string filePath = System.IO.Path.Combine(directory, fileName);

                using (var stream = new System.IO.MemoryStream())
                {
                    await _webView.CoreWebView2.CapturePreviewAsync(
                        CoreWebView2CapturePreviewImageFormat.Png, stream);
                    System.IO.File.WriteAllBytes(filePath, stream.ToArray());
                }
                return filePath;
            }
            catch
            {
                return "";
            }
        }

        // --- 内部クラス ---
        private class FieldMapEntry
        {
            public string id { get; set; }
            public string label { get; set; }
            public int index { get; set; }
        }

        private class EntryFieldId
        {
            public int sortNo { get; set; }
            public string id { get; set; }
        }

        /// <summary>
        /// エントリー画面の情報
        /// </summary>
        public class EntryPageInfo
        {
            public string batchSeqNo { get; set; }
            public string paymentDate { get; set; }
            public string formKind { get; set; }
            public string formName { get; set; }
            public List<EntryFieldInfo> fields { get; set; }

            public EntryPageInfo()
            {
                batchSeqNo = "";
                paymentDate = "";
                formKind = "";
                formName = "";
                fields = new List<EntryFieldInfo>();
            }
        }

        public class EntryFieldInfo
        {
            public int sortNo { get; set; }
            public string label { get; set; }
            public string id { get; set; }
            public string value { get; set; }
        }

        /// <summary>
        /// 団体選択ページの団体情報
        /// </summary>
        public class OrganizationInfo
        {
            public string name { get; set; }
            public string paymentDate { get; set; }
            public int entryCount { get; set; }
            public int verifyCount { get; set; }
            public int svCount { get; set; }
            public int rowIndex { get; set; }

            public override string ToString()
            {
                return name;
            }
        }

        // ================================================
        // 正規化ヘルパー
        // ================================================

        /// <summary>
        /// 全角→半角に変換して正規化（ＣＤ１ → CD1、豊田市口座番号 → 豊田市口座番号 等）
        /// Full-width ASCII (0xFF01-0xFF5E) を half-width (0x0021-0x007E) に変換
        /// </summary>
        public static string NormalizeToHalfWidth(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new System.Text.StringBuilder(s.Length);
            foreach (char c in s)
            {
                // Full-width ASCII → half-width ASCII
                if (c >= '\uFF01' && c <= '\uFF5E')
                {
                    sb.Append((char)(c - 0xFEE0));
                }
                // Full-width space → half-width space
                else if (c == '\u3000')
                {
                    sb.Append(' ');
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString().Trim();
        }

        /// <summary>
        /// エントリー画面で、Excel項目名とWeb上のラベルを正規化マッチングして値を入力
        /// receiptData から項目リストを取得し、全角/半角を統一して照合する
        /// 戻り値: 入力できた項目数
        /// </summary>
        public async Task<int> FillEntryFieldsNormalizedAsync(Dictionary<string, string> inputValues)
        {
            // receiptData からフィールド情報を取得
            var pageInfo = await GetEntryPageInfoAsync();
            if (pageInfo.fields == null || pageInfo.fields.Count == 0) return 0;

            // Webフィールドを sortNo 順にソート
            var sortedFields = new List<EntryFieldInfo>(pageInfo.fields);
            sortedFields.Sort((a, b) => a.sortNo.CompareTo(b.sortNo));

            // Excel の InputValues を順番にリスト化（Dictionary の列挙順 = Excel列順）
            var valuesList = new List<KeyValuePair<string, string>>();
            foreach (var kv in inputValues)
            {
                valuesList.Add(kv);
            }

            int filled = 0;
            // sortNo 順の Web フィールドに対して、Excel の値を順番に流し込む
            int limit = Math.Min(sortedFields.Count, valuesList.Count);
            for (int idx = 0; idx < limit; idx++)
            {
                string value = valuesList[idx].Value;
                if (string.IsNullOrEmpty(value)) continue;

                string targetId = sortedFields[idx].id;
                bool ok = await SetFieldValueAsync(targetId, value);
                if (ok) filled++;

                // 「00000」のような複数桁の0が「0」一文字に置換された場合は、
                // 同じ桁数の「11111」に置き換えて再投入する
                if (ok && value.Length >= 2 && IsAllSameChar(value, '0'))
                {
                    string actual = await GetFieldValueAsync(targetId);
                    if (actual != null && actual.Length < value.Length)
                    {
                        string replaced = new string('1', value.Length);
                        await SetFieldValueAsync(targetId, replaced);
                    }
                }
                await Task.Delay(100);
            }
            return filled;
        }

        private static bool IsAllSameChar(string s, char c)
        {
            if (string.IsNullOrEmpty(s)) return false;
            for (int i = 0; i < s.Length; i++) if (s[i] != c) return false;
            return true;
        }

        private async Task<bool> SetFieldValueAsync(string targetId, string value)
        {
            string setScript = string.Format(@"
                (function() {{
                    var el = document.getElementById('{0}');
                    if (el) {{
                        if (!window.__setReactValue) {{
                            window.__setReactValue = function(e, v) {{
                                var s = Object.getOwnPropertyDescriptor(
                                    window.HTMLInputElement.prototype, 'value').set;
                                s.call(e, v);
                                e.dispatchEvent(new Event('input', {{bubbles:true}}));
                                e.dispatchEvent(new Event('change', {{bubbles:true}}));
                            }};
                        }}
                        el.focus();
                        window.__setReactValue(el, '{1}');
                        el.blur();
                    }}
                    return el ? 'set' : 'not_found';
                }})();
            ", EscapeJs(targetId), EscapeJs(value));
            string r = CleanScriptResult(await ExecuteScriptAsync(setScript));
            return r.Contains("set");
        }

        private async Task<string> GetFieldValueAsync(string targetId)
        {
            string script = string.Format(@"
                (function() {{
                    var el = document.getElementById('{0}');
                    return el ? (el.value || '') : '__notfound__';
                }})();
            ", EscapeJs(targetId));
            string r = CleanScriptResult(await ExecuteScriptAsync(script));
            if (r == "__notfound__") return null;
            return r;
        }

        /// <summary>
        /// エントリー画面のフィールドマッピングをデバッグ出力用に取得
        /// Excel項目名リストとWeb上のラベルの対応を返す
        /// </summary>
        public async Task<string> GetFieldMappingDebugAsync(Dictionary<string, string> inputValues)
        {
            var pageInfo = await GetEntryPageInfoAsync();
            if (pageInfo.fields == null || pageInfo.fields.Count == 0)
                return "receiptData フィールドなし";

            // Webフィールドを sortNo 順にソート
            var sortedFields = new List<EntryFieldInfo>(pageInfo.fields);
            sortedFields.Sort((a, b) => a.sortNo.CompareTo(b.sortNo));

            var lines = new List<string>();
            lines.Add(string.Format("Web項目数: {0}, Excel入力項目数: {1}",
                sortedFields.Count, inputValues.Count));
            lines.Add("--- 順番マッピング (Excel列順 → Web sortNo順) ---");

            // Excel の InputValues を順番にリスト化
            var valuesList = new List<KeyValuePair<string, string>>();
            foreach (var kv in inputValues)
            {
                valuesList.Add(kv);
            }

            int limit = Math.Max(sortedFields.Count, valuesList.Count);
            for (int idx = 0; idx < limit; idx++)
            {
                string excelPart = idx < valuesList.Count
                    ? string.Format("Excel[{0}]={1}", valuesList[idx].Key,
                        string.IsNullOrEmpty(valuesList[idx].Value) ? "(空)" : valuesList[idx].Value)
                    : "(Excel項目なし)";

                string webPart = idx < sortedFields.Count
                    ? string.Format("Web[sortNo={0}, label={1}, id={2}]",
                        sortedFields[idx].sortNo, sortedFields[idx].label, sortedFields[idx].id)
                    : "(Web項目なし)";

                lines.Add(string.Format("  #{0}: {1} → {2}", idx + 1, excelPart, webPart));
            }
            return string.Join("\n", lines);
        }

        // --- ヘルパー ---
        private string EscapeJs(string s)
        {
            if (s == null) return "";
            return s.Replace("\\", "\\\\").Replace("'", "\\'").Replace("\n", "\\n").Replace("\r", "");
        }

        private string CleanScriptResult(string result)
        {
            if (result == null) return "";
            // WebView2はJSON文字列として返すので、外側の引用符を除去
            if (result.StartsWith("\"") && result.EndsWith("\""))
            {
                result = result.Substring(1, result.Length - 2);
                result = result.Replace("\\\"", "\"").Replace("\\\\", "\\")
                    .Replace("\\n", "\n").Replace("\\t", "\t");
            }
            return result;
        }
    }
}
