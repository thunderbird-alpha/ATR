# VisualStudio ビルド成果物を ZIP 圧縮して Google ドライブへコピーするスクリプト
# 使い方: PowerShell で本ファイルを右クリック → 「PowerShell で実行」
#         または: powershell -ExecutionPolicy Bypass -File deploy-zip.ps1

$ErrorActionPreference = 'Stop'

# --- 設定 ---
$ScriptDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$SourceDir   = Join-Path $ScriptDir 'AutoTestRunner\bin\Debug'
$DestDir     = 'I:\マイドライブ\テスト支援'
$ExcludeDirs = @('AutoTestRunner.exe.WebView2')

if (-not (Test-Path $SourceDir)) {
    Write-Error "ビルド成果物フォルダが見つかりません: $SourceDir"
    exit 1
}
if (-not (Test-Path $DestDir)) {
    New-Item -ItemType Directory -Path $DestDir -Force | Out-Null
}

# --- 次の連番を決定 (T001.zip, T002.zip, ...) ---
$existing = Get-ChildItem -Path $DestDir -Filter 'T???.zip' -File -ErrorAction SilentlyContinue |
    ForEach-Object {
        if ($_.BaseName -match '^T(\d{3})$') { [int]$matches[1] }
    }
$next = if ($existing) { ($existing | Measure-Object -Maximum).Maximum + 1 } else { 1 }
if ($next -gt 999) { Write-Error 'T999.zip を超えました'; exit 1 }
$zipName = 'T{0:D3}.zip' -f [int]$next
$zipPath = Join-Path $DestDir $zipName

# --- 一時フォルダにコピー (除外フォルダを除外) ---
$tempRoot = Join-Path $env:TEMP ("AutoTestRunner_zip_" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
try {
    $excludeArgs = @()
    foreach ($d in $ExcludeDirs) { $excludeArgs += '/XD'; $excludeArgs += (Join-Path $SourceDir $d) }
    # robocopy: /E 全サブフォルダ, /NFL /NDL /NJH /NJS 静音, /XD で除外
    & robocopy $SourceDir $tempRoot /E /NFL /NDL /NJH /NJS /NP /R:1 /W:1 @excludeArgs | Out-Null
    if ($LASTEXITCODE -ge 8) { Write-Error "robocopy 失敗 (code=$LASTEXITCODE)"; exit 1 }

    # --- ZIP 化 ---
    Write-Host "ZIP 作成中: $zipPath"
    Compress-Archive -Path (Join-Path $tempRoot '*') -DestinationPath $zipPath -Force
    Write-Host "完了: $zipPath"
}
finally {
    if (Test-Path $tempRoot) { Remove-Item -Path $tempRoot -Recurse -Force -ErrorAction SilentlyContinue }
}
