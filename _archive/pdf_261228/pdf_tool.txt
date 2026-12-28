@echo off
setlocal
title Excel to PDF
set "KOFA_SELF=%~f0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -Command "$t=[IO.File]::ReadAllText($env:KOFA_SELF,[Text.Encoding]::UTF8); & ([scriptblock]::Create($t.Substring($t.IndexOf('#PS'+'-START'))))"
set "KOFA_RC=%ERRORLEVEL%"
echo.
pause
exit /b %KOFA_RC%

#PS-START
# このファイルと同じフォルダにある .xlsx を、このPCの Excel で「ブック全体」の PDF にする。
# 何もインストールしない。外へは何も送らない。元の Excel は書き換えない。
# 同じ名前の PDF がすでにあれば上書きせずに飛ばす。
$ErrorActionPreference = 'Stop'
$dir = Split-Path -LiteralPath $env:KOFA_SELF
$books = @(Get-ChildItem -LiteralPath $dir -File |
    Where-Object { $_.Extension -eq '.xlsx' -and -not $_.Name.StartsWith('~$') } | Sort-Object Name)

if ($books.Count -eq 0) {
    Write-Host 'このフォルダに Excel ファイルがありません。' -ForegroundColor Red
    Write-Host 'ZIP の中から直接開いたときは、ZIP を右クリックして「すべて展開」し、'
    Write-Host '展開したフォルダの中の「PDFにする」をダブルクリックしてください。'
    exit 1
}

Write-Host "Excel $($books.Count) 件を PDF にします。1件 10秒ほどかかります。"
Write-Host '終わるまで、この画面は閉じないでください。'
Write-Host ''

$made = 0; $skipped = 0; $failed = @()
$app = $null; $blank = $null
$work = Join-Path ([IO.Path]::GetTempPath()) ('kofa_pdf_' + [guid]::NewGuid().ToString('N'))
try {
    try {
        # 専用の Excel を新しく起こす。いま開いている Excel には触らない
        $app = New-Object -ComObject Excel.Application
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3     # マクロは動かさない
    } catch {
        Write-Host 'この PC の Excel を動かせませんでした。' -ForegroundColor Red
        Write-Host 'Windows 版の Excel が入っていないか、会社の設定で止められている可能性があります。'
        Write-Host "詳細: $($_.Exception.Message)"
        exit 1
    }
    # Excel は PDF を作るときも「いつも使うプリンター」につなごうとし、つながらないと待ち画面で止まる。
    # この Excel の中だけ Windows 標準の Microsoft Print to PDF に替える（PC の設定は変わらない）。
    # 冊子が1つも開いていないと替えられないので、空の冊子を最後まで開いておく。
    try {
        $blank = $app.Workbooks.Add()
        $name = 'Microsoft Print to PDF'
        $dev = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices').$name
        $app.ActivePrinter = "$name on $(($dev -split ',')[1])"
    } catch {
        Write-Host '（PDF 用のプリンターに替えられなかったので、いつものプリンターの設定で作ります）' -ForegroundColor Yellow
    }
    [void](New-Item -ItemType Directory -Path $work)
    $i = 0
    foreach ($b in $books) {
        $i++
        $out = Join-Path $dir ($b.BaseName + '.pdf')
        Write-Host "[$i/$($books.Count)] $($b.Name) ... " -NoNewline
        if (Test-Path -LiteralPath $out) {
            Write-Host 'PDF がすでにあるので飛ばしました' -ForegroundColor Yellow
            $skipped++
            continue
        }
        $src = Join-Path $work "$i.xlsx"
        $tmp = Join-Path $work "$i.pdf"
        $wb = $null
        try {
            Copy-Item -LiteralPath $b.FullName -Destination $src
            $wb = $app.Workbooks.Open($src, 0, $true)          # リンク更新なし・読み取り専用
            # ブックに対して呼ぶ = 発行対象「ブック全体」。印刷範囲は無視しない
            $wb.ExportAsFixedFormat(0, $tmp, 0, $true, $false)
            Move-Item -LiteralPath $tmp -Destination $out
            Write-Host 'できました' -ForegroundColor Green
            $made++
        } catch {
            Write-Host "失敗: $($_.Exception.Message)" -ForegroundColor Red
            $failed += $b.Name
        } finally {
            if ($wb) { try { $wb.Close($false) } catch {} }
            $wb = $null
        }
    }
} finally {
    if ($app) {
        if ($blank) { try { $blank.Close($false) } catch {}; $blank = $null }
        try {
            if ($app.Workbooks.Count) {
                # 途中でダブルクリックされた別の冊子が入ってきていたら、閉じずに渡す
                $app.DisplayAlerts = $true
                $app.AutomationSecurity = 1
                $app.Visible = $true
                $app.UserControl = $true
            } else {
                $app.Quit()
            }
        } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
        $app = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
}

Write-Host ''
Write-Host "PDF を $made 件作りました。" -NoNewline
if ($skipped) { Write-Host " すでにあった $skipped 件は飛ばしました。" -NoNewline }
Write-Host ''
if ($failed.Count) {
    Write-Host "PDF にできなかったファイル: $($failed -join '、')" -ForegroundColor Red
    exit 1
}
exit 0
