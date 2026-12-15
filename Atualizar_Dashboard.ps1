param(
 [string]$ExcelPath = "$env:USERPROFILE\OneDrive - AEGEA Saneamento e Participações S.A\Desktop\Contagem Diaria\Contagem_Diaria_Evoluida.xlsx",
 [int]$Port = 8765
)
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$JsonPath = Join-Path $Root "dados.json"
$HtmlPath = Join-Path $Root "Dashboard.html"
$script:LastStamp = [datetime]::MinValue

function Update-Data {
    if (!(Test-Path -LiteralPath $ExcelPath)) { throw "Arquivo Excel não encontrado: $ExcelPath" }
    $excel = $null; $book = $null; $sheet = $null; $used = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        # Open with only the required argument; avoids COM argument-type mismatch on some Office versions.
        $book = $excel.Workbooks.Open([string]$ExcelPath, 0, $true)
        $sheet = $book.Worksheets.Item("HISTORICO")
        $used = $sheet.UsedRange
        $firstRow = [int]$used.Row
        $lastRow = $firstRow + [int]$used.Rows.Count - 1
        $records = New-Object System.Collections.Generic.List[object]

        for ($row = ($firstRow + 1); $row -le $lastRow; $row++) {
            $dateVal = $sheet.Cells.Item($row,1).Value2
            $codeVal = $sheet.Cells.Item($row,2).Text
            if ($null -eq $dateVal -or "$dateVal".Trim() -eq "" -or $null -eq $codeVal -or "$codeVal".Trim() -eq "") { continue }

            $dateText = ""
            try {
                if ($dateVal -is [double] -or $dateVal -is [int] -or $dateVal -is [decimal]) {
                    $dateText = [datetime]::FromOADate([double]$dateVal).ToString("yyyy-MM-dd")
                } else {
                    $parsed = [datetime]::MinValue
                    if ([datetime]::TryParse([string]$dateVal, [ref]$parsed)) { $dateText = $parsed.ToString("yyyy-MM-dd") }
                    else { $dateText = [string]$dateVal }
                }
            } catch { $dateText = [string]$dateVal }

            $desc = [string]$sheet.Cells.Item($row,3).Text
            $unit = [string]$sheet.Cells.Item($row,4).Text
            $family = [string]$sheet.Cells.Item($row,5).Text
            $unitPriceRaw = $sheet.Cells.Item($row,6).Value2
            $currentRaw = $sheet.Cells.Item($row,8).Value2
            $countedRaw = $sheet.Cells.Item($row,9).Value2
            $unitPrice = 0.0; $current = 0.0; $counted = 0.0; $difference = $null
            $validPrice = $null -ne $unitPriceRaw -and "$unitPriceRaw".Trim() -ne ""
            $validCurrent = $null -ne $currentRaw -and "$currentRaw".Trim() -ne ""
            $validCounted = $null -ne $countedRaw -and "$countedRaw".Trim() -ne ""
            if ($validPrice) { $unitPrice = [double]$unitPriceRaw }
            if ($validCurrent) { $current = [double]$currentRaw }
            if ($validCounted) { $counted = [double]$countedRaw }
            if ($validCurrent -and $validCounted) { $difference = $counted - $current }
            $stockValue = $current * $unitPrice
            $varianceValue = if ($null -ne $difference) { [math]::Abs($difference) * $unitPrice } else { 0.0 }

            $records.Add([pscustomobject]@{
                data=$dateText; codigo=([string]$codeVal).Trim(); descricao=$desc.Trim()
                unidade=$unit.Trim(); familia=$family.Trim()
                valorUnitario=$unitPrice; saldoAtual=$current; saldoContagem=$counted
                saldoGeral=$stockValue; impactoDivergencia=$varianceValue; dif=$difference
            })
        }

        $payload = [pscustomobject]@{
            atualizadoEm=(Get-Date).ToString("dd/MM/yyyy HH:mm:ss")
            origem="Contagem_Diaria_Evoluida.xlsx / HISTORICO"
            registros=@($records.ToArray())
        }
        $tmp = "$JsonPath.tmp"
        $payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $tmp -Encoding UTF8
        Move-Item -LiteralPath $tmp -Destination $JsonPath -Force
        $script:LastStamp = (Get-Item -LiteralPath $ExcelPath).LastWriteTime
        Write-Host ("Atualizado: {0} registros | {1}" -f $records.Count, (Get-Date)) -ForegroundColor Green
    }
    finally {
        if ($book) { $book.Close($false) | Out-Null }
        if ($excel) { $excel.Quit() }
        foreach ($obj in @($used,$sheet,$book,$excel)) {
            if ($null -ne $obj) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {} }
        }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

$ConfigPath = Join-Path $Root "config.json"
if (Test-Path -LiteralPath $ConfigPath) {
    try {
        $saved = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
        if ($saved.ExcelPath -and (Test-Path -LiteralPath $saved.ExcelPath)) {
            $ExcelPath = [string]$saved.ExcelPath
        }
    } catch {}
}
if (!(Test-Path -LiteralPath $ExcelPath)) {
    Write-Host "Selecione o arquivo Contagem_Diaria_Evoluida.xlsx na janela que sera aberta." -ForegroundColor Yellow
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = "Selecione a planilha de Contagem Diaria"
        $dialog.Filter = "Arquivos Excel (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Todos os arquivos (*.*)|*.*"
        $dialog.FileName = "Contagem_Diaria_Evoluida.xlsx"
        $dialog.CheckFileExists = $true
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $ExcelPath = $dialog.FileName
            [pscustomobject]@{ ExcelPath=$ExcelPath } | ConvertTo-Json | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
        } else {
            Write-Host "Nenhuma planilha foi selecionada. Encerrando." -ForegroundColor Red
            Read-Host "Pressione ENTER para sair"
            exit 1
        }
    } catch {
        Write-Host "Nao foi possivel abrir a janela para selecionar a planilha: $($_.Exception.Message)" -ForegroundColor Red
        Read-Host "Pressione ENTER para sair"
        exit 1
    }
}
try { Update-Data } catch {
    Write-Host "O Excel nao conseguiu abrir o caminho configurado." -ForegroundColor Yellow
    Write-Host $_.Exception.Message -ForegroundColor DarkYellow
    Write-Host "Selecione manualmente o arquivo Excel na janela a seguir." -ForegroundColor Cyan
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = "Localize Contagem_Diaria_Evoluida.xlsx"
        $dialog.Filter = "Arquivos Excel (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Todos os arquivos (*.*)|*.*"
        $dialog.FileName = "Contagem_Diaria_Evoluida.xlsx"
        $dialog.CheckFileExists = $true
        if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { throw "Nenhum arquivo foi selecionado." }
        $ExcelPath = $dialog.FileName
        [pscustomobject]@{ ExcelPath=$ExcelPath } | ConvertTo-Json | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
        Update-Data
    } catch {
        Write-Host "Falha ao ler Excel:" -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Yellow
        Write-Host "Detalhe: $($_.InvocationInfo.PositionMessage)" -ForegroundColor DarkGray
        Read-Host "Pressione ENTER para sair"
        exit 1
    }
}

$listener = $null
$prefix = $null
$startError = $null
# Se outra janela do dashboard ja estiver usando 8765, tenta automaticamente as portas seguintes.
for ($candidate = $Port; $candidate -le ($Port + 20); $candidate++) {
    $tryListener = New-Object System.Net.HttpListener
    $tryPrefix = "http://localhost:$candidate/"
    [void]$tryListener.Prefixes.Add($tryPrefix)
    try {
        $tryListener.Start()
        $listener = $tryListener
        $prefix = $tryPrefix
        $Port = $candidate
        break
    } catch {
        $startError = $_.Exception.Message
        try { $tryListener.Close() } catch {}
    }
}
if ($null -eq $listener) {
    Write-Host "Nao foi possivel iniciar o servidor nas portas $Port ate $($Port + 20)." -ForegroundColor Red
    Write-Host "Detalhe: $startError" -ForegroundColor Yellow
    Write-Host "Feche outras janelas antigas do Dashboard e tente novamente." -ForegroundColor Yellow
    Read-Host "Pressione ENTER para sair"
    exit 1
}
Write-Host ""
Write-Host "DASHBOARD DE CONTAGEM DIARIA ATIVO" -ForegroundColor Cyan
Write-Host "Endereço: $prefix"
Start-Process $prefix
Write-Host "Mantenha esta janela aberta. Atualização automática ao salvar o Excel."
Write-Host "Para encerrar, pressione CTRL+C."
$task = $listener.GetContextAsync()
while ($listener.IsListening) {
    if ($task.Wait(500)) {
        $ctx = $task.Result
        $task = $listener.GetContextAsync()
        try {
            $path = $ctx.Request.Url.AbsolutePath.ToLowerInvariant()
            if ($path -eq "/dados.json") {
                $bytes = [System.IO.File]::ReadAllBytes($JsonPath)
                $ctx.Response.StatusCode=200; $ctx.Response.ContentType="application/json; charset=utf-8"
            } elseif ($path -eq "/" -or $path -eq "/dashboard.html") {
                $bytes = [System.IO.File]::ReadAllBytes($HtmlPath)
                $ctx.Response.StatusCode=200; $ctx.Response.ContentType="text/html; charset=utf-8"
            } else { $ctx.Response.StatusCode=404; $ctx.Response.Close(); continue }
            $ctx.Response.ContentLength64=$bytes.Length
            $ctx.Response.OutputStream.Write($bytes,0,$bytes.Length)
            $ctx.Response.OutputStream.Close()
        } catch { try { $ctx.Response.StatusCode=500; $ctx.Response.Close() } catch {} }
    }
    if (Test-Path -LiteralPath $ExcelPath) {
        try {
            $stamp = (Get-Item -LiteralPath $ExcelPath).LastWriteTime
            if ($stamp -gt $script:LastStamp) {
                Start-Sleep -Milliseconds 900
                Update-Data
            }
        } catch { Write-Host "Aguardando o Excel ficar disponível: $($_.Exception.Message)" -ForegroundColor Yellow }
    }
}
