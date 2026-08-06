# Сохраняет и закрывает только бюджет.xlsx в Excel (если файл открыт).
# Вызывается из .bat перед записью файла парсером, чтобы пользователю
# не пришлось закрывать файл вручную. Другие книги Excel не трогает.
$ErrorActionPreference = 'SilentlyContinue'

if (-not (Get-Process -Name EXCEL -ErrorAction SilentlyContinue)) {
    exit 0
}

$target = Join-Path $PSScriptRoot 'бюджет.xlsx'
$excel = $null
try {
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
} catch {
    exit 0
}

try {
    foreach ($wb in @($excel.Workbooks)) {
        if ($wb.FullName -eq $target) {
            $wb.Save()
            $wb.Close($false)
            Write-Host 'бюджет.xlsx сохранён и закрыт в Excel.'
        }
    }
} catch {
    Write-Host "Не удалось закрыть бюджет.xlsx автоматически: $($_.Exception.Message)"
} finally {
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
exit 0
