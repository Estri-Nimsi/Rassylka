param(
    [string]$Mode,
    [string]$ExcelPath,
    [string]$JsonPath
)

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$Excel = New-Object -ComObject Excel.Application
$Excel.Visible = $false
$Excel.DisplayAlerts = $false

try {
    $Wb = $Excel.Workbooks.Open($ExcelPath)
    $Sheet = $Wb.Sheets.Item(1)

    if ($Mode -eq "read") {
        $Recipients = @()
        $Row = 1
        while ($true) {
            $Email = $Sheet.Cells.Item($Row, 1).Text.Trim()
            if ([string]::IsNullOrWhiteSpace($Email)) { break }
            if ($Row -eq 1 -and $Email -notmatch "@") { $Row++; continue }
            $Recipients += @{
                row   = $Row
                email = $Email
                name  = $Sheet.Cells.Item($Row, 2).Text.Trim()
            }
            $Row++
        }

        $Data = @{
            subject     = $Sheet.Cells.Item(1, 3).Text.Trim()
            body        = $Sheet.Cells.Item(2, 3).Text
            attachments = $Sheet.Cells.Item(3, 3).Text.Trim()
            topBanner   = $Sheet.Cells.Item(4, 3).Text.Trim().Trim('"')
            botBanner   = $Sheet.Cells.Item(5, 3).Text.Trim().Trim('"')
            fromAddress = $Sheet.Cells.Item(6, 3).Text.Trim()
            recipients  = $Recipients
        }
        $Data | ConvertTo-Json -Depth 4 -Compress | Out-File -FilePath $JsonPath -Encoding UTF8
    }
    elseif ($Mode -eq "write") {
        $Items = Get-Content -Path $JsonPath -Encoding UTF8 | ConvertFrom-Json
        foreach ($Item in $Items) {
            $Sheet.Cells.Item([int]$Item.row, 4).Value2 = $Item.status
        }
        $Wb.Save()
    }
}
finally {
    if ($Wb) { $Wb.Close($false) }
    $Excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null
}
