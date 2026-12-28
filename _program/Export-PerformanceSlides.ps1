[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InputJson,
    [Parameter(Mandatory = $true)][string]$OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$palette = @{
    Paper = '#FAF0DF'
    Body = '#FFF8EB'
    Total = '#EFE1CE'
    Red = '#AE2026'
    Grid = '#D8CBB8'
    Ink = '#161412'
    White = '#FFFFFF'
}
$columnLabels = @('Store', 'Name', 'Check Average', 'Wine %')
$columnWidths = @(132, 343, 221, 163)
$brushes = @{}
$fonts = @{}

function Get-SlideBrush([string]$Color) {
    if (-not $brushes.ContainsKey($Color)) {
        $brushes[$Color] = [Drawing.SolidBrush]::new([Drawing.ColorTranslator]::FromHtml($Color))
    }
    return $brushes[$Color]
}

function Draw-SlideText {
    param(
        [Drawing.Graphics]$Graphics,
        [AllowEmptyString()][string]$Text,
        [Drawing.RectangleF]$Bounds,
        [int]$Size,
        [string]$Color = $palette.Ink,
        [string]$Family = 'Arial',
        [switch]$Bold,
        [switch]$Left
    )
    if ([string]::IsNullOrEmpty($Text)) { return }
    $style = [Drawing.FontStyle]::Regular
    if ($Bold) { $style = [Drawing.FontStyle]::Bold }
    $format = [Drawing.StringFormat]::new()
    try {
        $format.FormatFlags = [Drawing.StringFormatFlags]::NoWrap
        $format.LineAlignment = [Drawing.StringAlignment]::Center
        $format.Alignment = [Drawing.StringAlignment]::Center
        if ($Left) { $format.Alignment = [Drawing.StringAlignment]::Near }
        while ($true) {
            $key = "$Family/$style/$Size"
            if (-not $fonts.ContainsKey($key)) {
                $fonts[$key] = [Drawing.Font]::new($Family, $Size, $style, [Drawing.GraphicsUnit]::Pixel)
            }
            $font = $fonts[$key]
            if ($Graphics.MeasureString($Text, $font).Width -le $Bounds.Width) { break }
            $Size -= 1
            if ($Size -lt 15) { throw 'A signage field is too wide for the slide.' }
        }
        $Graphics.DrawString($Text, $font, (Get-SlideBrush $Color), $Bounds, $format)
    }
    finally { $format.Dispose() }
}

function Draw-PerformanceTable {
    param(
        [Drawing.Graphics]$Graphics,
        [Drawing.Pen]$GridPen,
        [object[]]$Rows,
        [int]$Left,
        [int]$RowHeight
    )
    $top = 192
    $headerHeight = 60
    $fontSize = [int][Math]::Min(32, [Math]::Floor($RowHeight * 0.57))
    $x = $Left
    for ($column = 0; $column -lt $columnWidths.Count; $column++) {
        $width = $columnWidths[$column]
        $cell = [Drawing.RectangleF]::new($x, $top, $width, $headerHeight)
        $Graphics.FillRectangle((Get-SlideBrush $palette.Red), $cell)
        Draw-SlideText -Graphics $Graphics -Text $columnLabels[$column] -Bounds $cell -Size 29 -Color $palette.White -Bold
        $x += $width
    }

    $y = $top + $headerHeight
    foreach ($row in $Rows) {
        $x = $Left
        $values = @($row.store, $row.name, $row.check_average, $row.wine_percent)
        $background = $palette.Body
        if ($row.is_total) { $background = $palette.Total }
        $fills = @($background, $background, $background, $background)
        if ($row.check_fill) { $fills[2] = $row.check_fill }
        if ($row.wine_fill) { $fills[3] = $row.wine_fill }
        for ($column = 0; $column -lt $columnWidths.Count; $column++) {
            $width = $columnWidths[$column]
            $cell = [Drawing.RectangleF]::new($x, $y, $width, $RowHeight)
            $Graphics.FillRectangle((Get-SlideBrush $fills[$column]), $cell)
            $Graphics.DrawRectangle($GridPen, $x, $y, $width, $RowHeight)
            $textBounds = [Drawing.RectangleF]::new($x + 10, $y, $width - 20, $RowHeight)
            Draw-SlideText -Graphics $Graphics -Text $values[$column] -Bounds $textBounds -Size $fontSize `
                -Bold:$row.is_total -Left:($column -eq 1)
            $x += $width
        }
        $y += $RowHeight
    }
}

function Confirm-SlideRows([object[]]$Rows, [string]$StoreCode) {
    if ($Rows.Count -lt 2 -or $Rows.Count -gt 50) {
        throw 'A performance slide requires a total and between one and 49 roster rows.'
    }
    for ($index = 0; $index -lt $Rows.Count; $index++) {
        $row = $Rows[$index]
        if ($row.is_total -isnot [bool] -or $row.is_total -ne ($index -eq 0)) {
            throw 'The first row must be the only store total.'
        }
        foreach ($value in @($row.store, $row.name, $row.check_average, $row.wine_percent)) {
            if ($value -isnot [string] -or $value.Length -gt 90 -or $value -match '[\p{Cc}\u2028\u2029]') {
                throw 'A signage row contains an invalid display field.'
            }
        }
        if ($row.store -cne $StoreCode -or (-not $row.is_total -and -not $row.name.Trim())) {
            throw 'A signage row belongs to a different store or has a blank roster name.'
        }
        foreach ($fill in @($row.check_fill, $row.wine_fill)) {
            if ($null -ne $fill -and $fill -cnotmatch '^#[0-9A-F]{6}$') {
                throw 'Cell colors must be uppercase #RRGGBB values or null.'
            }
        }
    }
}

function Save-PerformanceSlide([object[]]$Rows, [string]$Title, [string]$Path) {
    $split = [int][Math]::Ceiling($Rows.Count / 2)
    $rowHeight = [int][Math]::Min(62, [Math]::Floor(670 / $split))
    $leftRows = $Rows[0..($split - 1)]
    $rightRows = $Rows[$split..($Rows.Count - 1)]

    $bitmap = [Drawing.Bitmap]::new(1920, 1080)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $framePen = [Drawing.Pen]::new([Drawing.ColorTranslator]::FromHtml($palette.Red), 3)
    $gridPen = [Drawing.Pen]::new([Drawing.ColorTranslator]::FromHtml($palette.Grid), 1)
    try {
        $graphics.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit
        $graphics.Clear([Drawing.ColorTranslator]::FromHtml($palette.Paper))
        $graphics.DrawRectangle($framePen, 49, 47, 1822, 986)
        Draw-SlideText -Graphics $graphics -Text $Title -Size 68 -Bold `
            -Bounds ([Drawing.RectangleF]::new(77, 70, 1766, 107))
        Draw-PerformanceTable -Graphics $graphics -GridPen $gridPen -Rows $leftRows -Left 80 -RowHeight $rowHeight
        Draw-PerformanceTable -Graphics $graphics -GridPen $gridPen -Rows $rightRows -Left 981 -RowHeight $rowHeight
        Draw-SlideText -Graphics $graphics -Text ('RUTH' + [char]0x2019 + 'S CHRIS STEAK HOUSE') `
            -Size 41 -Family 'Georgia' -Color $palette.Red -Bold `
            -Bounds ([Drawing.RectangleF]::new(110, 939, 1700, 74))
        $bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::Png)
    }
    finally {
        $gridPen.Dispose()
        $framePen.Dispose()
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

$payload = Get-Content -LiteralPath $InputJson -Raw -Encoding UTF8 | ConvertFrom-Json
$weekEnd = [datetime]::ParseExact($payload.week_end, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
if ($weekEnd.DayOfWeek -ne [DayOfWeek]::Sunday) { throw 'The slide week must end on Sunday.' }
$startLabel = $weekEnd.AddDays(-5).ToString('MM.dd', [Globalization.CultureInfo]::InvariantCulture)
$endLabel = $weekEnd.ToString('MM.dd.yy', [Globalization.CultureInfo]::InvariantCulture)
$expectedTitle = 'Server Performance ' + $startLabel + [char]0x2013 + $endLabel
if ($payload.title -cne $expectedTitle) { throw 'The slide title does not match the requested week.' }
$storeCodes = @('RVA', 'VB')
$workbookCodes = @{ RVA = 'RICH'; VB = 'VB' }
foreach ($code in $storeCodes) {
    Confirm-SlideRows -Rows @($payload.locations.$code.rows) -StoreCode $workbookCodes[$code]
}

$output = [IO.Directory]::CreateDirectory([IO.Path]::GetFullPath($OutputDirectory))
$scratch = [IO.Directory]::CreateDirectory((Join-Path $output.FullName ('.render-' + [guid]::NewGuid().ToString('N'))))
try {
    foreach ($code in $storeCodes) {
        $name = "Red_Onion_Server_Performance_${code}_$($payload.week_end).png"
        Save-PerformanceSlide -Rows @($payload.locations.$code.rows) -Title $payload.title -Path (Join-Path $scratch.FullName $name)
    }
    foreach ($code in $storeCodes) {
        $name = "Red_Onion_Server_Performance_${code}_$($payload.week_end).png"
        $destination = Join-Path $output.FullName $name
        Move-Item -LiteralPath (Join-Path $scratch.FullName $name) -Destination $destination -Force
        $destination
    }
}
finally {
    foreach ($resource in $brushes.Values) { $resource.Dispose() }
    foreach ($resource in $fonts.Values) { $resource.Dispose() }
    foreach ($file in $scratch.GetFiles('*.png')) { $file.Delete() }
    $scratch.Delete()
}
