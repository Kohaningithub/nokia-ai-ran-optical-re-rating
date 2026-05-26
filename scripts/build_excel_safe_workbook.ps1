param(
  [string]$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
  [string]$OutputFileName = 'nokia_ai_ran_optical_re_rating.xlsx'
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName Microsoft.Office.Interop.Excel
Add-Type -AssemblyName System.Drawing

$dataDir = Join-Path $ProjectRoot 'data'
$outputDir = Join-Path $ProjectRoot 'outputs'
$outputPath = Join-Path $outputDir $OutputFileName

if (-not (Test-Path -LiteralPath $outputDir)) {
  New-Item -ItemType Directory -Path $outputDir | Out-Null
}
if (Test-Path -LiteralPath $outputPath) {
  Remove-Item -LiteralPath $outputPath -Force
}

function Convert-CellValue {
  param(
    [string]$Header,
    [object]$Value
  )

  if ($null -eq $Value) { return $null }
  $text = [string]$Value
  if ([string]::IsNullOrWhiteSpace($text)) { return $null }

  $parsed = 0.0
  $style = [System.Globalization.NumberStyles]::Float
  $culture = [System.Globalization.CultureInfo]::InvariantCulture
  if ([double]::TryParse($text, $style, $culture, [ref]$parsed)) {
    if ($Header -match '(^|_)pct$' -or $Header -match '_return_pct$' -or $Header -eq 'operating_margin_pct' -or $Header -eq 'revenue_growth_pct') {
      return ($parsed / 100.0)
    }
    return $parsed
  }

  return $text
}

function Set-RangeValues {
  param(
    [object]$Worksheet,
    [int]$StartRow,
    [int]$StartCol,
    [object[]]$Rows
  )

  if ($Rows.Count -eq 0) { return $null }
  $rowCount = $Rows.Count
  $colCount = $Rows[0].Count
  $values = New-Object 'object[,]' $rowCount, $colCount
  for ($r = 0; $r -lt $rowCount; $r++) {
    for ($c = 0; $c -lt $colCount; $c++) {
      $values[$r, $c] = $Rows[$r][$c]
    }
  }

  $range = $Worksheet.Range(
    $Worksheet.Cells.Item($StartRow, $StartCol),
    $Worksheet.Cells.Item($StartRow + $rowCount - 1, $StartCol + $colCount - 1)
  )
  $range.Value2 = $values
  return ,$range
}

function Add-DataTable {
  param(
    [object]$Workbook,
    [object]$Worksheet,
    [string]$Title,
    [string]$CsvName,
    [string]$TableName
  )

  $path = Join-Path $dataDir $CsvName
  $data = Import-Csv -LiteralPath $path
  if ($data.Count -eq 0) {
    throw "No rows found in $path"
  }

  $headers = @($data[0].PSObject.Properties.Name)
  $rows = New-Object System.Collections.Generic.List[object[]]
  $rows.Add([object[]]$headers)
  foreach ($item in $data) {
    $row = New-Object object[] $headers.Count
    for ($i = 0; $i -lt $headers.Count; $i++) {
      $row[$i] = Convert-CellValue -Header $headers[$i] -Value $item.($headers[$i])
    }
    $rows.Add($row)
  }

  $Worksheet.Cells.Item(1, 1).Value2 = $Title
  $Worksheet.Cells.Item(1, 1).Font.Bold = $true
  $Worksheet.Cells.Item(1, 1).Font.Size = 15
  $Worksheet.Cells.Item(1, 1).Interior.Color = 0xF2F2F2

  $range = Set-RangeValues -Worksheet $Worksheet -StartRow 3 -StartCol 1 -Rows $rows.ToArray()
  $missing = [System.Reflection.Missing]::Value
  $listObject = $Worksheet.ListObjects.Add(1, $range, $missing, 1)
  $listObject.Name = $TableName
  $listObject.TableStyle = 'TableStyleMedium2'

  for ($col = 1; $col -le $headers.Count; $col++) {
    $header = $headers[$col - 1]
    $dataRange = $Worksheet.Range(
      $Worksheet.Cells.Item(4, $col),
      $Worksheet.Cells.Item(3 + $data.Count, $col)
    )
    if ($header -match '(^|_)pct$' -or $header -match '_return_pct$' -or $header -eq 'operating_margin_pct' -or $header -eq 'revenue_growth_pct') {
      $dataRange.NumberFormat = '0.0%'
    } elseif ($header -match '_eur_m$') {
      $dataRange.NumberFormat = '#,##0'
    } elseif ($header -eq 'amount_usd_b') {
      $dataRange.NumberFormat = '#,##0.0'
    }
  }

  $Worksheet.Rows.Item(3).Font.Bold = $true
  $Worksheet.Columns.AutoFit() | Out-Null
  for ($col = 1; $col -le $headers.Count; $col++) {
    if ($Worksheet.Columns.Item($col).ColumnWidth -gt 48) {
      $Worksheet.Columns.Item($col).ColumnWidth = 48
      $Worksheet.Columns.Item($col).WrapText = $true
    }
  }
  $Worksheet.Rows.AutoFit() | Out-Null
  $Worksheet.Activate()
  $Workbook.Application.ActiveWindow.SplitRow = 3
  $Workbook.Application.ActiveWindow.FreezePanes = $true

  return @{
    Headers = $headers
    Rows = $data
    Range = $range
    Table = $listObject
  }
}

function Set-AccentFill {
  param(
    [object]$Range,
    [int]$Color
  )
  $Range.Interior.Color = $Color
  $Range.Font.Color = 0xFFFFFF
  $Range.Font.Bold = $true
}

$excel = $null
$workbook = $null
try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.SheetsInNewWorkbook = 1
  $missing = [System.Reflection.Missing]::Value

  $workbook = $excel.Workbooks.Add()
  $summary = $workbook.Worksheets.Item(1)
  $summary.Name = 'Summary'

  $nokia = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $nokia.Name = 'Nokia Financials'
  $tracker = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $tracker.Name = 'AI-RAN Tracker'
  $stageRubric = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $stageRubric.Name = 'AI-RAN Stages'
  $peers = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $peers.Name = 'Optical Peers'
  $market = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $market.Name = 'Market Reaction'
  $demand = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $demand.Name = 'AI Demand & Capex'
  $sources = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $sources.Name = 'Sources'
  $checks = $workbook.Worksheets.Add($missing, $workbook.Worksheets.Item($workbook.Worksheets.Count), 1, $missing)
  $checks.Name = 'Checks'

  $finInfo = Add-DataTable -Workbook $workbook -Worksheet $nokia -Title 'Table 1: Nokia Segment Financials' -CsvName 'nokia_segment_financials.csv' -TableName 'NokiaSegmentFinancials'
  $trackerInfo = Add-DataTable -Workbook $workbook -Worksheet $tracker -Title 'Table 2: AI-RAN Operator Tracker' -CsvName 'ai_ran_operator_tracker.csv' -TableName 'AIRANOperatorTracker'
  $stageInfo = Add-DataTable -Workbook $workbook -Worksheet $stageRubric -Title 'AI-RAN Stage Rubric' -CsvName 'ai_ran_stage_rubric.csv' -TableName 'AIRANStageRubric'
  $peerInfo = Add-DataTable -Workbook $workbook -Worksheet $peers -Title 'Table 3: Optical Peer Comparison' -CsvName 'optical_peer_comparison.csv' -TableName 'OpticalPeerComparison'
  $marketInfo = Add-DataTable -Workbook $workbook -Worksheet $market -Title 'Table 4: Market Reaction' -CsvName 'market_reaction.csv' -TableName 'MarketReaction'
  $demandInfo = Add-DataTable -Workbook $workbook -Worksheet $demand -Title 'AI Infrastructure Demand and Operator Capex' -CsvName 'ai_infrastructure_demand.csv' -TableName 'AIDemandCapex'
  $sourcesInfo = Add-DataTable -Workbook $workbook -Worksheet $sources -Title 'Sources' -CsvName 'sources.csv' -TableName 'SourcesTable'

  $tracker.Columns.Item(6).NumberFormat = '0'
  $stageColors = @{
    0 = 0xD9EAD3
    1 = 0xDDEBF7
    2 = 0xFFF2CC
    3 = 0xFCE4D6
    4 = 0xE4DFEC
    5 = 0xD9EAD3
    6 = 0xC6E0B4
  }
  for ($row = 4; $row -le (3 + $trackerInfo.Rows.Count); $row++) {
    $code = [int]$tracker.Cells.Item($row, 6).Value2
    if ($stageColors.ContainsKey($code)) {
      $tracker.Cells.Item($row, 6).Interior.Color = $stageColors[$code]
      $tracker.Cells.Item($row, 7).Interior.Color = $stageColors[$code]
    }
  }

  for ($row = 4; $row -le (3 + $sourcesInfo.Rows.Count); $row++) {
    $url = [string]$sources.Cells.Item($row, 3).Value2
    if ($url -match '^https?://') {
      $sources.Hyperlinks.Add($sources.Cells.Item($row, 3), $url, $missing, $missing, $url) | Out-Null
    }
  }

  $hypotheses = Import-Csv -LiteralPath (Join-Path $dataDir 'hypothesis_assessment.csv')
  $latestFin = $finInfo.Rows[-1]
  $eventRows = $marketInfo.Rows
  $nvidiaEvent = $eventRows | Where-Object { $_.source_id -eq 'NOK_NVIDIA_2025' } | Select-Object -First 1
  $eventLabelMap = @{
    NOK_NVIDIA_2025 = 'NVIDIA investment'
    NOK_Q4_2025 = 'Nokia Q4 / guidance'
    NOK_AIRAN_MWC26 = 'MWC26 AI-RAN update'
    CIEN_Q1_2026 = 'Ciena Q1 optical read-through'
    NOK_Q1_2026 = 'Nokia Q1 results'
    COHR_Q3_2026 = 'Coherent Q3 AI/datacom'
  }

  $summary.Cells.Item(1, 1).Value2 = 'Can AI-RAN and AI Optical Networks Re-rate Nokia?'
  $summary.Cells.Item(2, 1).Value2 = 'Evidence from orders, operator capex, and AI infrastructure demand'
  $summary.Range('A1:H1').Merge() | Out-Null
  $summary.Range('A2:H2').Merge() | Out-Null
  $summary.Range('A1').Font.Size = 20
  $summary.Range('A1').Font.Bold = $true
  $summary.Range('A2').Font.Size = 11
  $summary.Range('A2').Font.Color = 0x666666

  $summary.Cells.Item(4, 1).Value2 = 'Bottom line'
  $summary.Cells.Item(5, 1).Value2 = 'Near-term Nokia upside is better evidenced by Optical Networks and AI/cloud order conversion than by AI-RAN revenue. AI-RAN is strategically valuable but still mostly trial/validation-led, with no disclosed large commercial purchase amounts in the tracker.'
  $summary.Range('A4:H4').Merge() | Out-Null
  $summary.Range('A5:H6').Merge() | Out-Null
  $summary.Range('A5').WrapText = $true
  Set-AccentFill -Range $summary.Range('A4:H4') -Color 0x1F4E78

  $kpis = @(
    @('Latest quarter', [string]$latestFin.quarter, 'Nokia Q1 2026 release'),
    @('Optical revenue', ('EUR {0:N0}M' -f [double]$latestFin.optical_revenue_eur_m), 'Table 1'),
    @('Optical growth', ('{0:P1}' -f ([double]$latestFin.optical_growth_cc_portfolio_pct / 100.0)), 'Constant currency / portfolio basis'),
    @('NVIDIA strategic investment', 'USD 1B', 'Equity investment in Nokia; not customer revenue or orders'),
    @('AI & Cloud customer orders', 'EUR 1B', 'Q1 2026 order intake; not revenue, not optical-only, not NVIDIA investment'),
    @('NVIDIA event abnormal return', ('{0:P1}' -f ([double]$nvidiaEvent.abnormal_return_pct / 100.0)), 'NOK less Nasdaq'),
    @('Disclosed AI-RAN deal values', '0', 'All public tracker amounts are not disclosed')
  )
  $summary.Cells.Item(8, 1).Value2 = 'Key Evidence'
  Set-AccentFill -Range $summary.Range('A8:C8') -Color 0x5B9BD5
  Set-RangeValues -Worksheet $summary -StartRow 9 -StartCol 1 -Rows $kpis | Out-Null
  $kpiEndRow = 8 + $kpis.Count
  $summary.Range("A9:C$kpiEndRow").Borders.LineStyle = 1
  $summary.Range("A9:A$kpiEndRow").Font.Bold = $true
  $summary.Range("B9:B$kpiEndRow").Font.Size = 12
  $summary.Range("C9:C$kpiEndRow").WrapText = $true

  $summary.Cells.Item(16, 1).Value2 = 'Hypothesis Read-through'
  Set-AccentFill -Range $summary.Range('A16:D16') -Color 0x70AD47
  $hypRows = New-Object System.Collections.Generic.List[object[]]
  $hypRows.Add([object[]]@('Hypothesis', 'Status', 'Evidence', 'Watch item'))
  foreach ($h in $hypotheses) {
    $hypRows.Add([object[]]@($h.hypothesis, $h.status, $h.evidence, $h.watch_item))
  }
  Set-RangeValues -Worksheet $summary -StartRow 17 -StartCol 1 -Rows $hypRows.ToArray() | Out-Null
  $summary.Range('A17:D17').Font.Bold = $true
  $summary.Range('A17:D21').Borders.LineStyle = 1
  $summary.Range('C18:D21').WrapText = $true
  $summary.Columns.Item(1).ColumnWidth = 18
  $summary.Columns.Item(2).ColumnWidth = 22
  $summary.Columns.Item(3).ColumnWidth = 58
  $summary.Columns.Item(4).ColumnWidth = 48
  $summary.Columns.Item(5).ColumnWidth = 13
  $summary.Rows.Item('18:21').RowHeight = 54

  $eventKeyRows = New-Object System.Collections.Generic.List[object[]]
  $eventKeyRows.Add([object[]]@('Date', 'Event', 'NOK Return', 'Nasdaq Return', 'Abnormal Return'))
  foreach ($eventRow in $eventRows) {
    $label = $eventLabelMap[$eventRow.source_id]
    if ([string]::IsNullOrWhiteSpace($label)) { $label = $eventRow.event }
    $eventKeyRows.Add([object[]]@(
      [string]$eventRow.date,
      $label,
      ([double]$eventRow.NOK_return_pct / 100.0),
      ([double]$eventRow.Nasdaq_return_pct / 100.0),
      ([double]$eventRow.abnormal_return_pct / 100.0)
    ))
  }
  $summary.Cells.Item(23, 1).Value2 = 'Event Reaction Key'
  Set-AccentFill -Range $summary.Range('A23:E23') -Color 0x8064A2
  Set-RangeValues -Worksheet $summary -StartRow 24 -StartCol 1 -Rows $eventKeyRows.ToArray() | Out-Null
  $summary.Range('A24:E24').Font.Bold = $true
  $summary.Range('A24:E30').Borders.LineStyle = 1
  $summary.Range('C25:E30').NumberFormat = '0.0%'
  $summary.Range('B25:B30').WrapText = $true
  $summary.Rows.Item('25:30').RowHeight = 30

  $stageSummaryRows = New-Object System.Collections.Generic.List[object[]]
  $stageSummaryRows.Add([object[]]@('Stage Code', 'Stage', 'Project Count', 'Read-through'))
  foreach ($stageRow in $stageInfo.Rows) {
    $code = [int]$stageRow.stage_code
    $count = @($trackerInfo.Rows | Where-Object { [int]$_.stage_code -eq $code }).Count
    $readThrough = if ($code -lt 3) {
      'Pre-procurement'
    } elseif ($code -lt 5) {
      'Procurement/award evidence'
    } else {
      'Scaled monetization evidence'
    }
    $stageSummaryRows.Add([object[]]@($code, $stageRow.stage, $count, $readThrough))
  }
  $summary.Cells.Item(32, 1).Value2 = 'AI-RAN Stage Distribution'
  Set-AccentFill -Range $summary.Range('A32:D32') -Color 0x70AD47
  Set-RangeValues -Worksheet $summary -StartRow 33 -StartCol 1 -Rows $stageSummaryRows.ToArray() | Out-Null
  $summary.Range('A33:D33').Font.Bold = $true
  $summary.Range('A33:D40').Borders.LineStyle = 1
  $summary.Range('A34:A40').NumberFormat = '0'
  $summary.Range('C34:C40').NumberFormat = '0'
  $summary.Range('B34:D40').WrapText = $true

  $chartLeft = $summary.Range('F8').Left
  $chart1 = $summary.ChartObjects().Add($chartLeft, 130, 460, 220)
  $chart1.Chart.ChartType = 51
  $series = $chart1.Chart.SeriesCollection().NewSeries()
  $series.Name = 'Optical revenue EURm'
  $series.XValues = $nokia.Range('A4:A8')
  $series.Values = $nokia.Range('D4:D8')
  $chart1.Chart.HasTitle = $true
  $chart1.Chart.ChartTitle.Text = 'Nokia Optical Revenue'
  $chart1.Chart.Axes(2).TickLabels.NumberFormat = '#,##0'

  $opticalNote = $summary.Shapes.AddTextbox(1, $chartLeft, 355, 460, 58)
  $opticalNote.TextFrame.Characters().Text = 'Note: Q1 2026 is below Q4 2025 sequentially, but Q4 is typically back-end loaded. Nokia disclosed +20% YoY Optical growth on a constant-currency/portfolio basis, supported by strong order intake and book-to-bill well above one.'
  $opticalNote.TextFrame.Characters().Font.Size = 8
  $opticalNote.Fill.ForeColor.RGB = 0xF2F2F2
  $opticalNote.Line.Visible = 0

  $chart2 = $summary.ChartObjects().Add($chartLeft, 430, 460, 230)
  $chart2.Chart.ChartType = 65
  $series2 = $chart2.Chart.SeriesCollection().NewSeries()
  $series2.Name = 'NOK abnormal return'
  $series2.XValues = $summary.Range('A25:A30')
  $series2.Values = $summary.Range('E25:E30')
  $chart2.Chart.HasTitle = $true
  $chart2.Chart.ChartTitle.Text = 'Event-Day Abnormal Return (NOK less Nasdaq)'
  $chart2.Chart.Axes(2).TickLabels.NumberFormat = '0.0%'

  $nokiaChart = $nokia.ChartObjects().Add(520, 55, 420, 230)
  $nokiaChart.Chart.ChartType = 51
  $series3 = $nokiaChart.Chart.SeriesCollection().NewSeries()
  $series3.Name = 'Optical revenue EURm'
  $series3.XValues = $nokia.Range('A4:A8')
  $series3.Values = $nokia.Range('D4:D8')
  $nokiaChart.Chart.HasTitle = $true
  $nokiaChart.Chart.ChartTitle.Text = 'Optical Networks Revenue'
  $nokia.Cells.Item(11, 1).Value2 = 'Interpretation note'
  $nokia.Cells.Item(12, 1).Value2 = 'Q1 2026 Optical revenue is sequentially below Q4 2025, which is a seasonally strong quarter. The cleaner momentum measure is Nokia-reported +20% YoY growth on a constant-currency/portfolio basis, plus order-intake/book-to-bill commentary.'
  $nokia.Range('A11:I11').Merge() | Out-Null
  $nokia.Range('A12:I13').Merge() | Out-Null
  Set-AccentFill -Range $nokia.Range('A11:I11') -Color 0x1F4E78
  $nokia.Range('A12').WrapText = $true

  $marketChart = $market.ChartObjects().Add(810, 55, 470, 260)
  $marketChart.Chart.ChartType = 57
  $series4 = $marketChart.Chart.SeriesCollection().NewSeries()
  $series4.Name = 'NOK abnormal return'
  $series4.XValues = $market.Range('B4:B9')
  $series4.Values = $market.Range('P4:P9')
  $marketChart.Chart.HasTitle = $true
  $marketChart.Chart.ChartTitle.Text = 'Market Reaction: NOK vs Nasdaq'
  $marketChart.Chart.Axes(2).TickLabels.NumberFormat = '0.0%'

  $checks.Cells.Item(1, 1).Value2 = 'Workbook Checks'
  $checks.Cells.Item(1, 1).Font.Size = 15
  $checks.Cells.Item(1, 1).Font.Bold = $true
  $checkRows = @(
    @('Check', 'Expected', 'Formula result'),
    @('Latest optical revenue ties to Q1 2026 source', 821, "=IF('Nokia Financials'!D8=821,""OK"",""CHECK"")"),
    @('NVIDIA event abnormal return is above 20%', '>20%', "=IF('Market Reaction'!P4>20%,""OK"",""CHECK"")"),
    @('AI-RAN commercial amounts are undisclosed', 0, '=IF(COUNTIF(''AI-RAN Tracker''!I4:I16,"Not disclosed")=13,"OK","CHECK")'),
    @('AI-RAN stage rubric populated', 7, '=IF(COUNTA(''AI-RAN Stages''!A4:A10)=7,"OK","CHECK")'),
    @('AI-RAN scaled rollout/revenue entries', 0, '=IF(COUNTIF(''AI-RAN Tracker''!F4:F16,">=5")=0,"OK","CHECK")'),
    @('Hypothesis count', 4, '=IF(COUNTA(Summary!A18:A21)=4,"OK","CHECK")'),
    @('Source rows populated', $sourcesInfo.Rows.Count, '=IF(COUNTA(Sources!A4:A23)=20,"OK","CHECK")')
  )
  Set-RangeValues -Worksheet $checks -StartRow 3 -StartCol 1 -Rows $checkRows | Out-Null
  $checks.Range('A3:C3').Font.Bold = $true
  $checks.Range('A3:C10').Borders.LineStyle = 1
  $checks.Columns.AutoFit() | Out-Null

  foreach ($ws in @($summary, $nokia, $tracker, $stageRubric, $peers, $market, $demand, $sources, $checks)) {
    $ws.PageSetup.Orientation = 2
    $ws.PageSetup.Zoom = $false
    $ws.PageSetup.FitToPagesWide = 1
    $ws.PageSetup.FitToPagesTall = $false
  }

  $summary.Activate()
  $workbook.SaveAs($outputPath, 51)
  $workbook.Close($true)
  $excel.Quit()

  Write-Output $outputPath
} finally {
  if ($workbook) {
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null } catch {}
  }
  if ($excel) {
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
