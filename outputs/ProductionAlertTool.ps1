param(
  [string[]]$InputPath,
  [string]$OutputDir = ".\analysis-output"
)

$ErrorActionPreference = "Stop"

function Ensure-Dir($path) {
  if (-not (Test-Path -LiteralPath $path)) {
    New-Item -ItemType Directory -Force -Path $path | Out-Null
  }
}

function To-Text($value) {
  if ($null -eq $value) { return "" }
  return (($value.ToString()) -replace "`r|`n", " ").Trim()
}

function To-Number($value) {
  if ($null -eq $value) { return $null }
  $text = (To-Text $value) -replace ",", ""
  if ($text -eq "" -or $text -match "#") { return $null }
  $num = 0.0
  if ([double]::TryParse($text, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$num)) {
    return $num
  }
  return $null
}

function Excel-Date($serial) {
  $num = To-Number $serial
  if ($null -eq $num) { return "" }
  return ([datetime]"1899-12-30").AddDays([int]$num).ToString("yyyy-MM-dd")
}

function Column-Number($ref) {
  $letters = ([regex]::Match($ref, "^[A-Z]+")).Value
  $n = 0
  foreach ($ch in $letters.ToCharArray()) {
    $n = $n * 26 + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $n
}

function Max-Row-From-Dimension($dimension) {
  $matches = [regex]::Matches($dimension, "\d+")
  if ($matches.Count -eq 0) { return 1000 }
  return ($matches | ForEach-Object { [int]$_.Value } | Measure-Object -Maximum).Maximum
}

function Read-ZipXml($zip, $name) {
  $entry = $zip.GetEntry($name)
  if (-not $entry) { return $null }
  $stream = $entry.Open()
  try {
    $reader = New-Object System.IO.StreamReader($stream)
    try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
  } finally {
    $stream.Dispose()
  }
}

function Cell-Value($cell, $shared) {
  $type = $cell.GetAttribute("t")
  $vNode = $cell.GetElementsByTagName("v") | Select-Object -First 1
  $v = if ($vNode) { [string]$vNode.InnerText } else { "" }
  if ($type -eq "s") { return $shared[[int]$v] }
  if ($type -eq "inlineStr") {
    return (($cell.GetElementsByTagName("t") | ForEach-Object { $_.InnerText }) -join "")
  }
  return $v
}

function Read-Xlsx($path) {
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
  try {
    $shared = @()
    $sst = Read-ZipXml $zip "xl/sharedStrings.xml"
    if ($sst) {
      foreach ($si in $sst.GetElementsByTagName("si")) {
        $shared += (($si.GetElementsByTagName("t") | ForEach-Object { $_.InnerText }) -join "")
      }
    }

    $wb = Read-ZipXml $zip "xl/workbook.xml"
    $rels = Read-ZipXml $zip "xl/_rels/workbook.xml.rels"
    $relMap = @{}
    foreach ($rel in $rels.GetElementsByTagName("Relationship")) {
      $relMap[$rel.GetAttribute("Id")] = "xl/" + $rel.GetAttribute("Target").TrimStart("/")
    }

    $sheets = @()
    foreach ($sheet in $wb.GetElementsByTagName("sheet")) {
      $rid = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
      $target = $relMap[$rid]
      $ws = Read-ZipXml $zip $target
      $cells = @{}
      foreach ($c in $ws.GetElementsByTagName("c")) {
        $cells[$c.GetAttribute("r")] = Cell-Value $c $shared
      }
      $sheets += [pscustomobject]@{
        Name = $sheet.GetAttribute("name")
        Dimension = $ws.worksheet.dimension.ref
        MaxRow = Max-Row-From-Dimension $ws.worksheet.dimension.ref
        Cells = $cells
      }
    }
    return $sheets
  } finally {
    $zip.Dispose()
  }
}

function Add-Alert($alerts, $priority, $type, $file, $sheet, $date, $line, $operation, $employee, $actual, $target, $rate, $reason, $action) {
  $alerts.Add([pscustomobject]@{
    priority = $priority
    issue_type = $type
    source_file = [IO.Path]::GetFileName($file)
    sheet_name = $sheet
    report_date = $date
    line_or_product = $line
    operation_name = $operation
    employee_name = $employee
    actual = $actual
    target = $target
    achievement_rate = if ($null -ne $rate) { [math]::Round([double]$rate, 4) } else { $null }
    reason = $reason
    recommended_action = $action
  }) | Out-Null
}

function Parse-SewingSheet($file, $sheet, $rows, $groups, $alerts) {
  $c = $sheet.Cells
  $lineName = To-Text $c["C1"]
  $reportDate = Excel-Date $c["F1"]
  if ($lineName -eq "") { $lineName = To-Text $c["A1"] }

  $currentNo = ""
  $currentOp = ""
  $max = [math]::Min($sheet.MaxRow, 1000)

  for ($r = 3; $r -le $max; $r++) {
    $noRaw = To-Text $c[("A" + $r)]
    $opRaw = To-Text $c[("B" + $r)]
    if ($noRaw -match "^\d+$") {
      $currentNo = $noRaw
      $currentOp = $opRaw
      $note = ""
    } elseif ($noRaw -eq "*") {
      $note = $opRaw
    } else {
      $note = if ($opRaw -ne "") { $opRaw } else { "" }
    }

    $name = To-Text $c[("U" + $r)]
    $target = To-Number $c[("N" + $r)]
    $actual = To-Number $c[("O" + $r)]
    if ($name -ne "" -and $null -ne $target -and $null -ne $actual -and $currentOp -ne "") {
      $rate = if ($target -gt 0) { $actual / $target } else { $null }
      $record = [pscustomobject]@{
        department = "sewing"
        source_file = [IO.Path]::GetFileName($file)
        sheet_name = $sheet.Name
        report_date = $reportDate
        line_or_product = $lineName
        product_daily_target = $null
        source_row = $r
        operation_no = $currentNo
        operation_name = $currentOp
        row_note = $note
        employee_id = To-Text $c[("T" + $r)]
        employee_name = $name
        employment_type = ""
        attendance = To-Text $c[("V" + $r)]
        target_day = $target
        actual_day = $actual
        group_total = To-Number $c[("P" + $r)]
        achievement_rate = if ($null -ne $rate) { [math]::Round($rate, 4) } else { $null }
        note = $note
        hour_0708 = To-Number $c[("D" + $r)]
        hour_0810 = To-Number $c[("E" + $r)]
        hour_1012 = To-Number $c[("F" + $r)]
        hour_1315 = To-Number $c[("I" + $r)]
        hour_1517 = To-Number $c[("K" + $r)]
        hour_0809 = To-Number $c[("E" + $r)]
        hour_0910 = To-Number $c[("F" + $r)]
        hour_1011 = To-Number $c[("G" + $r)]
        hour_1112 = To-Number $c[("H" + $r)]
        hour_1314 = To-Number $c[("I" + $r)]
        hour_1415 = To-Number $c[("J" + $r)]
        hour_1516 = To-Number $c[("K" + $r)]
        hour_1617 = To-Number $c[("L" + $r)]
        hour_1718 = To-Number $c[("M" + $r)]
      }
      $rows.Add($record) | Out-Null

      if ($target -gt 0 -and $actual -eq 0) {
        Add-Alert $alerts "P1" "staff" $file $sheet.Name $reportDate $lineName $currentOp $name $actual $target $rate "有每日目標但整日產量為 0" "立即確認是否缺勤、調站、漏登、等待物料或該列不應列入目標。"
      } elseif ($rate -ne $null -and $rate -lt 0.7) {
        Add-Alert $alerts "P1" "staff" $file $sheet.Name $reportDate $lineName $currentOp $name $actual $target $rate "個人產能低於目標 70%" "到該工序確認人員熟練度、機台/工具、前工序供料與是否需要支援。"
      } elseif ($rate -ne $null -and $rate -lt 0.85) {
        Add-Alert $alerts "P2" "staff" $file $sheet.Name $reportDate $lineName $currentOp $name $actual $target $rate "個人產能低於目標 85%" "列入巡查，確認是否短暫等待、換線、品質返工或登記延遲。"
      }

      if ((To-Text $c[("V" + $r)]) -match "^[Aa]" -and $actual -gt 0) {
        Add-Alert $alerts "P2" "data_quality" $file $sheet.Name $reportDate $lineName $currentOp $name $actual $target $rate "出勤欄為 A，但仍有產量" "確認是否代班、出勤填錯、產量補登或使用了錯誤人員列。"
      }
    }
  }
}

function Parse-PackingSheet($file, $sheet, $rows, $groups, $alerts) {
  $c = $sheet.Cells
  $title = To-Text $c["A1"]
  $product = $title -replace "^包裝部＿", ""
  $isTop = ((To-Text $c["C2"]) -match "07:00")

  if ($isTop) {
    $reportDate = Excel-Date $c["J1"]
    $targetCol = "H"; $actualCol = "I"; $groupTotalCol = "J"; $rateCol = "K"; $idCol = "L"; $nameCol = "M"; $noteCol = "N"; $typeCol = "O"; $attCol = $null
    $hourCols = @("C", "D", "E", "F", "G")
  } else {
    $reportDate = Excel-Date $c["H1"]
    $targetCol = "I"; $actualCol = "J"; $groupTotalCol = "K"; $rateCol = "L"; $idCol = "M"; $nameCol = "N"; $noteCol = "O"; $typeCol = "P"; $attCol = if ($c.ContainsKey("Q2")) { "Q" } else { "R" }
    $hourCols = @("D", "E", "F", "G", "H")
  }

  $dailyTarget = To-Number ([regex]::Match((To-Text $c["M1"]), "[\d,]+").Value)
  $sheetDateHint = [regex]::Match($sheet.Name, "\d{3,4}$").Value
  if ($sheetDateHint -ne "" -and $reportDate -ne "") {
    $dayHint = $sheetDateHint.Substring($sheetDateHint.Length - 2)
    if (-not $reportDate.EndsWith("-$dayHint")) {
      Add-Alert $alerts "P2" "data_quality" $file $sheet.Name $reportDate $product "" "" "" "" "" "Sheet 名稱日期與表內日期可能不一致" "先確認這份表實際日期，避免主管用錯日期追查。"
    }
  }

  $currentOp = ""
  $currentOpIndex = 0
  $currentGroupTotal = $null
  $max = [math]::Min($sheet.MaxRow, 1200)

  for ($r = 3; $r -le $max; $r++) {
    $opRaw = To-Text $c[("B" + $r)]
    if ($opRaw -ne "") {
      $currentOp = $opRaw
      $currentOpIndex++
      $currentGroupTotal = $null
    }

    $groupTotalCandidate = To-Number $c[($groupTotalCol + $r)]
    if ($null -ne $groupTotalCandidate) { $currentGroupTotal = $groupTotalCandidate }

    $name = To-Text $c[($nameCol + $r)]
    $target = To-Number $c[($targetCol + $r)]
    $actual = To-Number $c[($actualCol + $r)]
    if ($name -ne "" -and $null -ne $target -and $null -ne $actual -and $currentOp -ne "") {
      $hours = @()
      foreach ($col in $hourCols) { $hours += (To-Number $c[($col + $r)]) }
      $rate = if ($target -gt 0) { $actual / $target } else { $null }
      $employment = To-Text $c[($typeCol + $r)]
      $note = To-Text $c[($noteCol + $r)]

      $rows.Add([pscustomobject]@{
        department = "packing"
        source_file = [IO.Path]::GetFileName($file)
        sheet_name = $sheet.Name
        report_date = $reportDate
        line_or_product = $product
        product_daily_target = $dailyTarget
        source_row = $r
        operation_no = $currentOpIndex
        operation_name = $currentOp
        row_note = ""
        employee_id = To-Text $c[($idCol + $r)]
        employee_name = $name
        employment_type = $employment
        attendance = if ($attCol) { To-Text $c[($attCol + $r)] } else { "" }
        target_day = $target
        actual_day = $actual
        group_total = $currentGroupTotal
        achievement_rate = if ($null -ne $rate) { [math]::Round($rate, 4) } else { $null }
        note = $note
        hour_0708 = $hours[0]
        hour_0810 = $hours[1]
        hour_1012 = $hours[2]
        hour_1315 = $hours[3]
        hour_1517 = $hours[4]
        hour_0809 = $null
        hour_0910 = $null
        hour_1011 = $null
        hour_1112 = $null
        hour_1314 = $null
        hour_1415 = $null
        hour_1516 = $null
        hour_1617 = $null
        hour_1718 = $null
      }) | Out-Null

      $isNew = $employment -match "new"
      if ($target -gt 0 -and $actual -eq 0) {
        $action = if ($isNew) { "新人整日無產出，請立即確認是否還在訓練、站位錯誤、未分配工作或漏登。" } else { "確認是否缺勤、等待包材、前工序未供應、停線或漏登。" }
        Add-Alert $alerts "P1" "staff" $file $sheet.Name $reportDate $product $currentOp $name $actual $target $rate "有每日目標但整日產量為 0" $action
      } elseif ($rate -ne $null -and $rate -lt 0.7) {
        $action = if ($isNew) { "新人產能低於 70%，建議安排帶教、調整站位，避免放在瓶頸工序。" } else { "確認工具/包材/前工序供應，必要時調派熟手支援。" }
        Add-Alert $alerts "P1" "staff" $file $sheet.Name $reportDate $product $currentOp $name $actual $target $rate "個人產能低於目標 70%" $action
      } elseif ($rate -ne $null -and $rate -lt 0.9) {
        Add-Alert $alerts "P2" "staff" $file $sheet.Name $reportDate $product $currentOp $name $actual $target $rate "個人產能低於目標 90%" "列入巡查，確認是否新人、分工不均、包材等待或登記延遲。"
      }
    }
  }
}

function Build-Summaries($allRows, $groups, $alerts) {
  $allRows |
    Group-Object department, source_file, sheet_name, report_date, line_or_product, operation_no, operation_name |
    ForEach-Object {
      $g = $_.Group
      $targetSum = ($g | Measure-Object target_day -Sum).Sum
      $actualSum = ($g | Measure-Object actual_day -Sum).Sum
      $groupTotal = ($g | Select-Object -ExpandProperty group_total | Where-Object { $_ -ne $null } | Select-Object -Last 1)
      $rate = if ($targetSum -gt 0) { $actualSum / $targetSum } else { $null }
      $productTarget = if ($g[0].department -eq "packing") { To-Number $g[0].product_daily_target } else { $null }
      $operationVsProduct = if ($g[0].department -eq "packing" -and $productTarget -gt 0 -and $null -ne $groupTotal) { $groupTotal / $productTarget } else { $null }
      $summary = [pscustomobject]@{
        department = $g[0].department
        source_file = $g[0].source_file
        sheet_name = $g[0].sheet_name
        report_date = $g[0].report_date
        line_or_product = $g[0].line_or_product
        operation_no = $g[0].operation_no
        operation_name = $g[0].operation_name
        workers = $g.Count
        product_daily_target = $productTarget
        target_sum = $targetSum
        actual_sum = $actualSum
        reported_group_total = $groupTotal
        operation_vs_product_target = if ($null -ne $operationVsProduct) { [math]::Round($operationVsProduct, 4) } else { $null }
        worker_target_rate = if ($null -ne $rate) { [math]::Round($rate, 4) } else { $null }
        low_staff_count = @($g | Where-Object { $_.achievement_rate -ne "" -and [double]$_.achievement_rate -lt 0.9 }).Count
        zero_output_staff_count = @($g | Where-Object { [double]$_.actual_day -eq 0 -and [double]$_.target_day -gt 0 }).Count
        new_staff_count = @($g | Where-Object { $_.employment_type -match "new" }).Count
      }
      $groups.Add($summary) | Out-Null

      if ($g[0].department -eq "sewing") {
        if ($rate -ne $null -and $rate -lt 0.7) {
          Add-Alert $alerts "P1" "operation" $g[0].source_file $g[0].sheet_name $g[0].report_date $g[0].line_or_product $g[0].operation_name "" $actualSum $targetSum $rate "製程群組低於目標 70%" "優先巡查此製程：確認人員、機台、前段供料、品質返工與是否需要調派支援。"
        } elseif ($rate -ne $null -and $rate -lt 0.85) {
          Add-Alert $alerts "P2" "operation" $g[0].source_file $g[0].sheet_name $g[0].report_date $g[0].line_or_product $g[0].operation_name "" $actualSum $targetSum $rate "製程群組低於目標 85%" "列入巡查，確認落後是否持續擴大。"
        }
      }
    }
}

function Add-PackingOperationAlerts($allRows, $alerts) {
  $allRows |
    Where-Object { $_.department -eq "packing" } |
    Group-Object source_file, sheet_name, report_date, line_or_product, operation_no, operation_name |
    ForEach-Object {
      $g = $_.Group
      $dailyTarget = Get-ProductTargetFromRows $g
      $reported = ($g | Select-Object -ExpandProperty group_total | Where-Object { $_ -ne $null } | Select-Object -Last 1)
      if ($null -eq $dailyTarget -or $null -eq $reported -or $dailyTarget -le 0) { return }
      $rate = $reported / $dailyTarget
      $lowStaff = @($g | Where-Object { $_.achievement_rate -ne "" -and [double]$_.achievement_rate -lt 0.9 }).Count
      if ($rate -lt 0.85) {
        $action = if ($lowStaff -gt 0) { "先找該工序低產能人員與組長確認，檢查新人、包材等待、分工不均或前工序供應。" } else { "確認前後工序銜接、包材/箱標/吊牌供應、是否有等待或統計口徑問題。" }
        Add-Alert $alerts "P1" "operation" $g[0].source_file $g[0].sheet_name $g[0].report_date $g[0].line_or_product $g[0].operation_name "" $reported $dailyTarget $rate "工序總量低於產品線目標 85%，可能拖住出貨" $action
      } elseif ($rate -lt 1) {
        Add-Alert $alerts "P2" "operation" $g[0].source_file $g[0].sheet_name $g[0].report_date $g[0].line_or_product $g[0].operation_name "" $reported $dailyTarget $rate "工序總量未達產品線日目標" "確認是否會影響出貨節奏，必要時調整人力或補料。"
      }
    }
}

function Get-ProductTargetFromRows($rows) {
  foreach ($r in $rows) {
    if ($r.PSObject.Properties.Name -contains "product_daily_target") { return [double]$r.product_daily_target }
  }
  return $null
}

function Html-Escape($value) {
  return [System.Net.WebUtility]::HtmlEncode((To-Text $value))
}

function Percent-Text($value) {
  $num = To-Number $value
  if ($null -eq $num) { return "-" }
  return ("{0:P1}" -f $num)
}

function Friendly-LineName($value) {
  $text = To-Text $value
  if ($text -match "上衣") { return "上衣包裝線" }
  if ($text -match "褲子|Pants") { return "褲子包裝線" }
  if ($text -match "A-LINE") { return "A 線" }
  return $text
}

function Friendly-OperationName($value) {
  $text = To-Text $value
  if ($text -eq "") { return "資料欄位確認" }

  if ($text -match "打吊牌|HANG TAG") { return "打吊牌" }
  if ($text -match "Bundle Girl") { return "分包 / 配包" }
  if ($text -match "折疊|FOLDING") { return "折疊" }
  if ($text -match "貼尺貼|SIZE STICKER|STICKERS") { return "貼尺貼" }
  if ($text -match "配色|ASSORTMENT") { return "配色" }
  if ($text -match "入箱|BOX") { return "入箱" }
  if ($text -match "腰卡|JOKER TAG") { return "腰卡" }
  if ($text -match "腰繩|DREW CORD|DRAW CORD") { return "腰繩綁結" }
  if ($text -match "Button holes") { return "開鈕孔" }
  if ($text -match "Overlock pockets") { return "拷克口袋" }
  if ($text -match "Plain Final Pocket Attachment") { return "口袋貼合" }
  if ($text -match "Ironing Lining") { return "燙襯" }
  if ($text -match "Ironing Pockets") { return "燙口袋" }
  if ($text -match "Plain waistband") { return "平車腰頭" }
  if ($text -match "Plain Tacking waistband|Plain tacking waist band") { return "平車固定腰頭" }
  if ($text -match "Plain Cuffs") { return "平車褲口鬆緊" }
  if ($text -match "Coverseam waistband") { return "腰頭冚車" }
  if ($text -match "Canseyer waistband") { return "腰頭包邊" }
  if ($text -match "Part time tearing") { return "兼職拆線 / 撕線" }
  if ($text -match "Pocket positioning") { return "口袋定位" }
  if ($text -match "Shaping Pockets") { return "口袋整形" }
  if ($text -match "Overlock front Rise") { return "拷克前浪" }
  if ($text -match "Sampo Top Stitch Back &Front") { return "前後片裝飾線" }
  if ($text -match "Plain pockets back & front") { return "前後口袋平車" }
  if ($text -match "Overlock side seam") { return "拷克側骨" }
  if ($text -match "Sampo Top Stitch") { return "裝飾線" }
  if ($text -match "Overlock inseam") { return "拷克內骨" }
  if ($text -match "Waistband Marking") { return "腰頭畫位" }
  if ($text -match "Supportive instructor Marking") { return "支援畫位" }
  if ($text -match "Overlock waist band") { return "拷克腰頭" }
  if ($text -match "Over Lock Cuffs") { return "拷克褲口" }
  if ($text -match "Plain Lable") { return "車標籤" }
  if ($text -match "Part time drawcord") { return "兼職穿繩" }
  if ($text -match "Bartack") { return "打棗" }

  if ($text -match "[\u4e00-\u9fff]") {
    $match = [regex]::Match($text, "[\u4e00-\u9fff]+")
    if ($match.Success) { return $match.Value }
  }
  return $text
}

function Issue-TypeLabel($value) {
  switch (To-Text $value) {
    "staff" { return "人員產能" }
    "operation" { return "工序/產線" }
    "data_quality" { return "資料需確認" }
    default { return "其他問題" }
  }
}

function Alert-Evaluation($alert) {
  $rate = To-Number $alert.achievement_rate
  $issueType = To-Text $alert.issue_type
  if ($issueType -eq "data_quality") {
    return "資料可能有矛盾，先確認報表是否填錯，避免用錯資料判斷現場。"
  }
  if ($null -ne $rate -and $rate -eq 0) {
    return "非常急迫：有目標但沒有產出，可能是缺勤、調站、漏登或現場停住。"
  }
  if ($issueType -eq "operation") {
    if ($null -ne $rate -and $rate -lt 0.7) { return "此工序嚴重落後，可能已經拖慢整條產線，需要優先到現場確認。" }
    if ($null -ne $rate -and $rate -lt 0.85) { return "此工序明顯落後，可能會影響後段或出貨節奏。" }
    return "此工序未達標，建議巡線時確認是否持續落後。"
  }
  if ($issueType -eq "staff") {
    if ($null -ne $rate -and $rate -lt 0.7) { return "此人員產能明顯不足，請確認是否新人、操作不熟、缺料或等待前工序。" }
    return "此人員產能偏低，巡線時請確認是否短暫異常或需要支援。"
  }
  return "系統偵測到異常，建議主管現場確認。"
}

function Alert-CardHtml($alert, $index) {
  $priority = To-Text $alert.priority
  $priorityClass = if ($priority -eq "P1") { "p1" } else { "p2" }
  $priorityLabel = if ($priority -eq "P1") { "急迫" } else { "觀察" }
  $lineFriendly = Html-Escape (Friendly-LineName $alert.line_or_product)
  $lineOriginal = Html-Escape $alert.line_or_product
  $opFriendly = Html-Escape (Friendly-OperationName $alert.operation_name)
  $opOriginal = Html-Escape $alert.operation_name
  $employee = if ((To-Text $alert.employee_name) -ne "") { Html-Escape $alert.employee_name } else { "整個工序" }
  $targetText = if ((To-Text $alert.actual) -ne "" -or (To-Text $alert.target) -ne "") { "$(Html-Escape $alert.actual) / $(Html-Escape $alert.target)" } else { "-" }
  $rateText = Percent-Text $alert.achievement_rate
  $reason = Html-Escape $alert.reason
  $evaluation = Html-Escape (Alert-Evaluation $alert)
  $action = Html-Escape $alert.recommended_action
  $typeLabel = Html-Escape (Issue-TypeLabel $alert.issue_type)
  $date = Html-Escape $alert.report_date
  $showLineOriginal = if ($lineOriginal -ne $lineFriendly -and $lineOriginal -ne "") { "<div class='small-text'>原始名稱：$lineOriginal</div>" } else { "" }
  $showOpChinese = if ($opOriginal -ne $opFriendly -and $opFriendly -ne "") { "<div class='small-text'>中文說明：$opFriendly</div>" } else { "" }

  return @"
<article class="alert-card $priorityClass">
  <div class="alert-rank">$index</div>
  <div class="alert-body">
    <div class="alert-top">
      <span class="badge $priorityClass">$priorityLabel</span>
      <span class="type-chip">$typeLabel</span>
      <span class="date-chip">$date</span>
    </div>
    <div class="alert-title">$lineFriendly ｜ $opOriginal</div>
    $showLineOriginal
    $showOpChinese
    <div class="target-line">對象：<strong>$employee</strong></div>
    <div class="numbers">
      <div><span>實際 / 目標</span><strong>$targetText</strong></div>
      <div><span>達成率</span><strong>$rateText</strong></div>
    </div>
    <div class="judge"><strong>系統判斷：</strong>$evaluation</div>
    <div class="reason"><strong>判斷依據：</strong>$reason</div>
    <div class="action"><strong>主管先做：</strong>$action</div>
  </div>
</article>
"@
}

function Condition-Class($value) {
  $num = To-Number $value
  if ($null -eq $num) { return "neutral" }
  if ($num -lt 0.6) { return "danger" }
  if ($num -lt 0.8) { return "watch" }
  return "normal"
}

function Condition-Label($value) {
  $num = To-Number $value
  if ($null -eq $num) { return "" }
  if ($num -lt 0.6) { return "注意" }
  if ($num -lt 0.8) { return "觀察" }
  return ""
}

function Compact-AlertHtml($alert) {
  $priority = To-Text $alert.priority
  $priorityClass = if ($priority -eq "P1") { "p1" } else { "p2" }
  $priorityLabel = if ($priority -eq "P1") { "急迫" } else { "觀察" }
  $isOperationIssue = (To-Text $alert.issue_type) -eq "operation"
  $employee = if ($isOperationIssue) { "工序/產線 表現" } elseif ((To-Text $alert.employee_name) -ne "") { Html-Escape $alert.employee_name } else { "整個工序" }
  $typeLabel = Html-Escape (Issue-TypeLabel $alert.issue_type)
  $score = if ((To-Text $alert.actual) -ne "" -or (To-Text $alert.target) -ne "") { "$(Html-Escape $alert.actual) / $(Html-Escape $alert.target)" } else { "-" }
  $rate = Percent-Text $alert.achievement_rate
  $conditionClass = Condition-Class $alert.achievement_rate
  $conditionLabel = Condition-Label $alert.achievement_rate
  $conditionHtml = if ($conditionLabel -ne "") { "<span class='condition $conditionClass'>$conditionLabel</span>" } else { "" }
  $reason = Html-Escape $alert.reason
  $action = Html-Escape $alert.recommended_action
  $titleLine = if ($isOperationIssue) { $employee } else { "$employee <span>$typeLabel</span>" }
  return @"
<div class="compact-alert $priorityClass">
  <div class="compact-badge $priorityClass">$priorityLabel</div>
  <div class="compact-main">
    <div class="compact-title">$titleLine</div>
    <div class="compact-text"><strong>說明：</strong>$reason</div>
    <div class="compact-action"><strong>建議：</strong>$action</div>
  </div>
  <div class="compact-score"><div class="score-label">實際產量 / 預估產量</div><strong>$score</strong><span class="rate-value $conditionClass">$rate</span>$conditionHtml</div>
</div>
"@
}

function Operation-Evaluation($alertsForOperation) {
  $p1Count = @($alertsForOperation | Where-Object { $_.priority -eq "P1" }).Count
  $staffCount = @($alertsForOperation | Where-Object { $_.issue_type -eq "staff" }).Count
  $operationCount = @($alertsForOperation | Where-Object { $_.issue_type -eq "operation" }).Count
  $zeroCount = @($alertsForOperation | Where-Object { (To-Text $_.reason) -match "0|沒有產出" }).Count
  $worst = $alertsForOperation | Where-Object { $_.achievement_rate -ne "" -and $_.achievement_rate -ne $null } | Sort-Object achievement_rate | Select-Object -First 1
  $rate = if ($worst) { To-Number $worst.achievement_rate } else { $null }

  if ($zeroCount -gt 0) { return "有 0 產出或整日無產量，請先確認是否缺勤、調站、漏登或現場停住。" }
  if ($operationCount -gt 0 -and $p1Count -gt 0) { return "整個工序落後，可能拖慢前後段，建議主管優先到此站確認。" }
  if ($staffCount -gt 0 -and $p1Count -gt 0) { return "主要是人員產能不足，請確認是否新人、操作不熟、缺料或等待前工序。" }
  if ($null -ne $rate -and $rate -lt 0.9) { return "產能偏低，巡線時需確認是否持續落後。" }
  return "此製程有警示，建議主管巡線時確認。"
}

function Time-ValueText($value) {
  $num = To-Number $value
  if ($null -eq $num) { return "-" }
  if ([math]::Abs($num - [math]::Round($num)) -lt 0.0001) { return [string][int][math]::Round($num) }
  return [string][math]::Round($num, 1)
}

function Time-CellValue($rowObj, $col) {
  if ($col.ContainsKey("SplitProp")) {
    $prop = $col.SplitProp
    $property = $rowObj.PSObject.Properties[$prop]
    if (-not $property) { return $null }
    $num = To-Number $property.Value
    if ($null -eq $num) { return $null }
    return $num / 2
  }

  $prop = $col.Prop
  $property = $rowObj.PSObject.Properties[$prop]
  if ($property) { return $property.Value }
  return $null
}

function TimeAxis-TableHtml($rowsForOperation) {
  $rows = @($rowsForOperation | Sort-Object line_or_product, employee_name, source_row)
  if ($rows.Count -eq 0) {
    return "<div class='stage-empty'>目前沒有可顯示的時間軸資料。</div>"
  }

  $department = To-Text $rows[0].department
  $timeNote = ""
  if ($department -eq "packing") {
    $timeCols = @(
      @{ Label = "07-08"; Prop = "hour_0708" },
      @{ Label = "08-09"; SplitProp = "hour_0810" },
      @{ Label = "09-10"; SplitProp = "hour_0810" },
      @{ Label = "10-11"; SplitProp = "hour_1012" },
      @{ Label = "11-12"; SplitProp = "hour_1012" },
      @{ Label = "13-14"; SplitProp = "hour_1315" },
      @{ Label = "14-15"; SplitProp = "hour_1315" },
      @{ Label = "15-16"; SplitProp = "hour_1517" },
      @{ Label = "16-17"; SplitProp = "hour_1517" }
    )
    $timeNote = "<div class='time-note'>此報表原始資料部分為 2 小時區間，系統先平均拆分成每小時欄位，供每日整合趨勢參考。</div>"
  } else {
    $timeCols = @(
      @{ Label = "07-08"; Prop = "hour_0708" },
      @{ Label = "08-09"; Prop = "hour_0809" },
      @{ Label = "09-10"; Prop = "hour_0910" },
      @{ Label = "10-11"; Prop = "hour_1011" },
      @{ Label = "11-12"; Prop = "hour_1112" },
      @{ Label = "13-14"; Prop = "hour_1314" },
      @{ Label = "14-15"; Prop = "hour_1415" },
      @{ Label = "15-16"; Prop = "hour_1516" },
      @{ Label = "16-17"; Prop = "hour_1617" },
      @{ Label = "17-18"; Prop = "hour_1718" }
    )
  }

  $headers = ($timeCols | ForEach-Object { "<th>$($_.Label)</th>" }) -join ""
  $body = ($rows | ForEach-Object {
    $rowObj = $_
    $line = Html-Escape (Friendly-LineName $_.line_or_product)
    $employee = Html-Escape $_.employee_name
    $id = if ((To-Text $_.employee_id) -ne "") { Html-Escape $_.employee_id } else { "未填" }
    $actual = Time-ValueText $_.actual_day
    $target = Time-ValueText $_.target_day
    $rowRate = To-Number $_.achievement_rate
    $rate = Percent-Text $_.achievement_rate
    $scoreClass = if ($null -ne $rowRate -and $rowRate -lt 0.7) { " class='low-score-cell'" } else { "" }
    $rateClass = if ($null -ne $rowRate -and $rowRate -lt 0.7) { " class='low-rate-cell'" } else { "" }
    $cells = ($timeCols | ForEach-Object {
      $raw = Time-CellValue $rowObj $_
      $text = Time-ValueText $raw
      $class = if ($text -eq "0") { " class='zero-cell'" } else { "" }
      "<td$class>$text</td>"
    }) -join ""
    "<tr><td>$line</td><td>$employee</td><td>$id</td><td$scoreClass>$actual / $target</td><td$rateClass>$rate</td>$cells</tr>"
  }) -join "`n"

  return @"
$timeNote
<div class="time-table-wrap">
  <table class="time-table">
    <thead>
      <tr><th>產線</th><th>員工</th><th>工號</th><th>實際 / 預估</th><th>達成率</th>$headers</tr>
    </thead>
    <tbody>
      $body
    </tbody>
  </table>
</div>
"@
}

function Operation-SectionHtml($operationGroup, $index, $allRows) {
  $items = @($operationGroup.Group | Sort-Object priority, achievement_rate)
  $p1Count = @($items | Where-Object { $_.priority -eq "P1" }).Count
  $p2Count = @($items | Where-Object { $_.priority -eq "P2" }).Count
  $hasP1 = $p1Count -gt 0
  $cardClass = if ($hasP1) { "p1" } else { "p2" }
  $opOriginal = if ($operationGroup.Name -ne "") { $operationGroup.Name } else { "資料欄位確認" }
  $opFriendly = Friendly-OperationName $opOriginal
  $opFriendlyHtml = Html-Escape $opFriendly
  $opOriginalHtml = Html-Escape $opOriginal
  $showChinese = if ($opOriginalHtml -ne $opFriendlyHtml -and $opFriendlyHtml -ne "") { "<div class='op-original'>中文說明：$opFriendlyHtml</div>" } else { "" }
  $lineKeys = @($items | ForEach-Object { To-Text $_.line_or_product } | Where-Object { $_ -ne "" } | Select-Object -Unique)
  $lines = ($items | ForEach-Object { Friendly-LineName $_.line_or_product } | Where-Object { $_ -ne "" } | Select-Object -Unique) -join "、"
  $linesHtml = Html-Escape $lines

  $operationItems = @($items | Where-Object { $_.issue_type -eq "operation" })
  $staffItems = @($items | Where-Object { $_.issue_type -eq "staff" })
  $dataItems = @($items | Where-Object { $_.issue_type -eq "data_quality" })

  $matchingRows = @($allRows | Where-Object {
    (To-Text $_.operation_name) -eq $opOriginal -and ($lineKeys.Count -eq 0 -or $lineKeys -contains (To-Text $_.line_or_product))
  })
  $employeeCount = @($matchingRows | Where-Object { (To-Text $_.employee_name) -ne "" } | Select-Object -ExpandProperty employee_name -Unique).Count
  if ($employeeCount -eq 0) {
    $employeeCount = @($items | Where-Object { (To-Text $_.employee_name) -ne "" } | Select-Object -ExpandProperty employee_name -Unique).Count
  }
  $peopleHtml = "<div class='op-people'>產線人員總數：$employeeCount 人</div>"
  $timeTable = TimeAxis-TableHtml $matchingRows

  $operationRateSource = $operationItems | Where-Object { $_.achievement_rate -ne "" -and $_.achievement_rate -ne $null } | Sort-Object achievement_rate | Select-Object -First 1
  if ($operationRateSource) {
    $operationRate = Percent-Text $operationRateSource.achievement_rate
  } else {
    $targetSum = ($matchingRows | Measure-Object target_day -Sum).Sum
    $actualSum = ($matchingRows | Measure-Object actual_day -Sum).Sum
    $operationRate = if ($targetSum -gt 0) { Percent-Text ($actualSum / $targetSum) } else { "-" }
  }
  $evaluation = Html-Escape (Operation-Evaluation $items)

  $operationDetails = if ($operationItems.Count -gt 0) {
    ($operationItems | Sort-Object priority, achievement_rate | ForEach-Object { Compact-AlertHtml $_ }) -join "`n"
  } else {
    "<div class='stage-empty'>目前沒有整個工序/產線層級的警示，主要問題可能在人員或資料。</div>"
  }
  $staffDetails = if ($staffItems.Count -gt 0) {
    ($staffItems | Sort-Object priority, achievement_rate | ForEach-Object { Compact-AlertHtml $_ }) -join "`n"
  } else {
    "<div class='stage-empty'>目前沒有個別人員警示。</div>"
  }
  $dataDetails = if ($dataItems.Count -gt 0) {
    "<section class='stage-block data-stage'><div class='stage-title'>補充：資料需要確認</div><div class='stage-note'>這些項目可能是報表填寫或日期/出勤欄位問題。</div>" + (($dataItems | Sort-Object priority, achievement_rate | ForEach-Object { Compact-AlertHtml $_ }) -join "`n") + "</section>"
  } else {
    ""
  }

  $openAttr = ""

  return @"
<details class="op-summary-card $cardClass"$openAttr>
  <summary>
    <div class="op-rank">$index</div>
    <div class="op-summary-main">
      <div class="op-name">$opOriginalHtml</div>
      $showChinese
      <div class="op-line">位置：$linesHtml</div>
      $peopleHtml
      <div class="op-evaluation">系統評估：$evaluation</div>
    </div>
    <div class="op-stats">
      <span class="pill p1">急迫 $p1Count 件</span>
      <span class="pill p2">觀察 $p2Count 件</span>
      <strong>$operationRate</strong>
      <small>產線達成率</small>
    </div>
  </summary>
  <div class="op-detail-list">
    <section class="stage-block operation-stage">
      <div class="stage-title">1-1：產線產能 表現分析</div>
      <div class="stage-note">先判斷此工序本身是否影響整條線，再決定是否需要調整人力、機台、供料或前後段銜接。</div>
      $operationDetails
    </section>
    <section class="stage-block staff-stage">
      <div class="stage-title">1-2：人員效能分析</div>
      <div class="stage-note">如果整體工序有問題，再往下看是哪幾位人員需要帶教、支援或確認資料。</div>
      $staffDetails
    </section>
    <section class="stage-block time-stage">
      <div class="stage-title">1-3：員工產能明細(依時間軸)</div>
      <div class="stage-note">依照原始報表時段，整理每一條產線、每位員工的每小時產能；若原始報表為 2 小時區間，系統會先平均拆分為每小時，供每日整合趨勢參考。</div>
      $timeTable
    </section>
    $dataDetails
  </div>
</details>
"@
}

function Metric-AlertListHtml($items) {
  $list = @($items)
  if ($list.Count -eq 0) { return "<div class='metric-empty'>目前沒有項目。</div>" }
  return "<ol class='metric-list'>" + (($list | Sort-Object priority, achievement_rate | ForEach-Object {
    $op = Html-Escape $_.operation_name
    $line = Html-Escape (Friendly-LineName $_.line_or_product)
    $who = if ((To-Text $_.employee_name) -ne "") { Html-Escape $_.employee_name } else { "整個工序/產線" }
    $rate = Percent-Text $_.achievement_rate
    $reason = Html-Escape $_.reason
    "<li><strong>$op</strong><span>$line ｜ $who ｜ $rate</span><em>$reason</em></li>"
  }) -join "`n") + "</ol>"
}

function Metric-OperationListHtml($operationGroups) {
  $groups = @($operationGroups)
  if ($groups.Count -eq 0) { return "<div class='metric-empty'>目前沒有製程警示。</div>" }
  return "<ol class='metric-list'>" + (($groups | ForEach-Object {
    $items = @($_.Group)
    $p1Count = @($items | Where-Object { $_.priority -eq "P1" }).Count
    $p2Count = @($items | Where-Object { $_.priority -eq "P2" }).Count
    $worst = $items | Where-Object { $_.achievement_rate -ne "" -and $_.achievement_rate -ne $null } | Sort-Object achievement_rate | Select-Object -First 1
    $rate = if ($worst) { Percent-Text $worst.achievement_rate } else { "-" }
    $op = Html-Escape $_.Name
    $zh = Html-Escape (Friendly-OperationName $_.Name)
    $zhText = if ($zh -ne $op -and $zh -ne "") { "｜中文：$zh" } else { "" }
    "<li><strong>$op</strong><span>急迫 $p1Count 件 ｜ 觀察 $p2Count 件 ｜ 最低警示達成率 $rate $zhText</span></li>"
  }) -join "`n") + "</ol>"
}

function Metric-FileListHtml($rows) {
  $files = @($rows | Select-Object -ExpandProperty source_file -Unique)
  if ($files.Count -eq 0) { return "<div class='metric-empty'>目前沒有匯入檔案。</div>" }
  return "<ol class='metric-list'>" + (($files | ForEach-Object {
    "<li><strong>$(Html-Escape $_)</strong><span>已納入本次分析</span></li>"
  }) -join "`n") + "</ol>"
}

function Metric-CardHtml($className, $label, $count, $meaning, $detailsHtml) {
  return @"
<details class="metric-detail $className">
  <summary>
    <span>$label</span>
    <strong>$count</strong>
    <em>點開看明細</em>
  </summary>
  <div class="metric-panel">
    <div class="metric-meaning">$meaning</div>
    $detailsHtml
  </div>
</details>
"@
}

function Personnel-Evaluation($rate, $actual, $target, $employmentType) {
  if ($target -gt 0 -and $actual -eq 0) {
    return "有預估產量但實際為 0，請優先確認是否缺勤、調站、漏登、等待供料或仍在訓練。"
  }
  if ($rate -lt 0.6) {
    if ((To-Text $employmentType) -match "new") {
      return "新人產能明顯不足，建議安排帶教或調整站位，避免放在關鍵瓶頸工序。"
    }
    return "個人產能明顯不足，請確認熟練度、機台/工具、前工序供料與是否需要支援。"
  }
  if ($rate -lt 0.8) {
    return "個人產能偏低，建議巡線時觀察是否持續落後，並確認是否有等待、換線或資料登記問題。"
  }
  return "目前個人產能在可接受範圍，若此人所在工序仍落後，應優先檢查整體工序配置。"
}

function Personnel-CardHtml($personRecord) {
  $rate = To-Number $personRecord.rate
  $conditionClass = Condition-Class $rate
  $conditionLabel = Condition-Label $rate
  $conditionHtml = if ($conditionLabel -ne "") { "<span class='condition $conditionClass'>$conditionLabel</span>" } else { "<span class='condition normal'>正常</span>" }
  $name = Html-Escape $personRecord.employee_name
  $idText = if ((To-Text $personRecord.employee_id) -ne "") { Html-Escape $personRecord.employee_id } else { "未填" }
  $line = Html-Escape $personRecord.line_or_product
  $operations = Html-Escape $personRecord.operations
  $score = "$(Html-Escape $personRecord.actual) / $(Html-Escape $personRecord.target)"
  $rateText = Percent-Text $rate
  $evaluation = Html-Escape (Personnel-Evaluation $rate $personRecord.actual $personRecord.target $personRecord.employment_type)
  return @"
<article class="person-card $conditionClass">
  <div class="person-main">
    <div class="person-name">$name</div>
    <div class="person-id">($idText)</div>
    <div class="person-meta">$line</div>
    <div class="person-op">負責工序：$operations</div>
    <div class="person-eval"><strong>系統評估：</strong>$evaluation</div>
  </div>
  <div class="person-score">
    <div class="score-label">實際產量 / 預估產量</div>
    <strong>$score</strong>
    <span class="rate-value $conditionClass">$rateText</span>
    $conditionHtml
  </div>
</article>
"@
}

function Build-PersonnelRecords($rows) {
  $records = New-Object System.Collections.Generic.List[object]
  $validRows = @($rows | Where-Object { (To-Text $_.employee_name) -ne "" -and (To-Number $_.target_day) -ne $null -and (To-Number $_.actual_day) -ne $null })
  $validRows |
    Group-Object source_file, sheet_name, report_date, line_or_product, employee_id, employee_name |
    ForEach-Object {
      $g = @($_.Group)
      $target = ($g | Measure-Object target_day -Sum).Sum
      $actual = ($g | Measure-Object actual_day -Sum).Sum
      if ($target -le 0) { return }
      $rate = $actual / $target
      $ops = ($g | Select-Object -ExpandProperty operation_name -Unique | Where-Object { (To-Text $_) -ne "" } | Select-Object -First 4) -join "、"
      $employment = ($g | Select-Object -ExpandProperty employment_type -Unique | Where-Object { (To-Text $_) -ne "" } | Select-Object -First 1)
      $records.Add([pscustomobject]@{
        source_file = $g[0].source_file
        sheet_name = $g[0].sheet_name
        report_date = $g[0].report_date
        line_or_product = Friendly-LineName $g[0].line_or_product
        employee_id = $g[0].employee_id
        employee_name = $g[0].employee_name
        employment_type = $employment
        operations = $ops
        target = [math]::Round([double]$target, 2)
        actual = [math]::Round([double]$actual, 2)
        rate = [math]::Round([double]$rate, 4)
        condition = Condition-Class $rate
      }) | Out-Null
    }
  return @($records | Sort-Object @{ Expression = {
    switch ($_.condition) {
      "danger" { 0 }
      "watch" { 1 }
      "normal" { 2 }
      default { 3 }
    }
  } }, rate, employee_name)
}

function Personnel-SectionHtml($personRecords) {
  $records = @($personRecords)
  if ($records.Count -eq 0) { return "<div class='empty'>目前沒有可分析的人員資料。</div>" }
  $danger = @($records | Where-Object { $_.condition -eq "danger" })
  $watch = @($records | Where-Object { $_.condition -eq "watch" })
  $normal = @($records | Where-Object { $_.condition -eq "normal" })
  $dangerCards = if ($danger.Count -gt 0) { ($danger | ForEach-Object { Personnel-CardHtml $_ }) -join "`n" } else { "<div class='stage-empty'>沒有低於 60% 的人員。</div>" }
  $watchCards = if ($watch.Count -gt 0) { ($watch | ForEach-Object { Personnel-CardHtml $_ }) -join "`n" } else { "<div class='stage-empty'>沒有 60%-80% 的觀察人員。</div>" }
  $normalCards = if ($normal.Count -gt 0) { ($normal | ForEach-Object { Personnel-CardHtml $_ }) -join "`n" } else { "<div class='stage-empty'>沒有 80% 以上的人員。</div>" }
  return @"
<section class="personnel-section">
  <h2 class="section-title">生產人員個別評估，共 $($records.Count) 筆人員紀錄</h2>
  <div class="section-note">這裡依人員逐一條列，協助主管判斷需要帶教、支援或觀察的人員。若同一人出現在不同日期、產線或檔案，會分開列示。</div>
  <details class="person-group danger" open>
    <summary>注意：低於 60%，共 $($danger.Count) 筆</summary>
    <div class="person-grid">$dangerCards</div>
  </details>
  <details class="person-group watch" open>
    <summary>觀察：低於 80%，共 $($watch.Count) 筆</summary>
    <div class="person-grid">$watchCards</div>
  </details>
  <details class="person-group normal">
    <summary>正常：80% 以上，共 $($normal.Count) 筆</summary>
    <div class="person-grid">$normalCards</div>
  </details>
</section>
"@
}

function Personnel-ListHtml($records, $className) {
  $list = @($records)
  if ($list.Count -eq 0) { return "<div class='person-empty'>目前沒有符合條件的人員。</div>" }
  return "<ol class='employee-list'>" + (($list | ForEach-Object {
    $rate = To-Number $_.rate
    $conditionClass = Condition-Class $rate
    $conditionLabel = Condition-Label $rate
    $conditionHtml = if ($conditionLabel -ne "") { "<span class='condition $conditionClass'>$conditionLabel</span>" } else { "<span class='condition normal'>正常</span>" }
    $name = Html-Escape $_.employee_name
    $idText = if ((To-Text $_.employee_id) -ne "") { Html-Escape $_.employee_id } else { "未填" }
    $line = Html-Escape $_.line_or_product
    $operations = Html-Escape $_.operations
    $score = "$(Html-Escape $_.actual) / $(Html-Escape $_.target)"
    $rateText = Percent-Text $rate
    $evaluation = Html-Escape (Personnel-Evaluation $rate $_.actual $_.target $_.employment_type)
    @"
<li class="employee-item $conditionClass">
  <div class="employee-col employee-person">
    <div class="col-label">員工姓名 / 工號ID</div>
    <div class="employee-name">$name</div>
    <div class="employee-id">($idText)</div>
  </div>
  <div class="employee-col">
    <div class="col-label">負責工序</div>
    <div class="cell-text">$operations</div>
  </div>
  <div class="employee-col">
    <div class="col-label">產線</div>
    <div class="cell-text">$line</div>
  </div>
  <div class="employee-col employee-score">
    <div class="col-label">產能</div>
    <strong>$score</strong>
    <span class="rate-value $conditionClass">$rateText</span>
    $conditionHtml
  </div>
  <div class="employee-col employee-eval">
    <div class="col-label">評估</div>
    <div class="cell-text">$evaluation</div>
  </div>
</li>
"@
  }) -join "`n") + "</ol>"
}

function Write-PersonnelHtmlReport($path, $personRecords) {
  $records = @($personRecords)
  $danger = @($records | Where-Object { $_.condition -eq "danger" })
  $watch = @($records | Where-Object { $_.condition -eq "watch" })
  $normal = @($records | Where-Object { $_.condition -eq "normal" })
  $generated = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
  $dangerList = Personnel-ListHtml $danger "danger"
  $watchList = Personnel-ListHtml $watch "watch"
  $normalList = Personnel-ListHtml $normal "normal"

  $html = @"
<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<title>生產線 員工產能報告</title>
<style>
:root{--red:#b42318;--red-bg:#fff1f0;--red-line:#f1a5a0;--amber:#9a5b00;--amber-bg:#fff7e6;--green:#1f7a4d;--green-bg:#effaf3;--ink:#1f2933;--muted:#65758b;--line:#d9dee7;--panel:#ffffff;--page:#f4f6f8;--blue:#2457a6}
*{box-sizing:border-box}
body{font-family:"Microsoft JhengHei",Arial,sans-serif;margin:0;color:var(--ink);background:var(--page);line-height:1.45}
.page{max-width:1280px;margin:0 auto;padding:24px}
.hero{background:#1f2933;color:white;padding:26px 28px;border-radius:8px;margin-bottom:16px}
h1{margin:0 0 8px;font-size:32px;letter-spacing:0}
.hero .meta{color:#d7dee8;font-size:16px}
.back-link{display:inline-flex;margin-top:12px;margin-right:8px;color:white;background:#334155;border:1px solid #64748b;border-radius:8px;padding:8px 12px;text-decoration:none}
.summary{display:grid;grid-template-columns:repeat(4,minmax(130px,1fr));gap:10px;margin:16px 0}
.metric{background:white;border:1px solid var(--line);border-radius:8px;padding:14px}
.metric span{display:block;color:var(--muted);font-size:15px}
.metric strong{display:block;font-size:34px;margin-top:4px}
.metric.danger{border-left:6px solid var(--red)}
.metric.watch{border-left:6px solid var(--green)}
.metric.normal{border-left:6px solid #94a3b8}
.guide{background:white;border:1px solid var(--line);border-radius:8px;padding:14px;margin:16px 0;color:#334155}
.person-group{background:white;border:1px solid var(--line);border-radius:8px;margin:14px 0;overflow:hidden}
.person-group summary{list-style:none;cursor:pointer;font-size:22px;font-weight:800;padding:14px 16px}
.person-group summary::-webkit-details-marker{display:none}
.person-group.danger{border-left:9px solid var(--red)}
.person-group.watch{border-left:9px solid var(--green)}
.person-group.normal{border-left:9px solid #94a3b8}
.employee-list{list-style:none;margin:0;padding:10px;background:#fbfcfe;border-top:1px solid var(--line)}
.employee-item{display:grid;grid-template-columns:minmax(210px,1.2fr) minmax(210px,1.2fr) minmax(120px,.75fr) minmax(130px,.7fr) minmax(280px,1.5fr);gap:10px;align-items:start;background:white;border:1px solid #e3e8ef;border-radius:8px;margin:8px 0;padding:10px 12px}
.employee-item.danger{background:linear-gradient(90deg,var(--red-bg),#fff)}
.employee-item.watch{background:linear-gradient(90deg,var(--green-bg),#fff)}
.employee-col{min-width:0}
.col-label{font-size:12px;color:var(--muted);margin-bottom:4px}
.employee-name{font-size:17px;font-weight:800;overflow-wrap:anywhere}
.employee-id{font-size:16px;font-weight:800;color:#475569;margin-top:3px;overflow-wrap:anywhere}
.cell-text{font-size:14px;color:#334155;overflow-wrap:anywhere}
.employee-score{text-align:left}
.employee-score strong{display:block;font-size:16px}
.rate-value{display:block;font-size:22px;font-weight:800}
.rate-value.danger{color:var(--red)}
.rate-value.watch{color:var(--green)}
.condition{display:inline-flex;align-items:center;justify-content:center;border-radius:999px;font-size:13px;font-weight:800;padding:4px 9px;margin-top:5px}
.condition.danger{background:var(--red);color:white}
.condition.watch{background:#e8f7ef;color:var(--green);border:1px solid #9fd3b5}
.condition.normal{background:#eef2f6;color:#334155;border:1px solid #cbd5e1}
.person-empty{color:var(--muted);padding:12px}
@media(max-width:980px){.employee-item{grid-template-columns:1fr 1fr}.employee-eval{grid-column:1 / -1}}
@media(max-width:760px){.page{padding:12px}.summary{grid-template-columns:repeat(2,1fr)}.employee-item{grid-template-columns:1fr}.employee-eval{grid-column:auto}.hero{padding:18px}}
</style>
</head>
<body>
<main class="page">
  <section class="hero">
    <h1>生產線 員工產能報告</h1>
    <div class="meta">產出時間：$generated。此頁只看生產線員工，依照注意、觀察、正常分組條列。</div>
    <a class="back-link" href="產能警示報告.html">回到產線 / 製程報告</a>
    <a class="back-link" href="每日產能趨勢模擬報告.html">打開每日趨勢模擬報告</a>
  </section>

  <section class="summary">
    <div class="metric danger"><span>注意：低於 60%</span><strong>$($danger.Count)</strong></div>
    <div class="metric watch"><span>觀察：低於 80%</span><strong>$($watch.Count)</strong></div>
    <div class="metric normal"><span>正常：80% 以上</span><strong>$($normal.Count)</strong></div>
    <div class="metric"><span>人員紀錄總數</span><strong>$($records.Count)</strong></div>
  </section>

  <div class="guide">條列方式：每一列是一位生產線員工在同一份檔案、同一日期、同一產線下的產能表現。若同一人跨日期或跨產線，會分開列示。</div>

  <details class="person-group danger" open>
    <summary>注意：低於 60%，共 $($danger.Count) 筆</summary>
    $dangerList
  </details>
  <details class="person-group watch" open>
    <summary>觀察：低於 80%，共 $($watch.Count) 筆</summary>
    $watchList
  </details>
  <details class="person-group normal">
    <summary>正常：80% 以上，共 $($normal.Count) 筆</summary>
    $normalList
  </details>
</main>
</body>
</html>
"@
  Set-Content -LiteralPath $path -Value $html -Encoding UTF8
}

function Trend-BaseDate($rows) {
  $dates = @()
  foreach ($row in $rows) {
    $text = To-Text $row.report_date
    $dateValue = [datetime]::MinValue
    if ([datetime]::TryParse($text, [ref]$dateValue)) {
      $dates += $dateValue.Date
    }
  }
  if ($dates.Count -gt 0) { return ($dates | Sort-Object -Descending | Select-Object -First 1) }
  return (Get-Date).Date
}

function Trend-Seed($text) {
  $seed = 0
  foreach ($ch in (To-Text $text).ToCharArray()) {
    $seed = (($seed * 31) + [int][char]$ch) % 100000
  }
  return $seed
}

function Trend-SimulatedRate($seed, $dayIndex, $latestRate) {
  if ($dayIndex -eq 6 -and $null -ne $latestRate) {
    return [math]::Max(0.05, [math]::Min(1.5, [double]$latestRate))
  }

  $rate = 0.72 + ((($seed + ($dayIndex * 19)) % 46) / 100)
  if ((($seed + ($dayIndex * 7)) % 9) -eq 0) { $rate -= 0.24 }
  if ((($seed + ($dayIndex * 5)) % 11) -eq 0) { $rate += 0.13 }
  return [math]::Max(0.05, [math]::Min(1.5, $rate))
}

function Trend-Status($rate) {
  if ($null -eq $rate) { return "資料不足" }
  if ($rate -lt 0.6) { return "注意" }
  if ($rate -lt 0.8) { return "觀察" }
  return "正常"
}

function Trend-StatusClass($rate) {
  if ($null -eq $rate) { return "unknown" }
  if ($rate -lt 0.6) { return "danger" }
  if ($rate -lt 0.8) { return "watch" }
  return "normal"
}

function Build-OperationTrendRecords($rows) {
  $records = New-Object System.Collections.Generic.List[object]
  $baseDate = Trend-BaseDate $rows
  $validRows = @($rows | Where-Object {
    (To-Number $_.target_day) -ne $null -and
    (To-Number $_.target_day) -gt 0 -and
    (To-Text $_.operation_name) -ne ""
  })

  $operationGroups = @(
    $validRows |
      Group-Object line_or_product, operation_name |
      Sort-Object @{ Expression = { -(($_.Group | Measure-Object target_day -Sum).Sum) } } |
      Select-Object -First 24
  )

  foreach ($group in $operationGroups) {
    $g = @($group.Group)
    $line = Friendly-LineName $g[0].line_or_product
    $operation = To-Text $g[0].operation_name
    $target = ($g | Measure-Object target_day -Sum).Sum
    $actual = ($g | Measure-Object actual_day -Sum).Sum
    if ($target -le 0) { continue }
    $latestRate = $actual / $target
    $seed = Trend-Seed "$line|$operation"

    for ($i = 0; $i -lt 7; $i++) {
      $date = $baseDate.AddDays($i - 6)
      $rate = Trend-SimulatedRate $seed $i $latestRate
      $dayTarget = [math]::Round([double]$target, 0)
      $dayActual = [math]::Round($dayTarget * $rate, 0)
      $records.Add([pscustomobject]@{
        report_date = $date.ToString("yyyy-MM-dd")
        line_or_product = $line
        operation_name = $operation
        operation_chinese = Friendly-OperationName $operation
        target = $dayTarget
        actual = $dayActual
        rate = [math]::Round([double]$rate, 4)
        status = Trend-Status $rate
        status_class = Trend-StatusClass $rate
      }) | Out-Null
    }
  }
  return $records.ToArray()
}

function Build-PersonnelTrendRecords($rows) {
  $records = New-Object System.Collections.Generic.List[object]
  $baseDate = Trend-BaseDate $rows
  $people = @(Build-PersonnelRecords $rows | Sort-Object rate | Select-Object -First 24)

  foreach ($person in $people) {
    $target = To-Number $person.target
    $actual = To-Number $person.actual
    if ($null -eq $target -or $target -le 0) { continue }
    $latestRate = if ($null -ne $actual) { $actual / $target } else { $null }
    $seed = Trend-Seed "$($person.employee_name)|$($person.employee_id)|$($person.operations)"

    for ($i = 0; $i -lt 7; $i++) {
      $date = $baseDate.AddDays($i - 6)
      $rate = Trend-SimulatedRate $seed $i $latestRate
      $dayTarget = [math]::Round([double]$target, 0)
      $dayActual = [math]::Round($dayTarget * $rate, 0)
      $records.Add([pscustomobject]@{
        report_date = $date.ToString("yyyy-MM-dd")
        employee_name = $person.employee_name
        employee_id = $person.employee_id
        line_or_product = $person.line_or_product
        operations = $person.operations
        target = $dayTarget
        actual = $dayActual
        rate = [math]::Round([double]$rate, 4)
        status = Trend-Status $rate
        status_class = Trend-StatusClass $rate
      }) | Out-Null
    }
  }
  return $records.ToArray()
}

function Trend-SparklineHtml($rates) {
  $bars = @()
  foreach ($rate in $rates) {
    $num = To-Number $rate
    $class = Trend-StatusClass $num
    $height = if ($null -eq $num) { 8 } else { [math]::Max(8, [math]::Min(42, [math]::Round($num * 36, 0))) }
    $label = Percent-Text $num
    $bars += "<span class='spark-bar $class' style='height:$heightpx' title='$label'></span>"
  }
  return "<div class='sparkline'>" + ($bars -join "") + "</div>"
}

function Trend-DetailTooltip($items, $title) {
  $lines = New-Object System.Collections.Generic.List[string]
  $lines.Add($title) | Out-Null
  foreach ($item in @($items | Sort-Object report_date)) {
    $lines.Add("$(To-Text $item.report_date)：實際 $(Trend-NumberText $item.actual) / 預估 $(Trend-NumberText $item.target)，達成率 $(Percent-Text $item.rate)") | Out-Null
  }
  return (($lines.ToArray() | ForEach-Object { Html-Escape $_ }) -join "&#10;")
}

function Trend-NumberText($value) {
  $num = To-Number $value
  if ($null -eq $num) { return "-" }
  return ("{0:N0}" -f $num)
}

function Trend-LineChartHtml($dailyStats) {
  $stats = @($dailyStats)
  if ($stats.Count -eq 0) { return "<div class='chart-card empty-chart'>目前沒有可顯示的趨勢資料。</div>" }

  $width = 980
  $height = 300
  $left = 66
  $right = 26
  $top = 24
  $bottom = 58
  $chartWidth = $width - $left - $right
  $chartHeight = $height - $top - $bottom
  $maxValue = ($stats | ForEach-Object { $_.actual; $_.target } | Measure-Object -Maximum).Maximum
  if ($null -eq $maxValue -or $maxValue -le 0) { $maxValue = 1 }
  $maxValue = [math]::Ceiling($maxValue * 1.08)

  $actualPoints = @()
  $targetPoints = @()
  $dateLabels = @()
  for ($i = 0; $i -lt $stats.Count; $i++) {
    $item = $stats[$i]
    $x = if ($stats.Count -le 1) { $left + ($chartWidth / 2) } else { $left + (($chartWidth * $i) / ($stats.Count - 1)) }
    $actual = To-Number $item.actual
    $target = To-Number $item.target
    if ($null -eq $actual) { $actual = 0 }
    if ($null -eq $target) { $target = 0 }
    $actualY = $top + (($maxValue - $actual) / $maxValue * $chartHeight)
    $targetY = $top + (($maxValue - $target) / $maxValue * $chartHeight)
    $actualPoints += ("{0},{1}" -f ([math]::Round($x, 1)), ([math]::Round($actualY, 1)))
    $targetPoints += ("{0},{1}" -f ([math]::Round($x, 1)), ([math]::Round($targetY, 1)))
    $label = (To-Text $item.report_date)
    if ($label.Length -ge 10) { $label = $label.Substring(5) }
    $dateLabels += "<text x='$([math]::Round($x, 1))' y='$($height - 22)' text-anchor='middle' class='axis-label'>$label</text>"
  }

  $gridLines = @()
  for ($i = 0; $i -le 4; $i++) {
    $value = $maxValue * (4 - $i) / 4
    $y = $top + ($chartHeight * $i / 4)
    $gridLines += "<line x1='$left' y1='$([math]::Round($y, 1))' x2='$($width - $right)' y2='$([math]::Round($y, 1))' class='grid-line' />"
    $gridLines += "<text x='$($left - 10)' y='$([math]::Round($y + 4, 1))' text-anchor='end' class='axis-label'>$(Trend-NumberText $value)</text>"
  }

  return @"
<div class="chart-card">
  <div class="chart-head">
    <div>
      <h2>7 日總產量趨勢</h2>
      <p>主管先看藍線有沒有持續低於灰線，判斷是單日突發還是連續落後。</p>
    </div>
    <div class="legend"><span class="actual-dot"></span>實際產量 <span class="target-dot"></span>預估產量</div>
  </div>
  <svg class="chart-svg" viewBox="0 0 $width $height" role="img" aria-label="7 日實際產量與預估產量折線圖">
    <rect x="0" y="0" width="$width" height="$height" fill="white"></rect>
    $($gridLines -join "`n")
    <polyline points="$($targetPoints -join " ")" class="target-line" />
    <polyline points="$($actualPoints -join " ")" class="actual-line" />
    $($dateLabels -join "`n")
  </svg>
</div>
"@
}

function Date-NavigatorHtml($operationTrendRows, $activeDate) {
  $rows = @($operationTrendRows)
  if ($rows.Count -eq 0) { return "" }
  $dates = @($rows | Select-Object -ExpandProperty report_date -Unique | Sort-Object)
  $activeRows = @($rows | Where-Object { $_.report_date -eq $activeDate })
  $activeTarget = ($activeRows | Measure-Object target -Sum).Sum
  $activeActual = ($activeRows | Measure-Object actual -Sum).Sum
  $activeRate = if ($activeTarget -gt 0) { $activeActual / $activeTarget } else { $null }
  $activeDanger = @($activeRows | Where-Object { (To-Number $_.rate) -lt 0.6 }).Count
  $activeWatch = @($activeRows | Where-Object { (To-Number $_.rate) -ge 0.6 -and (To-Number $_.rate) -lt 0.8 }).Count
  $chips = ($dates | ForEach-Object {
    $date = $_
    $dayRows = @($rows | Where-Object { $_.report_date -eq $date })
    $target = ($dayRows | Measure-Object target -Sum).Sum
    $actual = ($dayRows | Measure-Object actual -Sum).Sum
    $rate = if ($target -gt 0) { $actual / $target } else { $null }
    $danger = @($dayRows | Where-Object { (To-Number $_.rate) -lt 0.6 }).Count
    $watch = @($dayRows | Where-Object { (To-Number $_.rate) -ge 0.6 -and (To-Number $_.rate) -lt 0.8 }).Count
    $activeClass = if ($date -eq $activeDate) { " active" } else { "" }
    $statusClass = Trend-StatusClass $rate
    @"
<button class="date-chip $statusClass$activeClass" type="button" data-date="$date" data-rate="$(Percent-Text $rate)" data-actual="$(Trend-NumberText $actual)" data-target="$(Trend-NumberText $target)" data-danger="$danger" data-watch="$watch">
  <span>$date</span>
  <strong>$(Percent-Text $rate)</strong>
  <em>實際 $(Trend-NumberText $actual)</em>
  <small><b class="danger-count">注意 $danger</b><b class="watch-count">觀察 $watch</b></small>
</button>
"@
  }) -join "`n"

  return @"
<section class="date-navigator">
  <div class="date-nav-head">
    <div>
      <h2>選擇查看日期</h2>
      <p>先選日期，再看下方當日摘要與明細入口；正式版會依每天匯入資料載入當日完整報告。</p>
    </div>
    <strong>目前查看：<span id="selected-date">$activeDate</span></strong>
  </div>
  <div class="date-chip-row">
    $chips
  </div>
  <div class="selected-day-panel" id="selected-day-panel">
    <div><span>當日達成率</span><strong id="selected-rate">$(Percent-Text $activeRate)</strong></div>
    <div><span>實際產量</span><strong id="selected-actual">$(Trend-NumberText $activeActual)</strong></div>
    <div><span>預估產量</span><strong id="selected-target">$(Trend-NumberText $activeTarget)</strong></div>
    <div><span>需要先處理</span><strong><b class="danger-count" id="selected-danger">注意 $activeDanger</b><b class="watch-count" id="selected-watch">觀察 $activeWatch</b></strong></div>
  </div>
</section>
"@
}

function Trend-Advice($latest, $avg3, $lowDays) {
  if ($lowDays -ge 5) { return "連續多日偏低，建議主管列入固定追蹤，確認人員、機台、供料或排程是否長期不穩。" }
  if ($latest -lt 0.6) { return "今天明顯偏低，請先到現場確認是否突發停線、缺料、缺勤或漏登。" }
  if ($avg3 -lt 0.8) { return "近 3 日平均偏低，不像單日波動，建議追查共同原因。" }
  if ($latest -lt ($avg3 - 0.08)) { return "今天比近期平均下降，請確認是否有臨時事件。" }
  return "目前趨勢可接受，持續觀察即可。"
}

function Write-TrendHtmlReport($path, $operationTrendRows, $personTrendRows) {
  $opRows = @($operationTrendRows)
  $personRows = @($personTrendRows)
  $generated = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
  $dates = @($opRows | Select-Object -ExpandProperty report_date -Unique | Sort-Object)
  $latestDate = if ($dates.Count -gt 0) { $dates[-1] } else { "" }

  $dailyStats = @($dates | ForEach-Object {
    $date = $_
    $dayRows = @($opRows | Where-Object { $_.report_date -eq $date })
    $target = ($dayRows | Measure-Object target -Sum).Sum
    $actual = ($dayRows | Measure-Object actual -Sum).Sum
    $rate = if ($target -gt 0) { $actual / $target } else { $null }
    $danger = @($dayRows | Where-Object { (To-Number $_.rate) -lt 0.6 }).Count
    $watch = @($dayRows | Where-Object { (To-Number $_.rate) -ge 0.6 -and (To-Number $_.rate) -lt 0.8 }).Count
    [pscustomobject]@{
      report_date = $date
      target = $target
      actual = $actual
      rate = $rate
      danger = $danger
      watch = $watch
    }
  })

  $totalTarget = ($dailyStats | Measure-Object target -Sum).Sum
  $totalActual = ($dailyStats | Measure-Object actual -Sum).Sum
  $weekRate = if ($totalTarget -gt 0) { $totalActual / $totalTarget } else { $null }
  $lowDayCount = @($dailyStats | Where-Object { (To-Number $_.rate) -lt 0.8 }).Count
  $totalDanger = ($dailyStats | Measure-Object danger -Sum).Sum
  $totalWatch = ($dailyStats | Measure-Object watch -Sum).Sum
  $latestStat = if ($dailyStats.Count -gt 0) { $dailyStats[-1] } else { $null }
  $latestRate = if ($latestStat) { $latestStat.rate } else { $null }
  $chartHtml = Trend-LineChartHtml $dailyStats

  $summaryCards = @(
    "<article class='summary-card'><span>7 日實際總產量</span><strong>$(Trend-NumberText $totalActual)</strong><em>累計實際產出</em></article>"
    "<article class='summary-card'><span>7 日預估總產量</span><strong>$(Trend-NumberText $totalTarget)</strong><em>累計預估目標</em></article>"
    "<article class='summary-card $(Trend-StatusClass $weekRate)'><span>7 日平均達成率</span><strong>$(Percent-Text $weekRate)</strong><em>實際 / 預估</em></article>"
    "<article class='summary-card $(if ($lowDayCount -gt 0) { "watch" } else { "normal" })'><span>低於 80% 天數</span><strong>$lowDayCount 天</strong><em>整體日達成率</em></article>"
    "<article class='summary-card $(if ($totalDanger -gt 0) { "danger" } elseif ($totalWatch -gt 0) { "watch" } else { "normal" })'><span>累計問題總數</span><strong>$($totalDanger + $totalWatch)</strong><em>注意 $totalDanger｜觀察 $totalWatch</em></article>"
    "<article class='summary-card $(Trend-StatusClass $latestRate)'><span>今日達成率</span><strong>$(Percent-Text $latestRate)</strong><em>$latestDate</em></article>"
  ) -join "`n"

  $dailyCards = ($dailyStats | ForEach-Object {
    $dangerClass = if ($_.danger -gt 0) { "danger" } else { "muted" }
    $watchClass = if ($_.watch -gt 0) { "watch" } else { "muted" }
    $safeDate = (To-Text $_.report_date) -replace "[^0-9-]", ""
    "<article id='day-$safeDate' class='daily-card $(Trend-StatusClass $_.rate)'><span>$($_.report_date)</span><strong>$(Trend-NumberText $_.actual)</strong><em>實際產量</em><div class='daily-rate'>達成率 $(Percent-Text $_.rate)</div><div class='daily-alerts'><span class='alert-pill $dangerClass'>注意 $($_.danger)</span><span class='alert-pill $watchClass'>觀察 $($_.watch)</span></div></article>"
  }) -join "`n"

  $operationTrendTable = (
    $opRows |
      Group-Object line_or_product, operation_name |
      ForEach-Object {
        $items = @($_.Group | Sort-Object report_date)
        $latest = $items[-1]
        $last3 = @($items | Select-Object -Last 3)
        $avg3 = ($last3 | Measure-Object rate -Average).Average
        $avg7 = ($items | Measure-Object rate -Average).Average
        $lowDays = @($items | Where-Object { (To-Number $_.rate) -lt 0.8 }).Count
        $trendText = if ($latest.rate -lt ($avg3 - 0.05)) { "下降" } elseif ($latest.rate -gt ($avg3 + 0.05)) { "改善" } else { "持平" }
        $avg3Tooltip = Trend-DetailTooltip $last3 "近 3 日產能明細"
        $avg7Tooltip = Trend-DetailTooltip $items "7 日產能明細"
        [pscustomobject]@{
          sort_low_days = -$lowDays
          sort_avg3 = $avg3
          html = @"
<tr class='$(Trend-StatusClass $avg3)'>
  <td>$(Html-Escape $latest.line_or_product)</td>
  <td><strong>$(Html-Escape $latest.operation_name)</strong><span>$(Html-Escape $latest.operation_chinese)</span></td>
  <td>$(Percent-Text $latest.rate)</td>
  <td class="tooltip-cell" data-tooltip="$avg3Tooltip" title="$avg3Tooltip">$(Percent-Text $avg3)</td>
  <td class="tooltip-cell" data-tooltip="$avg7Tooltip" title="$avg7Tooltip">$(Percent-Text $avg7)</td>
  <td>$lowDays 天</td>
  <td>$trendText</td>
  <td>$(Trend-SparklineHtml ($items | Select-Object -ExpandProperty rate))</td>
  <td>$(Html-Escape (Trend-Advice $latest.rate $avg3 $lowDays))</td>
</tr>
"@
        }
      } |
      Sort-Object sort_avg3, sort_low_days |
      Select-Object -First 18 |
      ForEach-Object { $_.html }
  ) -join "`n"

  $personTrendTable = (
    $personRows |
      Group-Object employee_name, employee_id, line_or_product |
      ForEach-Object {
        $items = @($_.Group | Sort-Object report_date)
        $latest = $items[-1]
        $last3 = @($items | Select-Object -Last 3)
        $avg3 = ($last3 | Measure-Object rate -Average).Average
        $avg7 = ($items | Measure-Object rate -Average).Average
        $lowDays = @($items | Where-Object { (To-Number $_.rate) -lt 0.8 }).Count
        $id = if ((To-Text $latest.employee_id) -ne "") { Html-Escape $latest.employee_id } else { "未填" }
        $avg3Tooltip = Trend-DetailTooltip $last3 "近 3 日產能明細"
        $avg7Tooltip = Trend-DetailTooltip $items "7 日產能明細"
        [pscustomobject]@{
          sort_low_days = -$lowDays
          sort_avg3 = $avg3
          html = @"
<tr class='$(Trend-StatusClass $avg3)'>
  <td><strong>$(Html-Escape $latest.employee_name)</strong><span>($id)</span></td>
  <td>$(Html-Escape $latest.line_or_product)</td>
  <td>$(Html-Escape $latest.operations)</td>
  <td>$(Percent-Text $latest.rate)</td>
  <td class="tooltip-cell" data-tooltip="$avg3Tooltip" title="$avg3Tooltip">$(Percent-Text $avg3)</td>
  <td class="tooltip-cell" data-tooltip="$avg7Tooltip" title="$avg7Tooltip">$(Percent-Text $avg7)</td>
  <td>$lowDays 天</td>
  <td>$(Trend-SparklineHtml ($items | Select-Object -ExpandProperty rate))</td>
  <td>$(Html-Escape (Trend-Advice $latest.rate $avg3 $lowDays))</td>
</tr>
"@
        }
      } |
      Sort-Object sort_avg3, sort_low_days |
      Select-Object -First 18 |
      ForEach-Object { $_.html }
  ) -join "`n"

  $html = @"
<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<title>每日產能趨勢模擬報告</title>
<style>
:root{--red:#b42318;--red-bg:#fff1f0;--amber:#9a5b00;--amber-bg:#fff7e6;--green:#1f7a4d;--green-bg:#effaf3;--ink:#1f2933;--muted:#65758b;--line:#d9dee7;--page:#f4f6f8;--blue:#2457a6}
*{box-sizing:border-box}
body{font-family:"Microsoft JhengHei",Arial,sans-serif;margin:0;color:var(--ink);background:var(--page);line-height:1.45}
.page{max-width:1280px;margin:0 auto;padding:24px}
.hero{background:#1f2933;color:white;padding:26px 28px;border-radius:8px;margin-bottom:16px}
h1{margin:0 0 8px;font-size:32px}
.meta{color:#d7dee8;font-size:16px}
.link-row{display:flex;gap:10px;flex-wrap:wrap;margin-top:12px}
.link-row a{color:white;background:#334155;border:1px solid #64748b;border-radius:8px;padding:8px 12px;text-decoration:none;font-weight:800}
.notice{background:#eef6ff;border:1px solid #bdd7ff;border-left:8px solid var(--blue);border-radius:8px;padding:14px;margin:16px 0;font-size:16px}
.trend-summary{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin:16px 0}
.summary-card{background:white;border:1px solid var(--line);border-radius:8px;padding:12px;border-left:6px solid #94a3b8}
.summary-card.danger{border-left-color:var(--red);background:var(--red-bg)}
.summary-card.watch{border-left-color:var(--amber);background:var(--amber-bg)}
.summary-card.normal{border-left-color:var(--green)}
.summary-card span,.summary-card em{display:block;color:var(--muted);font-style:normal}
.summary-card strong{display:block;font-size:26px;margin-top:3px}
.chart-card{background:white;border:1px solid var(--line);border-radius:8px;padding:14px;margin:14px 0}
.chart-head{display:flex;justify-content:space-between;align-items:flex-start;gap:14px;margin-bottom:8px}
.chart-head h2{font-size:22px;margin:0 0 2px}
.chart-head p{margin:0;color:var(--muted)}
.legend{font-size:14px;color:#334155;white-space:nowrap}
.actual-dot,.target-dot{display:inline-block;width:12px;height:12px;border-radius:999px;margin:0 5px 0 12px;vertical-align:-1px}
.actual-dot{background:var(--blue)}
.target-dot{background:#94a3b8}
.chart-svg{display:block;width:100%;height:auto}
.grid-line{stroke:#e5e7eb;stroke-width:1}
.axis-label{font-size:13px;fill:#64748b}
.actual-line{fill:none;stroke:var(--blue);stroke-width:4;stroke-linecap:round;stroke-linejoin:round}
.target-line{fill:none;stroke:#94a3b8;stroke-width:3;stroke-dasharray:7 7;stroke-linecap:round;stroke-linejoin:round}
.daily-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:8px;margin:12px 0}
.daily-card{background:white;border:1px solid var(--line);border-radius:8px;padding:10px}
.daily-card.danger{border-left:7px solid var(--red);background:var(--red-bg)}
.daily-card.watch{border-left:7px solid var(--amber);background:var(--amber-bg)}
.daily-card.normal{border-left:7px solid var(--green)}
.daily-card span,.daily-card em,.daily-card small{display:block;color:var(--muted);font-style:normal}
.daily-card strong{display:block;font-size:22px}
.daily-rate{font-size:13px;color:#475569;margin-top:4px}
.daily-alerts{display:flex;gap:6px;flex-wrap:wrap;margin-top:8px}
.alert-pill{display:inline-flex;align-items:center;justify-content:center;border-radius:999px;padding:4px 9px;font-size:13px;font-weight:800}
.alert-pill.danger{background:var(--red);color:white}
.alert-pill.watch{background:var(--amber);color:white}
.alert-pill.muted{background:#eef2f6;color:#64748b;border:1px solid #cbd5e1}
.section-title{font-size:24px;margin:24px 0 8px}
.section-note{color:var(--muted);margin-bottom:10px}
.table-wrap{overflow:auto;background:white;border:1px solid var(--line);border-radius:8px}
table{border-collapse:collapse;width:100%;min-width:1120px;font-size:14px}
th,td{border-bottom:1px solid #edf0f4;border-right:1px solid #edf0f4;padding:9px;text-align:left;vertical-align:top}
th{background:#f8fafc;color:#334155;font-weight:800;white-space:nowrap}
tr.danger{background:linear-gradient(90deg,var(--red-bg),#fff)}
tr.watch{background:linear-gradient(90deg,var(--green-bg),#fff)}
.table-legend{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px}
.legend-pill{display:inline-flex;align-items:center;border-radius:999px;padding:5px 10px;font-size:13px;font-weight:800;border:1px solid #cbd5e1}
.legend-pill.danger{background:var(--red-bg);color:var(--red);border-color:#f1a5a0}
.legend-pill.watch{background:var(--green-bg);color:var(--green);border-color:#9fd3b5}
td strong{display:block}
td span{display:block;color:var(--muted);font-size:13px}
.tooltip-cell{position:relative;cursor:help;font-weight:800;text-decoration:underline dotted #64748b;text-underline-offset:3px}
.tooltip-cell:hover::after{content:attr(data-tooltip);position:absolute;left:0;top:calc(100% + 8px);min-width:310px;max-width:380px;background:#1f2933;color:white;border-radius:8px;padding:10px 12px;box-shadow:0 12px 28px rgba(15,23,42,.22);white-space:pre-line;z-index:30;font-size:13px;line-height:1.45;font-weight:400;text-decoration:none}
.tooltip-cell:hover::before{content:"";position:absolute;left:18px;top:100%;border:8px solid transparent;border-bottom-color:#1f2933;z-index:31}
.sparkline{display:flex;align-items:end;gap:3px;height:44px;min-width:80px}
.spark-bar{display:inline-block;width:9px;border-radius:999px 999px 0 0;background:#94a3b8}
.spark-bar.danger{background:var(--red)}
.spark-bar.watch{background:var(--amber)}
.spark-bar.normal{background:var(--green)}
@media(max-width:760px){.page{padding:12px}.hero{padding:18px}}
</style>
</head>
<body>
<main class="page">
  <section class="hero">
    <h1>每日產能趨勢模擬報告</h1>
    <div class="meta">產出時間：$generated。模擬區間到 $latestDate 為止，示範每天上傳後可以累積出的長期觀察畫面。</div>
    <div class="link-row">
      <a href="產能警示報告.html">回到產線 / 製程報告</a>
      <a href="生產人員產能報告.html">打開員工產能報告</a>
    </div>
  </section>

  <div class="notice">這是一份模擬報告：目前先用現有資料產生 7 天波動，重點是確認主管需要的「移動數據觀察」版型。正式版會改為讀取每天實際匯入後累積的歷史資料。</div>

  <h2 class="section-title">7 日整體總覽</h2>
  <section class="trend-summary">
    $summaryCards
  </section>

  $chartHtml

  <h2 class="section-title">每日摘要</h2>
  <div class="section-note">這裡只保留每天總產量、達成率與問題數，詳細最低項目移到下方趨勢追蹤表判斷。</div>
  <div class="daily-grid">
    $dailyCards
  </div>

  <h2 class="section-title">產線產能/工序 趨勢分析表</h2>
  <div class="section-note">優先看近 3 日平均低、低於 80% 天數多，或今天突然下降的項目。</div>
  <div class="table-legend">
    <span class="legend-pill danger">粉紅底：低於 60%，注意</span>
    <span class="legend-pill watch">綠色底：低於 80%，觀察</span>
  </div>
  <div class="table-wrap">
    <table>
      <thead><tr><th>產線</th><th>工序</th><th>今天</th><th>近 3 日平均</th><th>7 日平均</th><th>低於 80%</th><th>趨勢</th><th>7 日走勢</th><th>主管建議</th></tr></thead>
      <tbody>$operationTrendTable</tbody>
    </table>
  </div>

  <h2 class="section-title">員工產能 趨勢分析表</h2>
  <div class="section-note">此區用來分辨「單日突發」與「連續多日偏低」的人員問題。</div>
  <div class="table-legend">
    <span class="legend-pill danger">粉紅底：低於 60%，注意</span>
    <span class="legend-pill watch">綠色底：低於 80%，觀察</span>
  </div>
  <div class="table-wrap">
    <table>
      <thead><tr><th>員工</th><th>產線</th><th>負責工序</th><th>今天</th><th>近 3 日平均</th><th>7 日平均</th><th>低於 80%</th><th>7 日走勢</th><th>主管建議</th></tr></thead>
      <tbody>$personTrendTable</tbody>
    </table>
  </div>
</main>
</body>
</html>
"@
  Set-Content -LiteralPath $path -Value $html -Encoding UTF8
}

function Write-HtmlReport($path, $alerts, $groups, $rows, $operationTrendRows) {
  $sortedAlerts = @($alerts | Sort-Object priority, achievement_rate)
  $p1 = @($sortedAlerts | Where-Object { $_.priority -eq "P1" }).Count
  $p2 = @($sortedAlerts | Where-Object { $_.priority -eq "P2" }).Count
  $staffAlerts = @($sortedAlerts | Where-Object { $_.issue_type -eq "staff" }).Count
  $files = @($rows | Select-Object -ExpandProperty source_file -Unique).Count
  $generated = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
  $trendDates = @($operationTrendRows | Select-Object -ExpandProperty report_date -Unique | Sort-Object)
  $activeDate = if ($trendDates.Count -gt 0) { $trendDates[-1] } else { "" }
  $dateNavigator = Date-NavigatorHtml $operationTrendRows $activeDate

  $operationGroups = @(
    $sortedAlerts |
      Group-Object operation_name |
      Sort-Object `
        @{ Expression = { -(@($_.Group | Where-Object { $_.priority -eq "P1" }).Count) } }, `
        @{ Expression = {
          $worst = $_.Group | Where-Object { $_.achievement_rate -ne "" -and $_.achievement_rate -ne $null } | Sort-Object achievement_rate | Select-Object -First 1
          if ($worst) { [double]$worst.achievement_rate } else { 999 }
        } }, `
        Name
  )
  $opCount = $operationGroups.Count
  $k = 0
  $operationCards = ($operationGroups | ForEach-Object { $k++; Operation-SectionHtml $_ $k $rows }) -join "`n"
  if ($operationCards -eq "") { $operationCards = "<div class='empty'>目前沒有警示。</div>" }
  $personRecords = Build-PersonnelRecords $rows
  $p1Details = Metric-AlertListHtml ($sortedAlerts | Where-Object { $_.priority -eq "P1" })
  $p2Details = Metric-AlertListHtml ($sortedAlerts | Where-Object { $_.priority -eq "P2" })
  $operationDetails = Metric-OperationListHtml $operationGroups
  $staffDetails = Metric-AlertListHtml ($sortedAlerts | Where-Object { $_.issue_type -eq "staff" })
  $fileDetails = Metric-FileListHtml $rows
  $metricCards = @(
    Metric-CardHtml "p1" "急迫問題" $p1 "代表今天要優先處理的警示明細，可能是整日 0 產出、低於 60%，或工序嚴重落後。" $p1Details
    Metric-CardHtml "p2" "觀察問題" $p2 "代表急迫問題處理完後，再巡查確認的警示明細，可能是低於 80%、資料有疑問，或問題正在形成。" $p2Details
    Metric-CardHtml "blue" "工序/產線問題" $opCount "代表下方「製程分類總覽」中有警示的製程卡片數量，一張卡片對應一個 OPERATION NAME。" $operationDetails
    Metric-CardHtml "blue" "人員產能問題" $staffAlerts "代表個別員工產能不足或整日 0 產出的警示明細，會收在各製程卡片的「第三階段：人員問題」裡。" $staffDetails
    Metric-CardHtml "" "匯入檔案" $files "代表本次分析讀進來的 Excel 檔案數量。" $fileDetails
  ) -join "`n"

  $html = @"
<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<title>產能警示報告</title>
<style>
:root{--red:#b42318;--red-bg:#fff1f0;--red-line:#f1a5a0;--amber:#9a5b00;--amber-bg:#fff7e6;--amber-line:#f4c36d;--ink:#1f2933;--muted:#65758b;--line:#d9dee7;--panel:#ffffff;--page:#f4f6f8;--blue:#2457a6;--green:#1f7a4d}
*{box-sizing:border-box}
body{font-family:"Microsoft JhengHei",Arial,sans-serif;margin:0;color:var(--ink);background:var(--page);line-height:1.45}
.page{max-width:1280px;margin:0 auto;padding:24px}
.hero{background:#1f2933;color:white;padding:26px 28px;border-radius:8px;margin-bottom:16px}
h1{margin:0 0 8px;font-size:32px;letter-spacing:0}
.hero .meta{color:#d7dee8;font-size:16px}
.summary{display:grid;grid-template-columns:repeat(5,minmax(130px,1fr));gap:10px;margin:16px 0}
.metric-detail{background:var(--panel);border:1px solid var(--line);border-radius:8px;overflow:hidden}
.metric-detail summary{list-style:none;cursor:pointer;padding:14px}
.metric-detail summary::-webkit-details-marker{display:none}
.metric-detail span{display:block;color:var(--muted);font-size:15px}
.metric-detail strong{display:block;font-size:34px;margin-top:4px}
.metric-detail summary em{display:block;color:#667085;font-style:normal;font-size:12px;margin-top:2px}
.metric-detail.p1{border-left:6px solid var(--red)}
.metric-detail.p2{border-left:6px solid var(--amber)}
.metric-detail.blue{border-left:6px solid var(--blue)}
.metric-panel{border-top:1px solid var(--line);padding:12px;background:#fbfcfe;max-height:320px;overflow:auto}
.metric-meaning{font-size:14px;color:#334155;background:white;border:1px solid #e3e8ef;border-radius:8px;padding:9px;margin-bottom:8px}
.metric-list{margin:0;padding-left:22px}
.metric-list li{margin:8px 0;padding-bottom:8px;border-bottom:1px solid #eef2f6}
.metric-list li:last-child{border-bottom:0}
.metric-list strong{display:block;font-size:14px;margin:0}
.metric-list span,.metric-list em{display:block;font-size:13px;color:var(--muted);font-style:normal;margin-top:2px}
.metric-empty{color:var(--muted);font-size:14px;padding:8px}
.issue-legend{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0 18px}
.issue-legend span{display:inline-flex;align-items:center;border-radius:999px;padding:7px 12px;font-size:15px;font-weight:800;border:1px solid #cbd5e1;background:white}
.issue-legend .urgent-label{background:var(--red-bg);color:var(--red);border-color:#f1a5a0}
.issue-legend .watch-label{background:var(--amber-bg);color:var(--amber);border-color:#f4c36d}
.date-navigator{background:white;border:1px solid var(--line);border-left:8px solid var(--blue);border-radius:8px;padding:14px;margin:16px 0}
.date-nav-head{display:flex;align-items:flex-start;justify-content:space-between;gap:14px;margin-bottom:10px}
.date-nav-head h2{font-size:22px;margin:0 0 3px}
.date-nav-head p{margin:0;color:var(--muted);font-size:14px}
.date-nav-head strong{white-space:nowrap;background:#eef6ff;color:var(--blue);border-radius:999px;padding:6px 10px}
.date-chip-row{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px}
.date-chip{display:block;width:100%;text-align:left;font:inherit;color:var(--ink);background:#fff;border:1px solid var(--line);border-left:6px solid #94a3b8;border-radius:8px;padding:10px;cursor:pointer}
.date-chip:hover{box-shadow:0 0 0 2px #d7e6ff}
.date-chip.active{box-shadow:0 0 0 2px #bdd7ff}
.date-chip.danger{border-left-color:var(--red);background:var(--red-bg)}
.date-chip.watch{border-left-color:var(--green);background:#effaf3}
.date-chip.normal{border-left-color:var(--green)}
.date-chip span,.date-chip em{display:block;color:var(--muted);font-style:normal;font-size:13px}
.date-chip strong{display:block;font-size:22px;margin:2px 0}
.date-chip small{display:flex;gap:5px;flex-wrap:wrap;margin-top:7px}
.date-chip b{display:inline-flex;border-radius:999px;padding:3px 7px;font-size:12px}
.date-chip .danger-count{background:var(--red);color:white}
.date-chip .watch-count{background:var(--amber);color:white}
.selected-day-panel{display:grid;grid-template-columns:repeat(4,minmax(130px,1fr));gap:10px;margin-top:12px;border-top:1px solid #eef2f6;padding-top:12px}
.selected-day-panel div{background:#f8fafc;border:1px solid #e3e8ef;border-radius:8px;padding:10px}
.selected-day-panel span{display:block;color:var(--muted);font-size:13px}
.selected-day-panel strong{display:block;font-size:22px;margin-top:3px}
.selected-day-panel strong b{display:inline-flex;border-radius:999px;padding:4px 8px;font-size:14px;margin-right:5px}
.selected-day-panel .danger-count{background:var(--red);color:white}
.selected-day-panel .watch-count{background:var(--amber);color:white}
.employee-link-section{display:flex;align-items:center;justify-content:space-between;gap:14px;background:white;border:1px solid var(--line);border-left:8px solid var(--green);border-radius:8px;padding:16px;margin:18px 0}
.employee-link-section h2{font-size:22px;margin:0 0 4px}
.employee-link-section p{margin:0;color:var(--muted);font-size:15px}
.employee-link-section a{display:inline-flex;white-space:nowrap;text-decoration:none;background:var(--green);color:white;border-radius:8px;padding:10px 14px;font-weight:800}
.employee-link-section .report-links{display:flex;gap:10px;flex-wrap:wrap;justify-content:flex-end}
.employee-link-section .trend-link{background:var(--blue)}
.section-title{font-size:24px;margin:24px 0 8px}
.section-note{font-size:16px;color:var(--muted);margin-bottom:12px}
.operation-list{display:grid;gap:12px}
.op-summary-card{background:white;border:1px solid var(--line);border-radius:8px;overflow:hidden}
.op-summary-card.p1{border-left:10px solid var(--red)}
.op-summary-card.p2{border-left:10px solid var(--amber)}
.op-summary-card summary{display:grid;grid-template-columns:56px 1fr 160px;gap:14px;align-items:center;padding:16px 18px;cursor:pointer;list-style:none}
.op-summary-card summary::-webkit-details-marker{display:none}
.op-rank{font-size:28px;font-weight:800;color:#44546a;text-align:center}
.op-name{font-size:26px;font-weight:800;margin-bottom:4px}
.op-original,.op-line,.op-people{font-size:14px;color:var(--muted);margin-top:2px}
.op-evaluation{font-size:17px;margin-top:8px;background:#eef6ff;border:1px solid #bdd7ff;border-radius:8px;padding:9px 11px}
.op-stats{display:grid;justify-items:end;gap:6px}
.pill{display:inline-flex;justify-content:center;min-width:88px;border-radius:999px;font-weight:800;font-size:14px;padding:5px 10px}
.pill.p1{background:var(--red);color:white}
.pill.p2{background:var(--amber);color:white}
.op-stats strong{font-size:28px}
.op-stats small{color:var(--muted)}
.op-detail-list{border-top:1px solid var(--line);padding:12px;background:#fbfcfe}
.stage-block{background:#fff;border:1px solid #e3e8ef;border-radius:8px;margin:10px 0;padding:12px}
.stage-block.operation-stage{border-left:7px solid var(--blue)}
.stage-block.staff-stage{border-left:7px solid var(--green)}
.stage-block.time-stage{border-left:7px solid #7c3aed}
.stage-block.data-stage{border-left:7px solid #6b7280}
.stage-title{font-size:20px;font-weight:800;margin-bottom:4px}
.stage-note{font-size:14px;color:var(--muted);margin-bottom:8px}
.stage-empty{background:#f8fafc;border:1px dashed #cbd5e1;border-radius:8px;color:var(--muted);padding:10px;margin-top:8px}
.time-note{font-size:13px;color:#64748b;background:#f8fafc;border:1px dashed #cbd5e1;border-radius:8px;padding:8px 10px;margin-bottom:8px}
.time-table-wrap{overflow-x:auto;overflow-y:hidden;border:1px solid #e3e8ef;border-radius:8px;background:white}
.time-table{border-collapse:collapse;width:100%;min-width:1280px;font-size:13px}
.time-table th,.time-table td{border-bottom:1px solid #edf0f4;border-right:1px solid #edf0f4;padding:8px;text-align:right;white-space:nowrap}
.time-table th:first-child,.time-table td:first-child,.time-table th:nth-child(2),.time-table td:nth-child(2),.time-table th:nth-child(3),.time-table td:nth-child(3){text-align:left}
.time-table th{background:#f8fafc;color:#334155;font-weight:800}
.time-table tr:last-child td{border-bottom:0}
.time-table .zero-cell{background:#fff1f0;color:var(--red);font-weight:800}
.time-table .low-score-cell{background:#fff1f0;color:var(--red);font-weight:800}
.time-table .low-rate-cell{color:var(--red);font-weight:800}
.compact-alert{display:grid;grid-template-columns:58px 1fr 150px;gap:12px;align-items:start;background:white;border:1px solid #e6ebf2;border-radius:8px;margin:8px 0;padding:10px}
.compact-alert.p1{background:linear-gradient(90deg,var(--red-bg),#fff)}
.compact-alert.p2{background:linear-gradient(90deg,var(--amber-bg),#fff)}
.compact-badge{border-radius:999px;text-align:center;font-weight:800;font-size:13px;padding:5px 6px}
.compact-badge.p1{background:var(--red);color:white}
.compact-badge.p2{background:var(--amber);color:white}
.compact-title{font-size:17px;font-weight:800}
.compact-title span{font-size:13px;color:var(--muted);font-weight:400;margin-left:6px}
.compact-text{font-size:15px;margin-top:3px}
.compact-action{font-size:15px;color:#435066;margin-top:4px}
.compact-score{text-align:right}
.score-label{font-size:12px;color:var(--muted);margin-bottom:3px}
.compact-score strong{display:block}
.compact-score .rate-value{display:block;font-size:20px;font-weight:800}
.compact-score .rate-value.danger{color:var(--red)}
.compact-score .rate-value.watch{color:var(--green)}
.condition{display:inline-flex;align-items:center;justify-content:center;border-radius:999px;font-size:13px;font-weight:800;padding:4px 9px;margin-top:5px}
.condition.danger{background:var(--red);color:white}
.condition.watch{background:#e8f7ef;color:var(--green);border:1px solid #9fd3b5}
.condition.normal{background:#eef2f6;color:#334155;border:1px solid #cbd5e1}
.personnel-section{margin:24px 0}
.person-group{background:white;border:1px solid var(--line);border-radius:8px;margin:12px 0;overflow:hidden}
.person-group summary{list-style:none;cursor:pointer;font-size:20px;font-weight:800;padding:14px 16px}
.person-group summary::-webkit-details-marker{display:none}
.person-group.danger{border-left:9px solid var(--red)}
.person-group.watch{border-left:9px solid var(--green)}
.person-group.normal{border-left:9px solid #94a3b8}
.person-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(360px,1fr));gap:10px;padding:12px;background:#fbfcfe;border-top:1px solid var(--line)}
.person-card{display:grid;grid-template-columns:1fr 150px;gap:12px;background:white;border:1px solid #e3e8ef;border-radius:8px;padding:12px}
.person-card.danger{background:linear-gradient(90deg,var(--red-bg),#fff)}
.person-card.watch{background:linear-gradient(90deg,#effaf3,#fff)}
.person-name{font-size:18px;font-weight:800}
.person-id{font-size:15px;font-weight:800;color:#475569;margin-top:2px}
.person-meta,.person-op{font-size:14px;color:var(--muted);margin-top:3px}
.person-eval{font-size:15px;margin-top:8px;color:#26354a}
.person-score{text-align:right}
.person-score strong{display:block}
.person-score .rate-value{display:block;font-size:22px;font-weight:800}
.person-score .rate-value.danger{color:var(--red)}
.person-score .rate-value.watch{color:var(--green)}
.empty{background:white;border:1px dashed var(--line);border-radius:8px;padding:16px;color:var(--muted)}
@media(max-width:760px){.page{padding:12px}.summary{grid-template-columns:repeat(2,1fr)}.date-nav-head{flex-direction:column}.selected-day-panel{grid-template-columns:1fr}.employee-link-section{align-items:flex-start;flex-direction:column}.op-summary-card summary{grid-template-columns:42px 1fr}.op-stats{justify-items:start;grid-column:2}.op-name{font-size:22px}.compact-alert{grid-template-columns:52px 1fr}.compact-score{text-align:left;grid-column:2}.person-grid{grid-template-columns:1fr}.person-card{grid-template-columns:1fr}.person-score{text-align:left}.hero{padding:18px}}
</style>
</head>
<body>
<main class="page">
  <section class="hero">
    <h1>今日產能巡查提醒</h1>
    <div class="meta">產出時間：$generated。先看有問題的製程，點開後先看工序/產線，再看人員。</div>
  </section>

  $dateNavigator

  <section class="summary">
    $metricCards
  </section>

  <section class="issue-legend">
    <span class="urgent-label">急迫：今天先處理</span>
    <span class="watch-label">觀察：急迫後再確認</span>
  </section>

  <section class="employee-link-section">
    <div>
      <h2>生產線員工資料已獨立成報告</h2>
      <p>若要逐一查看每位生產線員工的產能，請打開獨立的人員報告。</p>
    </div>
    <div class="report-links">
      <a href="生產人員產能報告.html">打開生產線員工產能報告</a>
      <a class="trend-link" href="每日產能趨勢模擬報告.html">打開每日趨勢模擬報告</a>
    </div>
  </section>

  <h2 class="section-title">製程分類總覽，共 $opCount 個有警示的製程</h2>
  <div class="section-note">紅色製程先看。每一張製程卡片只顯示重點，點開後會分成「整個工序 / 產線產能」與「人員問題」。</div>
  <section class="operation-list">
    $operationCards
  </section>
</main>
<script>
document.querySelectorAll('.date-navigator .date-chip').forEach(function(button) {
  button.addEventListener('click', function() {
    document.querySelectorAll('.date-navigator .date-chip').forEach(function(item) {
      item.classList.remove('active');
    });
    button.classList.add('active');
    document.getElementById('selected-date').textContent = button.dataset.date || '';
    document.getElementById('selected-rate').textContent = button.dataset.rate || '-';
    document.getElementById('selected-actual').textContent = button.dataset.actual || '-';
    document.getElementById('selected-target').textContent = button.dataset.target || '-';
    document.getElementById('selected-danger').textContent = '注意 ' + (button.dataset.danger || '0');
    document.getElementById('selected-watch').textContent = '觀察 ' + (button.dataset.watch || '0');
  });
});
</script>
</body>
</html>
"@
  Set-Content -LiteralPath $path -Value $html -Encoding UTF8
}

if (-not $InputPath -or $InputPath.Count -eq 0) {
  Write-Host "請提供 Excel 檔案或資料夾，例如："
  Write-Host ".\ProductionAlertTool.ps1 -InputPath 'C:\Reports' -OutputDir '.\analysis-output'"
  exit 1
}

Ensure-Dir $OutputDir

$files = New-Object System.Collections.Generic.List[string]
foreach ($p in $InputPath) {
  if (Test-Path -LiteralPath $p -PathType Container) {
    Get-ChildItem -LiteralPath $p -Filter "*.xlsx" | ForEach-Object { $files.Add($_.FullName) | Out-Null }
  } elseif (Test-Path -LiteralPath $p -PathType Leaf) {
    $files.Add((Resolve-Path -LiteralPath $p).Path) | Out-Null
  }
}

if ($files.Count -eq 0) {
  Write-Host "找不到可分析的 .xlsx 檔案。"
  exit 1
}

$allRows = New-Object System.Collections.Generic.List[object]
$groups = New-Object System.Collections.Generic.List[object]
$alerts = New-Object System.Collections.Generic.List[object]

foreach ($file in $files) {
  Write-Host "讀取：$file"
  $sheets = Read-Xlsx $file
  foreach ($sheet in $sheets) {
    $cells = $sheet.Cells
    $b2 = To-Text $cells["B2"]
    $title = To-Text $cells["A1"]
    if ($b2 -match "OPERATION NAME" -and (To-Text $cells["U2"]) -match "NAME") {
      Parse-SewingSheet $file $sheet $allRows $groups $alerts
    } elseif ($title -match "包裝部" -or ((To-Text $cells["M2"]) -match "姓名|NAME") -or ((To-Text $cells["N2"]) -match "姓名|NAME")) {
      Parse-PackingSheet $file $sheet $allRows $groups $alerts
    }
  }
}

Build-Summaries $allRows $groups $alerts
Add-PackingOperationAlerts $allRows $alerts

$rowsCsv = Join-Path $OutputDir "標準化員工產能.csv"
$groupsCsv = Join-Path $OutputDir "產線工序彙總.csv"
$alertsCsv = Join-Path $OutputDir "主管巡查警示清單.csv"
$reportHtml = Join-Path $OutputDir "產能警示報告.html"
$personnelHtml = Join-Path $OutputDir "生產人員產能報告.html"
$trendCsv = Join-Path $OutputDir "模擬每日產能趨勢.csv"
$trendHtml = Join-Path $OutputDir "每日產能趨勢模擬報告.html"
$operationTrendRows = Build-OperationTrendRecords $allRows
$personTrendRows = Build-PersonnelTrendRecords $allRows

$allRows | Export-Csv -LiteralPath $rowsCsv -NoTypeInformation -Encoding UTF8
$groups | Export-Csv -LiteralPath $groupsCsv -NoTypeInformation -Encoding UTF8
$alerts | Sort-Object priority, achievement_rate | Export-Csv -LiteralPath $alertsCsv -NoTypeInformation -Encoding UTF8
$operationTrendRows | Export-Csv -LiteralPath $trendCsv -NoTypeInformation -Encoding UTF8
Write-HtmlReport $reportHtml $alerts $groups $allRows $operationTrendRows
Write-PersonnelHtmlReport $personnelHtml (Build-PersonnelRecords $allRows)
Write-TrendHtmlReport $trendHtml $operationTrendRows $personTrendRows

Write-Host ""
Write-Host "完成。"
Write-Host "員工資料：$rowsCsv"
Write-Host "工序彙總：$groupsCsv"
Write-Host "警示清單：$alertsCsv"
Write-Host "HTML 報告：$reportHtml"
Write-Host "人員報告：$personnelHtml"
Write-Host "趨勢模擬資料：$trendCsv"
Write-Host "趨勢模擬報告：$trendHtml"















