# ==========================================================================
#  아산 시트관리팀 - MQ4 PE 과부족 파일 자동 작성 프로그램
#
#  하는 일 (원본 파일은 읽기만 하고, 결과는 새 파일로 저장)
#   1) RPS 생산계획(D0~D12)  -> 고객사계획 2~310행
#   2) 28일 계획(D12~D27)    -> 고객사계획 401~734행 (1열=Serial 120, 2·3열=122, 차종 합산)
#   3) 일일재고 금일재고      -> 재고현황 (같은 행·같은 품목코드만), 기준일(1열 F1) 변경
#   4) 과부족 마이너스 빨간 음영 + [소요량요약] 시트 + [작업기록] 시트
#
#  사용: 같은 폴더의 '과부족_자동화_실행.bat' 더블클릭
# ==========================================================================
param(
    [string]$SourceDir = "",
    [string]$OutDir = "",
    [string]$DailyFile = "MQ4 PE 일일재고현황 10월.xlsx",
    [string]$GapFile = "MQ4 PE 1열 일별과부족현황.xlsx",
    [string]$RpsFile = "MQ4 생산계획.xlsx",
    [string]$PlanFile = "MQ4 자동차 생산계획.xlsx",
    [string]$DaySheet = "",         # 비우면 일일재고의 가장 최근 MM-DD 시트
    [string]$InputDir = "",         # 입고.xlsx / 출하일지.xlsx 가 있는 폴더 (기본: output\입력)
    [string]$Holidays = "2026-11-03,2026-11-04",  # 고객사 휴일 (쉼표로 구분)
    [switch]$KeepDates,             # 켜면 1열 2행 날짜 수식을 그대로 둠 (기본: 토·일·고객사 휴일을 뺀 WORKDAY 수식으로 바꿈)
    # 발주제안 기준값 (품번별로 다르면 입력 폴더의 발주기준.xlsx: PART | 리드타임 | 안전재고일수 | 최소발주량)
    [int]$AvgDays = 20,             # 일평균 소요 = 최근 N개 일일재고 시트 출고 합 ÷ N
    [double]$SafetyDays = 1,        # 안전재고 = 일평균 × 며칠 치
    [int]$LeadTime = 3,             # 권장 발주일 = 첫 부족일 − 리드타임(작업일)
    [int]$Moq = 1,                  # 발주 필요수량은 이 단위로 올림
    [int]$HorizonDays = 28          # 부족 판단 기간 (기준일부터 28일 = D0~D27)
)
$FixDates = -not $KeepDates
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if ($SourceDir -eq "") { $SourceDir = Join-Path (Split-Path -Parent (Split-Path -Parent $here)) "아산시트관리팀 파일" }
if ($OutDir -eq "") { $OutDir = Join-Path (Split-Path -Parent $here) "결과" }
if ($InputDir -eq "") { $InputDir = Join-Path (Split-Path -Parent $here) "입력" }
New-Item -ItemType Directory -Force $OutDir | Out-Null

# --- 상수 -----------------------------------------------------------------
$RPS_FIRST = 2; $RPS_LAST = 310
$BLK_FIRST = 401; $BLK_LAST = 734
$SERIAL = @{ "1FRT" = "120"; "2ND" = "122"; "3RD" = "122" }
$xlUp = -4162; $xlConstants = 2; $xlCellValue = 1; $xlLess = 6
function RGB($r, $g, $b) { return [int]($r + $g * 256 + $b * 65536) }

$log = New-Object System.Collections.Generic.List[string]
function Say([string]$m) { $script:log.Add($m); Write-Host $m }
function Num($v) {
    if ($null -eq $v) { return 0.0 }
    if ($v -is [double] -or $v -is [int]) { return [double]$v }
    $d = 0.0
    if ([double]::TryParse([string]$v, [ref]$d)) { return $d }
    return 0.0
}
function S($v) { if ($null -eq $v) { return "" } else { return ([string]$v).Trim() } }
function ColName([int]$n) { $s = ""; while ($n -gt 0) { $r = ($n - 1) % 26; $s = [char](65 + $r) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; return $s }

# 2차원 배열(1부터) 만들기
function New-Grid([int]$rows, [int]$cols) { $a = [Array]::CreateInstance([object], [int[]]@($rows, $cols), [int[]]@(1, 1)); return , $a }

# 일일재고 데이터 행: '품목코드' 머리글 2행 아래 ~ 'TOTAL' 전
function Get-DataRows($vals, [int]$maxRow) {
    $rows = New-Object System.Collections.Generic.List[int]
    $in = $false; $r = 1
    while ($r -le $maxRow) {
        $a = S ($vals[$r, 1]); $c = S ($vals[$r, 3])
        if ($c -eq "품목코드") { $in = $true; $r++ }
        elseif ($a.ToUpper().Contains("TOTAL")) { $in = $false }
        elseif ($in -and $c -ne "") { $rows.Add($r) }
        $r++
    }
    return , $rows
}

function SheetDate([string]$name, [datetime]$ref) {
    $m = [int]$name.Substring(0, 2); $d = [int]$name.Substring(3, 2)
    $dt = Get-Date -Year $ref.Year -Month $m -Day $d -Hour 0 -Minute 0 -Second 0 -Millisecond 0
    if ($dt -gt $ref.AddDays(60)) { $dt = $dt.AddYears(-1) }
    return $dt.Date
}

$xl = $null; $opened = @()
$startTime = Get-Date
try {
    # 파일 이름이 바뀌어도(예: 10월 → 11월) 가장 최근 파일을 찾음
    # 파일: 전체 경로를 주면 그대로, 이름만 주면 원본 폴더에서 찾음 → 항상 전체 경로로 돌려줌
    function Resolve-File([string]$name, [string]$pattern) {
        if ($name -ne "" -and [IO.Path]::IsPathRooted($name)) { if (Test-Path $name) { return $name } else { throw "파일이 없습니다: $name" } }
        if ($name -ne "" -and (Test-Path (Join-Path $SourceDir $name))) { return (Join-Path $SourceDir $name) }
        $hit = Get-ChildItem -Path $SourceDir -Filter $pattern | Where-Object { $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if ($null -eq $hit) { throw "파일을 찾지 못했습니다: $SourceDir\$name (또는 $pattern)" }
        return $hit.FullName
    }
    $DailyFile = Resolve-File $DailyFile "MQ4 PE 일일재고현황*.xls*"
    $GapFile = Resolve-File $GapFile "MQ4 PE 1열 일별과부족현황*.xls*"
    $RpsFile = Resolve-File $RpsFile "MQ4 생산계획*.xls*"
    $PlanFile = Resolve-File $PlanFile "MQ4 자동차 생산계획*.xls*"
    Say ("  사용 파일: " + ((@($DailyFile, $GapFile, $RpsFile, $PlanFile) | ForEach-Object { Split-Path -Leaf $_ }) -join " / "))
    Say "■ 과부족 자동 작성 시작: $($startTime.ToString('yyyy-MM-dd HH:mm'))"
    Say "  원본 폴더: $SourceDir"

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.AskToUpdateLinks = $false

    # =====================================================================
    # 0) 입고·출고 입력 파일 읽기 (입력\입고.xlsx, 입력\출하일지.xlsx)
    # =====================================================================
    $today = (Get-Date).Date
    $tx = New-Object System.Collections.Generic.List[object]
    foreach ($spec in @(@{ f = "입고.xlsx"; kind = "입고" }, @{ f = "출하일지.xlsx"; kind = "출고" })) {
        $p = Join-Path $InputDir $spec.f
        if (-not (Test-Path $p)) { continue }
        $wbI = $xl.Workbooks.Open($p, 0, $true); $opened += $wbI
        $iv = $wbI.Worksheets.Item(1).UsedRange.Value2
        $nr = $iv.GetUpperBound(0); $nIn = 0
        for ($r = 2; $r -le $nr; $r++) {
            $alc = S ($iv[$r, 2]); if ($alc -eq "") { continue }
            $dRaw = $iv[$r, 1]; $dt = $null
            if ($dRaw -is [double]) { $dt = [datetime]::FromOADate($dRaw).Date } else { try { $dt = ([datetime](S $dRaw)).Date } catch {} }
            $g = (S ($iv[$r, 3])).ToUpper().Replace(" ", "")
            if ($g -match '^([123])/?([CB])$') { $g = "$($Matches[1])/$($Matches[2])" } else { $g = "" }
            $kind = $spec.kind
            if ($kind -eq "입고") { $st = S ($iv[$r, 6]); if ($st -like "*예정*") { $kind = "예정" } elseif ($st -notlike "*완료*") { $kind = "?" } }
            $bad = @()
            if ($null -eq $dt) { $bad += "일자" }; if ($g -eq "") { $bad += "구분(1/C·1/B·2/C·2/B·3/C·3/B)" }; if ($kind -eq "?") { $bad += "상태(입고완료/예정)" }
            if ($bad.Count -gt 0) { Say "   확인 필요: $($spec.f) $r 행 ($alc) - $($bad -join ', ') 불명확 → 반영 안 함"; continue }
            $tx.Add(@{ date = $dt; alc = $alc; g = $g; lh = (Num ($iv[$r, 4])); rh = (Num ($iv[$r, 5])); kind = $kind; src = "$($spec.f) $r 행" })
            $nIn++
        }
        $wbI.Close($false)
        Say "0) $($spec.f): $nIn 줄 읽음"
    }
    $actual = @($tx | Where-Object { $_.kind -ne "예정" })

    # --- 일일재고: 입출고가 있으면 복사본에 날짜 시트 만들고 입력 --------------
    if ($actual.Count -gt 0) {
        $maxD = ($actual | ForEach-Object { $_.date } | Sort-Object | Select-Object -Last 1)
        $dailyOut = Join-Path $OutDir ("MQ4 PE 일일재고현황_자동_" + $maxD.ToString("MMdd") + "_" + (Get-Date).ToString("HHmmss") + ".xlsx")
        Copy-Item $DailyFile $dailyOut
        $wbD = $xl.Workbooks.Open($dailyOut, 0, $false); $opened += $wbD
        $xl.Calculation = -4135
        foreach ($d in ($actual | ForEach-Object { $_.date } | Sort-Object -Unique)) {
            $nm = $d.ToString("MM-dd"); $ws = $null; $prev = $null; $prevD = [datetime]::MinValue
            foreach ($w in $wbD.Worksheets) {
                if ($w.Name -eq $nm) { $ws = $w }
                elseif ($w.Name -match '^\d\d-\d\d$') { $wd = SheetDate $w.Name $today; if ($wd -lt $d -and $wd -gt $prevD) { $prev = $w; $prevD = $wd } }
            }
            if ($null -eq $ws) {
                if ($null -eq $prev) { throw "$nm 시트를 만들 이전 날짜 시트가 없습니다." }
                $prev.Calculate()
                $pv = $prev.Range("A1:AB300").Value2
                $prev.Copy($wbD.Worksheets.Item(1)); $ws = $wbD.Worksheets.Item(1); $ws.Name = $nm
                $f = $ws.Range("A1:X300").Formula
                $nRows = 0; $s1 = 0.0; $s2 = 0.0
                foreach ($r in (Get-DataRows $pv 300)) {
                    for ($c = 0; $c -lt 4; $c++) {
                        if (-not ([string]$f[$r, (9 + $c)]).StartsWith("=")) { $f[$r, (9 + $c)] = $(if ($null -eq $pv[$r, (25 + $c)]) { "" } else { $pv[$r, (25 + $c)] }) }
                        $s1 += Num ($pv[$r, (25 + $c)])
                    }
                    for ($c = 13; $c -le 24; $c++) { if (-not ([string]$f[$r, $c]).StartsWith("=")) { $f[$r, $c] = "" } }
                    $nRows++
                }
                $ws.Range("A1:X300").Formula = $f
                $chk = $ws.Range("I1:L300").Value2
                foreach ($r in (Get-DataRows $pv 300)) { for ($c = 1; $c -le 4; $c++) { $s2 += Num ($chk[$r, $c]) } }
                Say ("0) 일일재고 새 시트 [{0}] ← [{1}]: 시작재고 = 전날 금일재고 ({2}행, 합계 {3:N0} / {4:N0} → {5})" -f $nm, $prev.Name, $nRows, $s1, $s2, $(if ($s1 -eq $s2) { "일치" } else { "불일치! 확인 필요" }))
            }
            else {
                Say "0) 일일재고 [$nm] 시트가 이미 있어 그 시트에 입력합니다 (입력한 칸만 덮어씀)"
                foreach ($w in $wbD.Worksheets) { if ($w.Name -match '^\d\d-\d\d$' -and (SheetDate $w.Name $today) -gt $d) { Say "   확인 필요: 이후 날짜 시트 [$($w.Name)]가 있습니다. 그 시트의 시작재고는 자동으로 바뀌지 않습니다." } }
            }
            # 행 찾기: 블록(1·2·3열)별 품목코드(C) + 공용 ALC(AE~AJ)
            $v = $ws.Range("A1:AJ300").Value2
            $maps = @{}; $blk = 0; $in = $false
            for ($r = 1; $r -le 300; $r++) {
                $a = S ($v[$r, 1]); $c3 = S ($v[$r, 3])
                if ($c3 -eq "품목코드") { $blk++; $maps[$blk] = @{}; $in = $true; $r++; continue }
                if ($a.ToUpper().Contains("TOTAL")) { $in = $false; continue }
                if ($in -and $c3 -ne "" -and -not $maps[$blk].ContainsKey($c3)) { $maps[$blk][$c3] = @($r, "") }
            }
            for ($r = 1; $r -le 300; $r++) {   # 공용 코드
                $b = 0; foreach ($k in $maps.Keys) { foreach ($e in $maps[$k].Values) { if ($e[0] -eq $r) { $b = $k } } }
                if ($b -eq 0) { continue }
                for ($c = 31; $c -le 36; $c++) { $cc = S ($v[$r, $c]); if ($cc -ne "" -and -not $maps[$b].ContainsKey($cc)) { $maps[$b][$cc] = @($r, (S ($v[$r, 3]))) } }
            }
            $f = $ws.Range("A1:X300").Formula
            $sum = @{}; $sIn = 0.0
            foreach ($t in ($actual | Where-Object { $_.date -eq $d })) {
                $b = [int]$t.g.Substring(0, 1)
                if (-not $maps.ContainsKey($b) -or -not $maps[$b].ContainsKey($t.alc)) { Say "   확인 필요: $($t.src) $($t.alc) ($($t.g)) - $b 열 일일재고에 없는 품목코드 → 반영 안 함"; continue }
                $hit = $maps[$b][$t.alc]; $row = $hit[0]
                if ($hit[1] -ne "") { Say "   참고: $($t.alc) 는 공용코드 → 대표 품목 $($hit[1]) ($row 행)에 반영" }
                $base = $(if ($t.kind -eq "출고") { 17 } else { 13 }) + $(if ($t.g.EndsWith("B")) { 2 } else { 0 })
                foreach ($side in @(@(0, $t.lh), @(1, $t.rh))) {
                    if ($side[1] -eq 0) { continue }
                    $key = "$row,$($base + $side[0])"; $sum[$key] = (Num $sum[$key]) + $side[1]; $sIn += $side[1]
                }
            }
            $sOut = 0.0
            foreach ($key in $sum.Keys) {
                $rc = $key.Split(','); $r = [int]$rc[0]; $c = [int]$rc[1]
                $old = [string]$f[$r, $c]
                if ($old.StartsWith("=")) { Say "   확인 필요: [$nm] $(ColName $c)$r 칸은 수식이라 입력하지 않음"; continue }
                if ($old -ne "" -and (Num $old) -ne 0 -and (Num $old) -ne $sum[$key]) { Say "   참고: [$nm] $(ColName $c)$r 기존 $old → $($sum[$key]) 로 덮어씀" }
                $f[$r, $c] = $sum[$key]; $sOut += $sum[$key]
            }
            $ws.Range("A1:X300").Formula = $f
            $ws.Calculate()
            Say ("0) [{0}] 입고·출고 입력: 파일 수량 {1:N0} / 입력한 수량 {2:N0} → {3}" -f $nm, $sIn, $sOut, $(if ($sIn -eq $sOut) { "일치" } else { "차이 있음 - 위 확인 필요 참고" }))
        }
        Say "   일일재고 결과 파일: $dailyOut"
    }
    else {
        $wbD = $xl.Workbooks.Open($DailyFile, 0, $true); $opened += $wbD
    }
    $plannedIn = @($tx | Where-Object { $_.kind -eq "예정" })
    $wsDay = $null; $dayDate = [datetime]::MinValue
    foreach ($ws in $wbD.Worksheets) {
        if ($ws.Name -match '^\d\d-\d\d$') {
            $d = SheetDate $ws.Name $today
            if ($DaySheet -ne "") { if ($ws.Name -eq $DaySheet) { $wsDay = $ws; $dayDate = $d } }
            elseif ($d -gt $dayDate) { $wsDay = $ws; $dayDate = $d }
        }
    }
    if ($null -eq $wsDay) { throw "일일재고현황에서 날짜 시트(MM-DD)를 찾지 못했습니다." }
    Say "  기준 일일재고 시트: [$($wsDay.Name)]  ($($dayDate.ToString('yyyy-MM-dd ddd')))"

    # --- 결과 파일: 과부족 원본을 복사해서 엶 -----------------------------
    $outName = "MQ4 PE 1열 일별과부족현황_자동_" + $dayDate.ToString("MMdd") + ".xlsx"
    $outPath = Join-Path $OutDir $outName
    if (Test-Path $outPath) { $outPath = Join-Path $OutDir ("MQ4 PE 1열 일별과부족현황_자동_" + $dayDate.ToString("MMdd") + "_" + (Get-Date).ToString("HHmmss") + ".xlsx") }
    Copy-Item $GapFile $outPath
    $wbG = $xl.Workbooks.Open($outPath, 0, $false); $opened += $wbG
    $xl.Calculation = -4135   # 수동 계산
    $wsPlan = $wbG.Worksheets.Item("고객사계획")
    $wsStock = $wbG.Worksheets.Item("재고현황")
    $ws1 = $wbG.Worksheets.Item("1열")

    # =====================================================================
    # 1) RPS 생산계획 -> 고객사계획 A2:BR
    # =====================================================================
    $wbR = $xl.Workbooks.Open($RpsFile, 0, $true); $opened += $wbR
    $src = $wbR.Worksheets.Item("생산계획")
    $lastR = $src.Cells($src.Rows.Count, 3).End($xlUp).Row
    $n = $lastR - 1
    if ($n -lt 1) { throw "RPS 생산계획 시트가 비어 있습니다." }
    if ($n -gt ($RPS_LAST - $RPS_FIRST + 1)) { throw "RPS 행 수($n)가 고객사계획 영역(2~$RPS_LAST 행)보다 많습니다." }
    $data = $src.Range("A2:BR$lastR").Value2
    try { $wsPlan.Range("A$($RPS_FIRST):BR$($RPS_LAST)").SpecialCells($xlConstants).ClearContents() | Out-Null } catch {}
    $wsPlan.Range("A$($RPS_FIRST)").Resize($n, 70).Value2 = $data
    $chk = $wsPlan.Range("A$($RPS_FIRST)").Resize($n, 70).Value2
    $sSrc = 0.0; $sDst = 0.0
    for ($i = 1; $i -le $n; $i++) { $sSrc += (Num ($data[$i, 17])) + (Num ($data[$i, 28])); $sDst += (Num ($chk[$i, 17])) + (Num ($chk[$i, 28])) }
    Say "1) RPS 생산계획: $n 행 → 고객사계획 2~$($n+1)행"
    Say ("   대조: D0+D1 합계 원본 {0:N0} / 결과 {1:N0} → {2}" -f $sSrc, $sDst, $(if ($sSrc -eq $sDst) { "일치" } else { "불일치! 확인 필요" }))

    # =====================================================================
    # 2) 28일 계획 -> 고객사계획 401~734행
    # =====================================================================
    $wbP = $xl.Workbooks.Open($PlanFile, 0, $true); $opened += $wbP
    $src = $wbP.Worksheets.Item("28일 계획")
    $lastR = $src.Cells($src.Rows.Count, 9).End($xlUp).Row
    $v = $src.Range("A1:AY$lastR").Value2
    $agg = [ordered]@{}; $used = 0; $skip = 0; $sSrc = 0.0
    for ($r = 3; $r -le $lastR; $r++) {
        if ((S ($v[$r, 2])) -ne "MQ4") { continue }
        $alc = S ($v[$r, 9]); if ($alc -eq "") { continue }
        $yeol = (S ($v[$r, 3])).ToUpper(); $ser = S ($v[$r, 6])
        if ($ser -match '^\d+\.0+$') { $ser = $ser.Split('.')[0] }
        if (-not $SERIAL.ContainsKey($yeol) -or $SERIAL[$yeol] -ne $ser) { $skip++; continue }
        if (-not $agg.Contains($alc)) { $agg[$alc] = @{ d = (New-Object double[] 16); cl = 0.0; co = 0.0; cp = 0.0; cq = 0.0; reg = (S ($v[$r, 51])) } }
        $rec = $agg[$alc]
        for ($k = 0; $k -lt 16; $k++) { $x = Num ($v[$r, (26 + $k)]); $rec.d[$k] += $x; $sSrc += $x }
        $rec.cl += Num ($v[$r, 43]); $rec.co += Num ($v[$r, 46]); $rec.cp += Num ($v[$r, 47]); $rec.cq += Num ($v[$r, 48])
        if ($rec.reg -eq "") { $rec.reg = S ($v[$r, 51]) }
        $used++
    }
    $cnt = $agg.Count
    if ($cnt -gt ($BLK_LAST - $BLK_FIRST + 1)) { throw "28일 계획 ALC 수($cnt)가 영역($BLK_FIRST~$BLK_LAST 행)보다 많습니다." }
    try { $wsPlan.Range("B$($BLK_FIRST):C$($BLK_LAST)").ClearContents() | Out-Null } catch {}
    try { $wsPlan.Range("BU$($BLK_FIRST):CS$($BLK_LAST)").SpecialCells($xlConstants).ClearContents() | Out-Null } catch {}
    $gC = New-Grid $cnt 1; $gV = New-Grid $cnt 25   # BU(73)..CS(97)
    $i = 1; $sDst = 0.0
    foreach ($alc in $agg.Keys) {
        $rec = $agg[$alc]; $gC[$i, 1] = $alc
        for ($k = 0; $k -lt 16; $k++) { if ($rec.d[$k] -ne 0) { $gV[$i, ($k + 1)] = $rec.d[$k] }; $sDst += $rec.d[$k] }
        if ($rec.cl -ne 0) { $gV[$i, 18] = $rec.cl }   # CL 당월 확정
        if ($rec.co -ne 0) { $gV[$i, 21] = $rec.co }   # CO 미반영
        if ($rec.cp -ne 0) { $gV[$i, 22] = $rec.cp }   # CP 오더
        if ($rec.cq -ne 0) { $gV[$i, 23] = $rec.cq }   # CQ 합계
        $gV[$i, 25] = $rec.reg                          # CS 지역
        $i++
    }
    $endR = $BLK_FIRST + $cnt - 1
    $wsPlan.Range("B$($BLK_FIRST):B$endR").Formula = "=LEFT(C$BLK_FIRST,1)"
    $wsPlan.Range("C$($BLK_FIRST):C$endR").Value2 = $gC
    $wsPlan.Range("BU$($BLK_FIRST):CS$endR").Value2 = $gV
    Say "2) 28일 계획: ALC $cnt 개 → 고객사계획 $BLK_FIRST~$endR 행"
    Say "   사용 $used 줄 / 다른 Code Serial이라 제외 $skip 줄 (1열=120, 2·3열=122, 차종 합산)"
    Say ("   대조: D12~D27 합계 원본(사용 줄) {0:N0} / 결과 {1:N0} → {2}" -f $sSrc, $sDst, $(if ($sSrc -eq $sDst) { "일치" } else { "불일치! 확인 필요" }))

    # =====================================================================
    # 3) 금일재고 -> 재고현황 E:H
    # =====================================================================
    $dv = $wsDay.Range("A1:AB300").Value2
    $rows = Get-DataRows $dv 300
    $sv = $wsStock.Range("A1:C300").Value2
    $sf = $wsStock.Range("E1:H300").Formula
    $ok = 0; $mis = 0; $fx = 0; $sSrc = 0.0; $sDst = 0.0
    foreach ($r in $rows) {
        $cD = S ($dv[$r, 3]); $cS = S ($sv[$r, 3])
        if ($cD -ne $cS) { $mis++; Say "   확인 필요: $r 행 품목코드 다름 (일일재고 $cD / 재고현황 $cS) → 옮기지 않음"; continue }
        for ($c = 0; $c -lt 4; $c++) {
            $cur = [string]$sf[$r, (1 + $c)]
            if ($cur.StartsWith("=")) { $fx++; continue }
            $val = $dv[$r, (25 + $c)]
            if ($null -eq $val) { $sf[$r, (1 + $c)] = "" } else { $sf[$r, (1 + $c)] = $val }
            $sSrc += Num $val
        }
        $ok++
    }
    $wsStock.Range("E1:H300").Formula = $sf
    $chk = $wsStock.Range("E1:H300").Value2
    foreach ($r in $rows) { if ((S ($dv[$r, 3])) -eq (S ($sv[$r, 3]))) { for ($c = 1; $c -le 4; $c++) { if (-not ([string]$sf[$r, $c]).StartsWith("=")) { $sDst += Num ($chk[$r, $c]) } } } }
    $ws1.Range("F1").Value2 = $dayDate.ToOADate()
    # 1열 D1~D11 날짜: 고정 +1/+3 수식 대신 근무일(토·일 제외) 수식으로
    $nFix = 0
    if ($FixDates) { for ($c = 14; $c -le 44; $c += 3) {
        $cell = $ws1.Cells(2, $c)
        $hol = @($Holidays.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" } | ForEach-Object { [int]([datetime]$_).ToOADate() })
        $want = "=WORKDAY(" + (ColName ($c - 3)) + "2,1" + $(if ($hol.Count -gt 0) { ",{" + ($hol -join ",") + "}" } else { "" }) + ")"
        if ($cell.HasFormula -and $cell.Formula -ne $want) { $cell.Formula = $want; $nFix++ }
    } }
    if ($nFix -gt 0) { Say "   1열 2행 날짜 수식 $nFix 개를 근무일 기준(WORKDAY)으로 바꿈 → 토·일·고객사 휴일($Holidays) 제외" }
    Say "3) 재고: [$($wsDay.Name)] 금일재고 → 재고현황  옮긴 행 $ok / 코드 달라 건너뛴 행 $mis"
    Say ("   대조: 금일재고 합계 {0:N0} / 재고현황 합계 {1:N0} → {2}" -f $sSrc, $sDst, $(if ($sSrc -eq $sDst) { "일치" } else { "불일치! 확인 필요" }))
    if ($fx -gt 0) { Say "   확인 필요: 재고현황에 수식이 있어 건드리지 않은 칸 $fx 개" }
    Say "   기준일: 1열 F1 = $($dayDate.ToString('yyyy-MM-dd ddd'))"

    # =====================================================================
    # 3-2) 입고 예정 -> 1·2·3열 '생산' 칸 (해당 날짜)
    # =====================================================================
    if ($plannedIn.Count -gt 0) {
        $sIn = 0.0; $sOut = 0.0
        foreach ($t in $plannedIn) {
            $sh = $wbG.Worksheets.Item("$($t.g.Substring(0,1))열"); $sh.Calculate()
            $lr = $sh.Cells($sh.Rows.Count, 8).End($xlUp).Row
            $hv = $sh.Range("A1:DL3").Value2
            $col = 0
            for ($c = 11; $c -le 116; $c++) { $h = S ($hv[3, $c]); if (($h -eq "생산" -or $h -eq "셍신") -and [math]::Round((Num ($hv[2, $c]))) -eq $t.date.ToOADate()) { $col = $c; break } }
            $sIn += $t.lh + $t.rh
            if ($col -eq 0) { Say "   확인 필요: $($t.src) $($t.alc) 입고예정일 $($t.date.ToString('MM/dd'))이 $($sh.Name) 날짜 칸에 없음 → 반영 안 함"; continue }
            $gv = $sh.Range("A1:G$lr").Value2
            $start = 0
            for ($r = 4; $r -le $lr; $r++) { if ((S ($gv[$r, 4])) -eq $t.alc) { $start = $r; break } }
            if ($start -eq 0) { Say "   확인 필요: $($t.src) $($t.alc) - $($sh.Name) 시트에 없는 ALC → 반영 안 함"; continue }
            foreach ($side in @(@("LH", $t.lh), @("RH", $t.rh))) {
                if ($side[1] -eq 0) { continue }
                $row = 0
                for ($r = $start; $r -le [math]::Min($lr, $start + 12); $r++) {
                    if ($r -gt $start -and (S ($gv[$r, 4])) -ne "") { break }
                    if ((S ($gv[$r, 6])) -eq $t.g -and (S ($gv[$r, 7])) -eq $side[0]) { $row = $r; break }
                }
                if ($row -eq 0) { Say "   확인 필요: $($t.alc) $($t.g) $($side[0]) 행을 $($sh.Name)에서 찾지 못함"; continue }
                $cell = $sh.Cells($row, $col)
                if ($cell.HasFormula) { Say "   확인 필요: $($sh.Name) $(ColName $col)$row 칸은 수식이라 입력하지 않음"; continue }
                $old = $cell.Value2
                if ($null -ne $old -and (Num $old) -ne 0 -and (Num $old) -ne $side[1]) { Say "   참고: $($sh.Name) $(ColName $col)$row 기존 $old → $($side[1]) 로 덮어씀" }
                $cell.Value2 = $side[1]; $sOut += $side[1]
            }
        }
        Say ("3-2) 입고 예정 → '생산' 칸: 파일 수량 {0:N0} / 입력한 수량 {1:N0} → {2}" -f $sIn, $sOut, $(if ($sIn -eq $sOut) { "일치" } else { "차이 있음 - 위 확인 필요 참고" }))
    }

    $xl.CalculateFull()

    # 날짜 점검
    $hdr = $ws1.Range("A2:AT2").Value2; $wk = @()
    for ($c = 11; $c -le 44; $c += 3) { $x = Num ($hdr[1, $c]); if ($x -gt 40000) { $dt = [datetime]::FromOADate($x); if ($dt.DayOfWeek -in @('Saturday', 'Sunday')) { $wk += "$(ColName $c)2=$($dt.ToString('MM/dd ddd'))" } } }
    if ($wk.Count -gt 0) { Say "   확인 필요: 1열 D0~D11 날짜 중 주말 → $($wk -join ', ')  (2행 날짜 수식 +1/+3 확인)" } else { Say "   1열 D0~D11 날짜에 주말 없음" }

    # =====================================================================
    # 3-3) 고객사 계획 변동 (직전 과부족 파일 대비)
    #   '계획' 칸: 늘면 파랑, 줄면 주황 / 직전 파일에 없던 행은 D~H 초록
    #   직전 값은 숨긴 시트 '자동_전일_1열' 등에 같은 칸 위치로 저장 → 조건부 서식이 비교
    #   (다음 날 이 결과 파일을 원본으로 쓰면 그날 기준으로 다시 비교)
    # =====================================================================
    $names = @(); foreach ($n0 in $wbG.Names) { $names += $n0.Name }
    $wbPrev = $xl.Workbooks.Open($GapFile, 0, $true); $opened += $wbPrev
    function Get-PlanMap($ws, $vals, $lastR) {
        # 계획 칸: 3행 '계획', 날짜 = 2행 바로 앞 칸.  구역(본표 K~AW / KMC 표) 따로
        $cols = @(); for ($c = 11; $c -le 116; $c++) { if ((S ($vals[3, $c])) -eq "계획") { $hd = [math]::Round((Num ($vals[2, ($c - 1)]))); if ($hd -gt 40000) { $cols += , @($c, $hd, $(if ($c -le 49) { "M" } else { "K" })) } } }
        $rows = @{}; $alc = ""; $occ = @{}
        for ($r = 4; $r -le $lastR; $r++) {
            $part = S ($vals[$r, 8]); if ($part -eq "" -or $part -eq "NO.") { continue }
            if ((S ($vals[$r, 4])) -ne "") { $alc = S ($vals[$r, 4]) }
            # 품번 행만 (구분 1/C·1/B…, LH/RH). 아래쪽 요약·참고 표는 제외
            if ((S ($vals[$r, 6])).Replace(" ", "") -notmatch '^[123]/?[CB]$' -or (S ($vals[$r, 7])) -notmatch '^(LH|RH)$') { continue }
            $k0 ="$alc|$(S ($vals[$r, 6]))|$(S ($vals[$r, 7]))|$part"; $occ[$k0] = 1 + (Num $occ[$k0])
            $rows["$k0|$($occ[$k0])"] = $r
        }
        return @{ cols = $cols; rows = $rows }
    }
    $chg = New-Object System.Collections.Generic.List[object]
    $nNewRows = 0; $sumOld = 0.0; $sumNew = 0.0; $sumDiff = 0.0; $nCmp = 0
    foreach ($shName in @("1열", "2열", "3열")) {
        $ws = $wbG.Worksheets.Item($shName); $pw = $wbPrev.Worksheets.Item($shName)
        $lastR = $ws.Cells($ws.Rows.Count, 8).End($xlUp).Row; $pLast = $pw.Cells($pw.Rows.Count, 8).End($xlUp).Row
        $nv = $ws.Range("A1:DL$lastR").Value2; $pv = $pw.Range("A1:DL$pLast").Value2
        $nm = Get-PlanMap $ws $nv $lastR; $pm = Get-PlanMap $pw $pv $pLast
        $pDate = @{}; foreach ($pc in $pm.cols) { $kk = "$($pc[2])|$($pc[1])"; if (-not $pDate.ContainsKey($kk)) { $pDate[$kk] = $pc[0] } }
        $hidName = "자동_전일_$shName"; $hid = $null; foreach ($w in $wbG.Worksheets) { if ($w.Name -eq $hidName) { $hid = $w } }
        if ($null -eq $hid) { $hid = $wbG.Worksheets.Add([Type]::Missing, $wbG.Worksheets.Item($wbG.Worksheets.Count)); $hid.Name = $hidName }
        $hid.Cells.Clear() | Out-Null
        $hg = New-Grid $lastR 116
        $hg[1, 1] = "직전 과부족 파일($(Split-Path -Leaf $GapFile))의 계획 값 - 자동화가 비교용으로 씀. 수정하지 마세요."
        foreach ($key in $nm.rows.Keys) {
            $r = $nm.rows[$key]
            if (-not $pm.rows.ContainsKey($key)) { $hg[$r, 8] = "신규"; $nNewRows++; $chg.Add(@($shName, $key.Split('|')[0], $key.Split('|')[1], $key.Split('|')[2], $key.Split('|')[3], $null, $null, $null, $null, "신규 행")); continue }
            $pr = $pm.rows[$key]
            foreach ($nc in $nm.cols) {
                $kk = "$($nc[2])|$($nc[1])"; if (-not $pDate.ContainsKey($kk)) { continue }
                $old = Num ($pv[$pr, $pDate[$kk]]); $new = Num ($nv[$r, $nc[0]])
                $hg[$r, $nc[0]] = $old; $nCmp++
                $sumOld += $old; $sumNew += $new
                if ($old -ne $new) {
                    $sumDiff += ($new - $old)
                    if ($nc[2] -eq "M" -or -not $pDate.ContainsKey("M|$($nc[1])")) { $chg.Add(@($shName, $key.Split('|')[0], $key.Split('|')[1], $key.Split('|')[2], $key.Split('|')[3], $nc[1], $old, $new, ($new - $old), $(if ($new -gt $old) { "증가" } else { "감소" }))) }
                }
            }
        }
        $hid.Range("A1").Resize($lastR, 116).Value2 = $hg
        $hid.Visible = 0
        # 조건부 서식 (처음 한 번만)
        $flag = "자동화_변동_" + $ws.Index
        if ($names -notcontains $flag -and $nm.cols.Count -gt 0) {
            $ref = "INDIRECT(""'$hidName'!RC"",FALSE)"
            $chunks = @(); $cur = ""
            foreach ($nc in $nm.cols) { $a = "$(ColName $nc[0])4:$(ColName $nc[0])$lastR"; if ($cur -ne "" -and ($cur.Length + $a.Length + 1) -gt 240) { $chunks += $cur; $cur = $a } elseif ($cur -eq "") { $cur = $a } else { $cur = "$cur,$a" } }
            if ($cur -ne "") { $chunks += $cur }
            foreach ($addr in $chunks) {
                $f1 = $ws.Range($addr).FormatConditions.Add(2, [Type]::Missing, "=AND(ISNUMBER($ref),N(INDIRECT(""RC"",FALSE))>$ref)")
                $f1.Interior.Color = RGB 189 215 238; $f1.Font.Color = RGB 31 78 121
                $f2 = $ws.Range($addr).FormatConditions.Add(2, [Type]::Missing, "=AND(ISNUMBER($ref),N(INDIRECT(""RC"",FALSE))<$ref)")
                $f2.Interior.Color = RGB 248 203 173; $f2.Font.Color = RGB 131 60 12
            }
            $f3 = $ws.Range("D4:H$lastR").FormatConditions.Add(2, [Type]::Missing, "=INDIRECT(""'$hidName'!R""&ROW()&""C8"",FALSE)=""신규""")
            $f3.Interior.Color = RGB 198 239 206
            $wbG.Names.Add($flag, "=TRUE") | Out-Null
        }
    }
    # 변동 목록 시트
    $cw = $null; foreach ($w in $wbG.Worksheets) { if ($w.Name -eq "자동_계획변동") { $cw = $w } }
    if ($null -eq $cw) { $cw = $wbG.Worksheets.Add($wbG.Worksheets.Item(1)); $cw.Name = "자동_계획변동" }
    $cw.Cells.Clear() | Out-Null
    $cw.Range("A1").Value2 = "고객사 계획 변동: 직전 과부족 파일($(Split-Path -Leaf $GapFile)) 대비  (파랑 = 증가, 주황 = 감소, 초록 = 신규 행)"
    $cw.Range("A1").Font.Bold = $true
    $headC = @("열", "ALC CODE", "구분", "LH/RH", "PART", "날짜", "직전 계획", "오늘 계획", "증감", "구분")
    $sortedC = @($chg | Sort-Object { $_[0] }, { if ($null -eq $_[5]) { 0 } else { $_[5] } })
    $gC = New-Grid ($sortedC.Count + 1) 10
    for ($c = 0; $c -lt 10; $c++) { $gC[1, ($c + 1)] = $headC[$c] }
    for ($i = 0; $i -lt $sortedC.Count; $i++) { for ($c = 0; $c -lt 10; $c++) { $gC[($i + 2), ($c + 1)] = $sortedC[$i][$c] } }
    $cw.Range("A2").Resize($sortedC.Count + 1, 10).Value2 = $gC
    $cw.Range("A2:J2").Font.Bold = $true; $cw.Range("A2:J2").Interior.Color = RGB 217 225 242
    if ($sortedC.Count -gt 0) {
        $cw.Range("F3:F$($sortedC.Count + 2)").NumberFormat = "mm/dd(aaa)"
        $cf = $cw.Range("A3:J$($sortedC.Count + 2)").FormatConditions
        $x1 = $cf.Add(2, [Type]::Missing, "=`$J3=""증가"""); $x1.Interior.Color = RGB 189 215 238
        $x2 = $cf.Add(2, [Type]::Missing, "=`$J3=""감소"""); $x2.Interior.Color = RGB 248 203 173
        $x3 = $cf.Add(2, [Type]::Missing, "=`$J3=""신규 행"""); $x3.Interior.Color = RGB 198 239 206
        $cw.Range("A2").AutoFilter() | Out-Null
    }
    $cw.Columns("A:J").AutoFit() | Out-Null
    $nUp = @($chg | Where-Object { $_[9] -eq "증가" }).Count; $nDn = @($chg | Where-Object { $_[9] -eq "감소" }).Count
    Say ("3-3) 계획 변동 (직전 과부족 파일 대비): 증가 {0} 칸 / 감소 {1} 칸 / 신규 행 {2} 개  (비교한 칸 {3:N0})" -f $nUp, $nDn, $nNewRows, $nCmp)
    Say ("   대조: 오늘 계획 합 {0:N0} − 직전 계획 합 {1:N0} = {2:N0} / 변동 합 {3:N0} → {4}" -f $sumNew, $sumOld, ($sumNew - $sumOld), $sumDiff, $(if ([math]::Abs(($sumNew - $sumOld) - $sumDiff) -lt 1e-6) { "일치" } else { "불일치! 확인 필요" }))

    # =====================================================================
    # 4) 음영 + 소요량요약
    # =====================================================================
    $names = @(); foreach ($nm in $wbG.Names) { $names += $nm.Name }
    $sum = New-Object System.Collections.Generic.List[object]
    foreach ($shName in @("1열", "2열", "3열")) {
        $ws = $wbG.Worksheets.Item($shName)
        $lastR = $ws.Cells($ws.Rows.Count, 8).End($xlUp).Row
        $vals = $ws.Range("A1:" + (ColName 330) + $lastR).Value2
        $gapCols = @(); for ($c = 11; $c -le 120; $c++) { if ((S ($vals[3, $c])) -eq "과부족") { $gapCols += $c } }
        $flag = "자동화_음영_" + $ws.Index
        if ($names -notcontains $flag -and $gapCols.Count -gt 0) {
            # 과부족 열들에 '값 < 0' 규칙 (주소 문자열 255자 제한 때문에 묶음으로 나눠 추가)
            $c1 = $gapCols[0]; $c2 = $gapCols[$gapCols.Count - 1]
            $chunks = @(); $cur = ""
            foreach ($c in $gapCols) {
                $a = "$(ColName $c)4:$(ColName $c)$lastR"
                if (($cur.Length + $a.Length + 1) -gt 240) { $chunks += $cur; $cur = $a } elseif ($cur -eq "") { $cur = $a } else { $cur = "$cur,$a" }
            }
            if ($cur -ne "") { $chunks += $cur }
            foreach ($addr in $chunks) {
                $fc = $ws.Range($addr).FormatConditions.Add($xlCellValue, $xlLess, "=0")
                $fc.Interior.Color = RGB 255 199 206; $fc.Font.Color = RGB 156 0 6; $fc.Font.Bold = $true
                $fc.SetFirstPriority() | Out-Null
            }
            $wbG.Names.Add($flag, "=TRUE") | Out-Null
            Say "4) $shName : 과부족 마이너스 빨간 음영 규칙 추가 ($($gapCols.Count)개 열, $(ColName $c1)~$(ColName $c2))"
        }
        $monthCol = 0; for ($c = 1; $c -le 330; $c++) { if ((S ($vals[2, $c])).Contains("월간소요")) { $monthCol = $c; break } }
        $alc = ""; $spec = ""
        for ($r = 4; $r -le $lastR; $r++) {
            $part = S ($vals[$r, 8])
            if ($part -eq "" -or $part -eq "NO.") { continue }
            if ((S ($vals[$r, 4])) -ne "") { $alc = S ($vals[$r, 4]); $spec = S ($vals[$r, 5]) }
            $stock = Num ($vals[$r, 10]); $d0 = Num ($vals[$r, 12])
            $wkSum = 0.0; for ($i = 0; $i -le 4; $i++) { $wkSum += Num ($vals[$r, (12 + $i * 3)]) }
            $tot = 0.0; for ($i = 0; $i -le 11; $i++) { $tot += Num ($vals[$r, (12 + $i * 3)]) }
            $mo = $null; if ($monthCol -gt 0) { $mo = Num ($vals[$r, $monthCol]) }
            $fDate = $null; $fVal = $null
            foreach ($c in $gapCols) {
                $x = $vals[$r, $c]
                if ($x -is [double] -and $x -lt 0) { $fVal = $x; $hd = Num ($vals[2, ($c - 2)]); if ($hd -gt 40000) { $fDate = $hd }; break }
            }
            $days = $null; if ($wkSum -gt 0) { $days = [math]::Round($stock / ($wkSum / 5), 1) }
            $sum.Add(@($shName, $alc, $spec, (S ($vals[$r, 6])), (S ($vals[$r, 7])), $part, $stock, $d0, $wkSum, $tot, $mo, $days, $fDate, $fVal))
        }
    }
    # 소요량요약 시트
    $out = $null; foreach ($ws in $wbG.Worksheets) { if ($ws.Name -eq "소요량요약") { $out = $ws } }
    if ($null -eq $out) { $out = $wbG.Worksheets.Add([Type]::Missing, $wbG.Worksheets.Item($wbG.Worksheets.Count)); $out.Name = "소요량요약" }
    $out.Cells.Clear() | Out-Null
    $out.Range("A1").Value2 = "소요량 요약 (기준일 $($dayDate.ToString('yyyy-MM-dd')), 작성 $((Get-Date).ToString('yyyy-MM-dd HH:mm')))  ※ 발주 판단은 담당자가 합니다"
    $out.Range("A1").Font.Bold = $true
    $head = @("열", "ALC CODE", "사양", "구분", "LH/RH", "PART", "현재 재고", "일간 소요(D0)", "주간 소요(D0~D4)", "D0~D11 계획 합", "월간 소요(기존 파일)", "재고÷일평균(일)", "첫 부족 예상일", "그날 과부족")
    $g = New-Grid ($sum.Count + 1) 14
    for ($c = 0; $c -lt 14; $c++) { $g[1, ($c + 1)] = $head[$c] }
    $short = 0; $shortRows = @()
    for ($i = 0; $i -lt $sum.Count; $i++) {
        for ($c = 0; $c -lt 14; $c++) { $g[($i + 2), ($c + 1)] = $sum[$i][$c] }
        if ($null -ne $sum[$i][13]) { $short++; $shortRows += ($i + 3) }
    }
    $out.Range("A2").Resize($sum.Count + 1, 14).Value2 = $g
    $out.Range("A2:N2").Font.Bold = $true; $out.Range("A2:N2").Interior.Color = RGB 217 225 242
    $out.Range("M3:M$($sum.Count + 2)").NumberFormat = "mm/dd(aaa)"
    foreach ($rr in $shortRows) { $out.Range("A$($rr):N$($rr)").Interior.Color = RGB 255 199 206 }
    $out.Columns("A:N").AutoFit() | Out-Null; $out.Columns("C").ColumnWidth = 40
    $out.Range("A2").AutoFilter() | Out-Null
    Say "4) 소요량요약: $($sum.Count)개 품번 / 부족 예상 $short 개 (빨간 행)"
    Say "   일간 = D0 계획, 주간 = D0~D4 계획 합(5근무일), 월간 = 기존 '월간소요' 열"

    # =====================================================================
    # 5) 발주제안 (앱스스크립트 버전과 같은 규칙)
    #   일평균 = 최근 N개 일일재고 시트(기준일 이하) 출고(Q~T) 합 ÷ N  (열·품목코드·C/B·LH/RH 별, 공용 ALC는 대표 품목)
    #   안전재고 = 올림(일평균 × 안전재고일수),  최저 잔량 = 과부족 D0~D11 최소값
    #   권장 발주일 = 첫 부족일 − 리드타임(작업일, 토·일·휴일 제외),  필요수량 = 안전재고 − 최저 잔량 (최소발주량 단위 올림)
    #   상태: 긴급(부족 + 권장 발주일 ≤ 기준일) / 발주필요(부족) / 검토(부족 없음, 안전재고 미만) / 정상
    # =====================================================================
    $holSet = @{}; foreach ($h in $Holidays.Split(',')) { $h = $h.Trim(); if ($h -ne "") { $holSet[([datetime]$h).ToString("yyyy-MM-dd")] = 1 } }
    function Add-Workdays([datetime]$d, [int]$n) {
        $x = $d.Date; $step = $(if ($n -lt 0) { -1 } else { 1 }); $left = [math]::Abs($n)
        while ($left -gt 0) { $x = $x.AddDays($step); if ($x.DayOfWeek -ne 'Saturday' -and $x.DayOfWeek -ne 'Sunday' -and -not $holSet.ContainsKey($x.ToString("yyyy-MM-dd"))) { $left-- } }
        return $x
    }
    # 품번별 기준
    $rules = @{}
    $rp = Join-Path $InputDir "발주기준.xlsx"
    if (Test-Path $rp) {
        $wbI = $xl.Workbooks.Open($rp, 0, $true); $opened += $wbI
        $iv = $wbI.Worksheets.Item(1).UsedRange.Value2
        for ($r = 2; $r -le $iv.GetUpperBound(0); $r++) {
            $p = S ($iv[$r, 1]); if ($p -eq "") { continue }
            $rules[$p] = @{ lt = $(if ((S ($iv[$r, 2])) -eq "") { $null } else { Num ($iv[$r, 2]) }); sd = $(if ((S ($iv[$r, 3])) -eq "") { $null } else { Num ($iv[$r, 3]) }); moq = $(if ((S ($iv[$r, 4])) -eq "") { $null } else { Num ($iv[$r, 4]) }) }
        }
        $wbI.Close($false)
        Say "5) 발주기준.xlsx: 품번별 기준 $($rules.Count) 개 적용"
    }
    # 최근 N개 일일재고 시트 출고 합
    $recent = @()
    foreach ($w in $wbD.Worksheets) { if ($w.Name -match '^\d\d-\d\d$') { $wd = SheetDate $w.Name $today; if ($wd -le $dayDate) { $recent += [pscustomobject]@{ w = $w; d = $wd } } } }
    $recent = @($recent | Sort-Object d -Descending | Select-Object -First $AvgDays)
    $N = $recent.Count
    $outSum = @{}; $alias = @{}
    foreach ($o in $recent) {
        $v = $o.w.Range("A1:AJ300").Value2; $blk = 0; $in = $false
        for ($r = 1; $r -le 300; $r++) {
            $a = (S ($v[$r, 1])).ToUpper(); $main = S ($v[$r, 3])
            if ($main -eq "품목코드") { $blk++; $in = $true; $r++; continue }
            if ($a.Contains("TOTAL")) { $in = $false; continue }
            if (-not $in -or $main -eq "") { continue }
            foreach ($t in @(@("C", "LH", 17), @("C", "RH", 18), @("B", "LH", 19), @("B", "RH", 20))) {
                $k = "$blk|$main|$($t[0])|$($t[1])"; $outSum[$k] = (Num $outSum[$k]) + (Num ($v[$r, $t[2]]))
            }
            for ($c = 31; $c -le 36; $c++) { $cc = S ($v[$r, $c]); if ($cc -ne "" -and $cc -ne $main) { $alias["$blk|$cc"] = $main } }
        }
    }
    Say ("5) 일평균 소요: 최근 {0}개 일일재고 시트({1}~{2}) 출고 합 ÷ {0}" -f $N, $recent[$N - 1].w.Name, $recent[0].w.Name)
    if ($N -lt $AvgDays) { Say "   확인 필요: 일일재고 시트가 $N 개뿐이라 $AvgDays 일 평균 대신 $N 일 평균" }

    $prop = New-Object System.Collections.Generic.List[object]
    $prio = @{ "긴급" = 0; "발주필요" = 1; "검토" = 2; "정상" = 3 }
    $noAvg = 0; $tot = 0
    $helper = $null; foreach ($w in $wbG.Worksheets) { if ($w.Name -eq "자동_기준값") { $helper = $w } }
    if ($null -eq $helper) { $helper = $wbG.Worksheets.Add([Type]::Missing, $wbG.Worksheets.Item($wbG.Worksheets.Count)); $helper.Name = "자동_기준값" }
    $helper.Cells.Clear() | Out-Null
    $si = 0
    foreach ($shName in @("1열", "2열", "3열")) {
        $si++
        $ws = $wbG.Worksheets.Item($shName)
        $lastR = $ws.Cells($ws.Rows.Count, 8).End($xlUp).Row
        $vals = $ws.Range("A1:DL$lastR").Value2
        # 판단 기간 28일: 기준일 ~ 기준일+27일 날짜의 과부족 칸 (D0~D11 본표 → 이후는 KMC 표), 같은 날짜는 앞 칸만
        $gc = @(); $seen = @{}; $endD = $dayDate.AddDays($HorizonDays - 1).ToOADate()
        for ($c = 13; $c -le 116; $c++) {
            if ((S ($vals[3, $c])) -ne "과부족") { continue }
            $hd = [math]::Round((Num ($vals[2, ($c - 2)])))
            if ($hd -lt $dayDate.ToOADate() -or $hd -gt $endD -or $seen.ContainsKey($hd)) { continue }
            $seen[$hd] = 1; $gc += $c
        }
        if ($si -eq 1) { Say ("5) 판단 기간: {0} ~ {1} ({2}일) 중 과부족 칸이 있는 날짜 {3}개" -f $dayDate.ToString('MM/dd'), [datetime]::FromOADate($endD).ToString('MM/dd'), $HorizonDays, $gc.Count) }
        $hg = New-Grid $lastR 1; $hg[1, 1] = "$shName 안전재고 (행 = $shName 행)"
        $alc = ""
        for ($r = 4; $r -le $lastR; $r++) {
            $part = S ($vals[$r, 8])
            if ($part -eq "" -or $part -eq "NO.") { continue }
            if ((S ($vals[$r, 4])) -ne "") { $alc = S ($vals[$r, 4]) }
            $g = (S ($vals[$r, 6])).ToUpper().Replace(" ", ""); $side = (S ($vals[$r, 7])).ToUpper()
            $cb = $(if ($g.Length -gt 0) { $g.Substring($g.Length - 1) } else { "" })
            if (($cb -ne "C" -and $cb -ne "B") -or ($side -ne "LH" -and $side -ne "RH")) { continue }
            $tot++
            $rule = $rules[$part]
            $lt = $LeadTime; $sd = $SafetyDays; $mq = $Moq
            if ($rule) { if ($null -ne $rule.lt) { $lt = [int]$rule.lt }; if ($null -ne $rule.sd) { $sd = $rule.sd }; if ($null -ne $rule.moq) { $mq = [int]$rule.moq } }
            if ($mq -lt 1) { $mq = 1 }
            $k = "$si|$alc|$cb|$side"; $o = $null
            if ($outSum.ContainsKey($k)) { $o = $outSum[$k] } elseif ($alias.ContainsKey("$si|$alc")) { $k2 = "$si|$($alias["$si|$alc"])|$cb|$side"; if ($outSum.ContainsKey($k2)) { $o = $outSum[$k2] } }
            if ($null -eq $o) { $noAvg++ }
            $avg = $(if ($null -eq $o -or $N -eq 0) { 0.0 } else { $o / $N })
            $safety = [math]::Ceiling($avg * $sd)
            $minRem = $null; $first = $null
            foreach ($c in $gc) {
                $x = $vals[$r, $c]; if (-not ($x -is [double])) { continue }
                if ($null -eq $minRem -or $x -lt $minRem) { $minRem = $x }
                if ($null -eq $first -and $x -lt 0) { $hd = Num ($vals[2, ($c - 2)]); if ($hd -gt 40000) { $first = [datetime]::FromOADate($hd).Date } }
            }
            if ($null -eq $minRem) { continue }
            $hg[$r, 1] = $safety
            $need = 0; if ($minRem -lt $safety) { $need = [math]::Ceiling(($safety - $minRem) / $mq) * $mq }
            $od = $null; $st = "정상"
            if ($null -ne $first) { $od = Add-Workdays $first (-$lt); $st = $(if ($od -le $dayDate) { "긴급" } else { "발주필요" }) }
            elseif ($minRem -lt $safety) { $st = "검토" }
            $prop.Add([pscustomobject]@{ st = $st; p = $prio[$st]; od = $(if ($od) { $od.ToOADate() } else { 9e9 }); row = @($st, $shName, $alc, $g, $side, $part, (Num ($vals[$r, 10])), [math]::Round($avg, 1), $safety, $minRem, $(if ($first) { $first.ToOADate() } else { $null }), $(if ($od) { $od.ToOADate() } else { $null }), $(if ($need) { $need } else { $null }), $lt, $sd, $mq, $(if ($null -eq $o) { "출고 기록 없음(일평균 0)" } else { $null })) })
        }
        $helper.Range($helper.Cells(1, $si), $helper.Cells($lastR, $si)).Value2 = $hg
        # 노란 음영: 0 이상이지만 안전재고 미만 (D0~D11 과부족 칸)
        $flag = "자동화_노랑_" + $ws.Index
        if ($names -notcontains $flag -and $gc.Count -gt 0) {
            $hc = ColName $si
            $fx = "=AND(ISNUMBER(INDIRECT(""RC"",FALSE)),INDIRECT(""RC"",FALSE)>=0,INDIRECT(""RC"",FALSE)<N(INDEX('자동_기준값'!`$$($hc):`$$($hc),ROW())))"
            $chunks = @(); $cur = ""
            foreach ($c in $gc) { $a = "$(ColName $c)4:$(ColName $c)$lastR"; if ($cur -ne "" -and ($cur.Length + $a.Length + 1) -gt 240) { $chunks += $cur; $cur = $a } elseif ($cur -eq "") { $cur = $a } else { $cur = "$cur,$a" } }
            if ($cur -ne "") { $chunks += $cur }
            foreach ($addr in $chunks) {
                $fcY = $ws.Range($addr).FormatConditions.Add(2, [Type]::Missing, $fx)
                $fcY.Interior.Color = RGB 255 235 156; $fcY.Font.Color = RGB 156 87 0
            }
            $wbG.Names.Add($flag, "=TRUE") | Out-Null
        }
    }
    $helper.Visible = 0
    $sorted = @($prop | Sort-Object p, od)
    $ow = $null; foreach ($w in $wbG.Worksheets) { if ($w.Name -eq "자동_발주제안") { $ow = $w } }
    if ($null -eq $ow) { $ow = $wbG.Worksheets.Add($wbG.Worksheets.Item(1)); $ow.Name = "자동_발주제안" }
    $ow.Cells.Clear() | Out-Null
    $ow.Range("A1").Value2 = "발주 제안 (기준일 $($dayDate.ToString('yyyy-MM-dd')))  ※ 참고용 - 최종 발주는 담당자가 판단합니다. 일평균 = 최근 $N 일 출고 ÷ $N, 안전재고 $SafetyDays 일 치, 리드타임 $LeadTime 작업일, 최소발주량 $Moq (품번별 발주기준 우선)"
    $ow.Range("A1").Font.Bold = $true
    $head = @("상태", "열", "ALC CODE", "구분", "LH/RH", "PART", "현재 재고", "일평균 소요", "안전재고", "최저 잔량($HorizonDays 일)", "첫 부족일", "권장 발주일", "발주 필요수량", "리드타임", "안전재고일수", "최소발주량", "확인")
    $nc = $head.Count
    $g = New-Grid ($sorted.Count + 1) $nc
    for ($c = 0; $c -lt $nc; $c++) { $g[1, ($c + 1)] = $head[$c] }
    for ($i = 0; $i -lt $sorted.Count; $i++) { for ($c = 0; $c -lt $nc; $c++) { $g[($i + 2), ($c + 1)] = $sorted[$i].row[$c] } }
    $ow.Range("A2").Resize($sorted.Count + 1, $nc).Value2 = $g
    $ow.Range("A2:Q2").Font.Bold = $true; $ow.Range("A2:Q2").Interior.Color = RGB 217 225 242
    $ow.Range("K3:L$($sorted.Count + 2)").NumberFormat = "mm/dd(aaa)"
    $colors = @{ "긴급" = (RGB 255 153 153); "발주필요" = (RGB 255 199 206); "검토" = (RGB 255 235 156) }
    foreach ($stName in @("긴급", "발주필요", "검토")) {
        $idx = @(); for ($i = 0; $i -lt $sorted.Count; $i++) { if ($sorted[$i].st -eq $stName) { $idx += ($i + 3) } }
        if ($idx.Count -gt 0) { $ow.Range("A$($idx[0]):Q$($idx[$idx.Count - 1])").Interior.Color = $colors[$stName] }   # 정렬돼 있어 연속 구간
    }
    $ow.Columns("A:Q").AutoFit() | Out-Null
    $ow.Range("A2").AutoFilter() | Out-Null
    $cnt = @{}; foreach ($x in $sorted) { $cnt[$x.st] = 1 + (Num $cnt[$x.st]) }
    $needSum = 0.0; foreach ($x in $sorted) { $needSum += Num ($x.row[12]) }
    Say ("5) 발주제안: 긴급 {0} / 발주필요 {1} / 검토 {2} / 정상 {3}  (합계 {4} = 대상 행 {5} → {6})" -f (Num $cnt["긴급"]), (Num $cnt["발주필요"]), (Num $cnt["검토"]), (Num $cnt["정상"]), $sorted.Count, $tot, $(if ($sorted.Count -eq $tot) { "일치" } else { "과부족 칸이 빈 행 $($tot - $sorted.Count)개 제외 (공용품번으로 다른 행에 합산된 행)" }))
    Say ("   발주 필요수량 합계 {0:N0} EA,  노란 음영 = 0 이상이지만 안전재고 미만" -f $needSum)
    if ($noAvg -gt 0) { Say "   확인 필요: 일일재고에서 출고 기록을 못 찾은 행 $noAvg 개 → 일평균 0 (안전재고 0)으로 계산" }

    # 작업기록 시트
    $lg =$wbG.Worksheets.Add([Type]::Missing, $wbG.Worksheets.Item($wbG.Worksheets.Count)); $lg.Name = "작업기록_" + (Get-Date).ToString("HHmmss")
    $lgGrid = New-Grid $log.Count 1; for ($i = 0; $i -lt $log.Count; $i++) { $lgGrid[($i + 1), 1] = $log[$i] }
    $lg.Range("A1").Resize($log.Count, 1).Value2 = $lgGrid
    $lg.Columns("A").ColumnWidth = 140
    for ($i = 1; $i -le $log.Count; $i++) { if ($log[$i - 1] -match "확인 필요|불일치") { $lg.Cells($i, 1).Font.Color = RGB 192 0 0 } }

    $xl.Calculation = -4105   # 자동 계산 복원
    $ws1.Activate()
    $wbG.Save()
    Say "■ 완료: $outPath"
}
catch {
    Say "■ 오류: $($_.Exception.Message)"
    Say "   위치: $($_.InvocationInfo.PositionMessage)"
    $script:failed = $true
}
finally {
    foreach ($wb in $opened) { try { $wb.Close($false) } catch {} }
    if ($xl) { try { $xl.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $logPath = Join-Path $OutDir ("작업기록_" + (Get-Date).ToString("yyyyMMdd_HHmmss") + ".txt")
    $log | Set-Content -Path $logPath -Encoding UTF8
    Write-Host "작업기록: $logPath"
}
if ($script:failed) { exit 1 }
