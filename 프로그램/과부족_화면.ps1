# MQ4 PE 과부족 · 수불 자동화 - 실행 화면 (엑셀만 있으면 됨, 설치 필요 없음)
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$outRoot = Split-Path -Parent $here
$srcDefault = Join-Path (Split-Path -Parent $outRoot) "아산시트관리팀 파일"
$inDir = Join-Path $outRoot "입력"; $resDir = Join-Path $outRoot "결과"
$cfgPath = Join-Path $here "설정.json"

function Find-Latest([string]$pattern) {
    if (-not (Test-Path $srcDefault)) { return "" }
    $f = Get-ChildItem -Path $srcDefault -Filter $pattern -File | Where-Object { $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($f) { return $f.FullName } else { return "" }
}
$cfg = [ordered]@{
    과부족파일 = (Find-Latest "MQ4 PE 1열 일별과부족현황*.xls*"); 일일재고파일 = (Find-Latest "MQ4 PE 일일재고현황*.xls*")
    생산계획파일 = (Find-Latest "MQ4 생산계획*.xls*"); 계획28일파일 = (Find-Latest "MQ4 자동차 생산계획*.xls*")
    기준일 = ""; 평균일수 = 20; 안전재고일수 = 1; 리드타임 = 3; 최소발주량 = 1; 판단기간 = 28
    휴일 = "2026-11-03, 2026-11-04"; 날짜수식유지 = $false; 수불로우파일 = ""; 수불서파일 = ""; 입고칸 = 1; 출고칸 = 1
}
if (Test-Path $cfgPath) {
    try { (Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { if ($cfg.Contains($_.Name) -and "$($_.Value)" -ne "") { $cfg[$_.Name] = $_.Value } } } catch {}
}

$f = New-Object Windows.Forms.Form
$f.Text = "MQ4 PE 과부족 · 수불 자동화"; $f.ClientSize = New-Object Drawing.Size(900, 800); $f.StartPosition = "CenterScreen"
$f.Font = New-Object Drawing.Font("맑은 고딕", 9); $f.MinimumSize = New-Object Drawing.Size(900, 700)
function Grp($t, $y, $h) { $g = New-Object Windows.Forms.GroupBox; $g.Text = $t; $g.Location = "8,$y"; $g.Size = "884,$h"; $g.Anchor = "Top,Left,Right"; $f.Controls.Add($g); $g }
function Lbl($p, $t, $x, $y, $w = 150) { $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.Location = "$x,$y"; $l.Size = "$w,20"; $p.Controls.Add($l); $l }
function Box($p, $v, $x, $y, $w) { $b = New-Object Windows.Forms.TextBox; $b.Text = [string]$v; $b.Location = "$x,$y"; $b.Width = $w; $p.Controls.Add($b); $b }
function Btn($p, $t, $x, $y, $w, $act) { $b = New-Object Windows.Forms.Button; $b.Text = $t; $b.Location = "$x,$y"; $b.Size = "$w,28"; $b.Add_Click($act); $p.Controls.Add($b); $b }
function Pick($box) { $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = "엑셀 (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls"; if ($box.Text -and (Test-Path $box.Text)) { $d.InitialDirectory = Split-Path -Parent $box.Text } elseif (Test-Path $srcDefault) { $d.InitialDirectory = $srcDefault }; if ($d.ShowDialog() -eq "OK") { $box.Text = $d.FileName } }

# --- 파일 ---
$g1 = Grp "파일 (원본은 읽기만 하고, 결과는 output\결과 폴더에 새 파일로 저장)" 6 140
$files = [ordered]@{ 과부족파일 = "과부족 파일"; 일일재고파일 = "일일재고현황"; 생산계획파일 = "고객사 생산계획(RPS)"; 계획28일파일 = "28일 계획(자동차 생산계획)" }
$fb = @{}; $i = 0
foreach ($k in $files.Keys) {
    $y = 22 + $i * 28
    Lbl $g1 $files[$k] 10 ($y + 3) 175 | Out-Null
    $b = Box $g1 $cfg[$k] 185 $y 600; $b.Anchor = "Top,Left,Right"; $fb[$k] = $b
    $bb = Btn $g1 "찾기" 795 ($y - 2) 75 ([scriptblock]::Create("Pick `$fb['$k']")); $bb.Anchor = "Top,Right"
    $i++
}

# --- 기준값 ---
$g2 = Grp "기준값 (바꾸면 저장됩니다)" 150 160
Lbl $g2 "기준일 (예 2026-10-21)" 10 25 150 | Out-Null; $tDay = Box $g2 $cfg.기준일 165 22 100
Lbl $g2 "← 비우면 일일재고의 가장 최근 날짜 시트" 275 25 300 | Out-Null
Lbl $g2 "평균 소요 기간 (최근 N일)" 10 53 150 | Out-Null; $tAvg = Box $g2 $cfg.평균일수 165 50 50
Lbl $g2 "안전재고 (평균 소요의 며칠 치)" 240 53 180 | Out-Null; $tSd = Box $g2 $cfg.안전재고일수 425 50 50
Lbl $g2 "발주 리드타임 (작업일)" 500 53 140 | Out-Null; $tLt = Box $g2 $cfg.리드타임 645 50 50
Lbl $g2 "최소발주량 (EA)" 10 81 150 | Out-Null; $tMq = Box $g2 $cfg.최소발주량 165 78 50
Lbl $g2 "부족 판단 기간 (일)" 240 81 180 | Out-Null; $tHz = Box $g2 $cfg.판단기간 425 78 50
Lbl $g2 "고객사 휴일 (쉼표로 구분)" 10 109 150 | Out-Null; $tHol = Box $g2 $cfg.휴일 165 106 530
$cKeep = New-Object Windows.Forms.CheckBox; $cKeep.Text = "1열 날짜 수식을 기존 그대로 둠 (체크 안 하면 토·일·휴일을 빼고 자동 계산)"
$cKeep.Location = "10,132"; $cKeep.Width = 600; $cKeep.Checked = [bool]$cfg.날짜수식유지; $g2.Controls.Add($cKeep)

# --- 완성품 수불 (준비 중) ---
$g3 = Grp "완성품 수불 자동기입  (준비 중 - 실제 수불서와 입·출고 로우데이터를 받으면 연결합니다)" 316 100
Lbl $g3 "입·출고 로우데이터" 10 25 175 | Out-Null; $tRaw = Box $g3 $cfg.수불로우파일 185 22 600; $tRaw.Anchor = "Top,Left,Right"
$b = Btn $g3 "찾기" 795 20 75 { Pick $tRaw }; $b.Anchor = "Top,Right"
Lbl $g3 "수불서" 10 53 175 | Out-Null; $tSub = Box $g3 $cfg.수불서파일 185 50 600; $tSub.Anchor = "Top,Left,Right"
$b = Btn $g3 "찾기" 795 48 75 { Pick $tSub }; $b.Anchor = "Top,Right"
Lbl $g3 "매입을 입고의" 10 78 85 | Out-Null; $tInC = Box $g3 $cfg.입고칸 95 75 30
Lbl $g3 "번째 칸에,  매출을 출고의" 130 78 150 | Out-Null; $tOutC = Box $g3 $cfg.출고칸 280 75 30
Lbl $g3 "번째 칸에 기입" 315 78 200 | Out-Null

# --- 버튼 ---
$pb = New-Object Windows.Forms.Panel; $pb.Location = "8,422"; $pb.Size = "884,36"; $pb.Anchor = "Top,Left,Right"; $f.Controls.Add($pb)
$bPhoto = Btn $pb "① 출하일지 사진 판독" 0 4 150 { [Windows.Forms.MessageBox]::Show("준비 중입니다. 실제 출하일지 사진을 받으면 연결합니다.`r`n지금은 [입력 폴더]의 출하일지_양식.xlsx를 '출하일지.xlsx'로 저장해 직접 입력하세요.", "출하일지 사진 판독") | Out-Null }
$bRun = Btn $pb "② 과부족 계산 실행" 156 4 150 { Start-Run }
$bRun.Font = New-Object Drawing.Font("맑은 고딕", 9, [Drawing.FontStyle]::Bold)
$bSub = Btn $pb "③ 수불 기입" 312 4 110 { [Windows.Forms.MessageBox]::Show("준비 중입니다. 실제 수불서와 입·출고 로우데이터 파일을 보내 주시면 연결합니다.", "수불 기입") | Out-Null }
Btn $pb "입력 폴더" 428 4 90 { New-Item -ItemType Directory -Force $inDir | Out-Null; Invoke-Item $inDir } | Out-Null
Btn $pb "결과 폴더" 524 4 90 { New-Item -ItemType Directory -Force $resDir | Out-Null; Invoke-Item $resDir } | Out-Null
$bOpen = Btn $pb "결과 파일 열기" 620 4 110 { if ($script:lastOut -and (Test-Path $script:lastOut)) { Invoke-Item $script:lastOut } }
$bOpen.Enabled = $false

# --- 기록 ---
$log = New-Object Windows.Forms.TextBox; $log.Multiline = $true; $log.ScrollBars = "Both"; $log.WordWrap = $false; $log.ReadOnly = $true
$log.Location = "8,464"; $log.Size = "884,328"; $log.Anchor = "Top,Bottom,Left,Right"; $log.BackColor = [Drawing.Color]::White
$log.Text = "사용 순서`r`n" +
    "1) 출고: [입력 폴더]의 출하일지_양식.xlsx → '출하일지.xlsx'로 저장해 입력 (사진 판독은 준비 중)`r`n" +
    "2) 입고: 입고_양식.xlsx → '입고.xlsx' (상태: 입고완료 = 재고 반영, 예정 = 1·2·3열 '생산' 칸)`r`n" +
    "3) 품번별 발주 기준이 다르면 '발주기준.xlsx' (PART | 리드타임 | 안전재고일수 | 최소발주량)`r`n" +
    "4) ② 과부족 계산 실행 (1~3분) → 결과 폴더에 과부족 파일 생성`r`n" +
    "   새 시트: 자동_계획변동(전일 대비 증감) · 자동_발주제안 · 소요량요약 · 작업기록`r`n" +
    "5) 아래 기록의 '대조'가 모두 '일치'인지, '확인 필요' 항목을 확인하세요.`r`n"
$f.Controls.Add($log)

# --- 실행 ---
$script:proc = $null; $script:tmp = $null; $script:lastOut = $null
$timer = New-Object Windows.Forms.Timer; $timer.Interval = 500
$timer.Add_Tick({
    if ($script:tmp -and (Test-Path $script:tmp)) {
        $fs = [IO.File]::Open($script:tmp, "Open", "Read", "ReadWrite"); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd(); $sr.Close()
        if ($log.Text -ne $txt -and $txt -ne "") { $log.Text = $txt; $log.SelectionStart = $log.TextLength; $log.ScrollToCaret() }
    }
    if ($script:proc -and $script:proc.HasExited) {
        $timer.Stop(); $bRun.Enabled = $true; $bRun.Text = "② 과부족 계산 실행"; $script:proc = $null
        $m = [regex]::Match($log.Text, '■ 완료: (.+\.xlsx)')
        if ($m.Success) { $script:lastOut = $m.Groups[1].Value.Trim(); $bOpen.Enabled = $true; $log.AppendText("`r`n[결과 파일 열기] 버튼으로 바로 열 수 있습니다.`r`n") }
        elseif ($log.Text -match '■ 오류') { [Windows.Forms.MessageBox]::Show("오류가 있습니다. 아래 기록을 확인하세요.", "과부족 계산") | Out-Null }
    }
})

function Start-Run {
    foreach ($k in $files.Keys) { if (-not (Test-Path $fb[$k].Text)) { [Windows.Forms.MessageBox]::Show("$($files[$k]) 파일을 찾을 수 없습니다:`r`n$($fb[$k].Text)", "입력 확인") | Out-Null; return } }
    $day = $tDay.Text.Trim(); $daySheet = ""
    if ($day -ne "") { try { $daySheet = ([datetime]::ParseExact($day, "yyyy-MM-dd", $null)).ToString("MM-dd") } catch { [Windows.Forms.MessageBox]::Show("기준일은 2026-10-21 처럼 입력하세요", "입력 확인") | Out-Null; return } }
    try { $avg = [int]$tAvg.Text; $sd = [double]$tSd.Text; $lt = [int]$tLt.Text; $mq = [int]$tMq.Text; $hz = [int]$tHz.Text } catch { [Windows.Forms.MessageBox]::Show("기준값은 숫자로 입력하세요", "입력 확인") | Out-Null; return }
    $hol = @($tHol.Text -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" })
    foreach ($h in $hol) { try { [void][datetime]::ParseExact($h, "yyyy-MM-dd", $null) } catch { [Windows.Forms.MessageBox]::Show("휴일 '$h' 형식이 틀렸습니다 (예 2026-11-03)", "입력 확인") | Out-Null; return } }
    foreach ($k in $files.Keys) { $cfg[$k] = $fb[$k].Text }
    $cfg.기준일 = $day; $cfg.평균일수 = $avg; $cfg.안전재고일수 = $sd; $cfg.리드타임 = $lt; $cfg.최소발주량 = $mq; $cfg.판단기간 = $hz
    $cfg.휴일 = ($hol -join ", "); $cfg.날짜수식유지 = $cKeep.Checked; $cfg.수불로우파일 = $tRaw.Text; $cfg.수불서파일 = $tSub.Text; $cfg.입고칸 = $tInC.Text; $cfg.출고칸 = $tOutC.Text
    [IO.File]::WriteAllText($cfgPath, ($cfg | ConvertTo-Json), (New-Object Text.UTF8Encoding($true)))
    $q = { param($s) "'" + ([string]$s).Replace("'", "''") + "'" }
    $script:tmp = Join-Path $env:TEMP ("gapauto_" + (Get-Date).ToString("HHmmss") + ".log")
    $cmd = "[Console]::OutputEncoding=[Text.Encoding]::UTF8; & " + (& $q (Join-Path $here "gapauto.ps1")) +
        " -DailyFile " + (& $q $fb['일일재고파일'].Text) + " -GapFile " + (& $q $fb['과부족파일'].Text) +
        " -RpsFile " + (& $q $fb['생산계획파일'].Text) + " -PlanFile " + (& $q $fb['계획28일파일'].Text) +
        " -Holidays " + (& $q ($hol -join ",")) + " -AvgDays $avg -SafetyDays $sd -LeadTime $lt -Moq $mq -HorizonDays $hz"
    if ($daySheet -ne "") { $cmd += " -DaySheet " + (& $q $daySheet) }
    if ($cKeep.Checked) { $cmd += " -KeepDates" }
    $cmd += " *>&1 | Out-File -FilePath " + (& $q $script:tmp) + " -Encoding utf8 -Width 400"
    $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cmd))
    $script:proc = Start-Process powershell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -EncodedCommand $enc" -WindowStyle Hidden -PassThru
    $log.Text = "실행 중... (1~3분 걸립니다. 이 창을 닫지 마세요)"; $bRun.Enabled = $false; $bRun.Text = "실행 중..."; $bOpen.Enabled = $false; $timer.Start()
}

[void]$f.ShowDialog()
