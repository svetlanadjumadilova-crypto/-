# Генерация тестовых отчётов и эталонного результата сверки (PRD, раздел 8).
#
# Книги собираются в формате XML Spreadsheet 2003, затем Microsoft Excel открывает их,
# пересчитывает формулы и сохраняет как .xlsx. Нужен установленный Excel.
#
# Запуск:  powershell -NoProfile -ExecutionPolicy Bypass -File tools\generate-test-data.ps1

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'test-data'
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('sverka-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $out, $tmp | Out-Null
$inv = [Globalization.CultureInfo]::InvariantCulture

# ---------- Исходные данные (вымышленные, октябрь 2026) ----------
$insured = @('ТОО «Альфа Строй»','ИП Ахметов Б.К.','ТОО «Бета Логистик»','АО «Гамма Энерго»','ИП Смирнова Е.В.',
  'ТОО «Дельта Трейд»','ТОО «Омега Фарм»','ИП Касымов Р.Т.','ТОО «Сигма Агро»','АО «Каппа Транс»',
  'ТОО «Лямбда Сервис»','ИП Ким В.С.','ТОО «Тета Девелопмент»','ТОО «Зета Маркет»','ИП Орлова Н.П.',
  'АО «Эпсилон Майнинг»','ТОО «Йота Медиа»','ИП Нуриев А.Ж.','ТОО «Ро Инжиниринг»','ТОО «Пи Консалт»',
  'ИП Петров Д.А.','ТОО «Хи Фуд»','АО «Пси Телеком»','ТОО «Ню Строй»','ИП Жумабаева С.М.',
  'ТОО «Кси Авто»','ТОО «Мю Текстиль»','ИП Ли О.Г.','ТОО «Тау Пласт»','АО «Фи Банк Сервис»',
  'ТОО «Ипсилон Тур»','ИП Сериков Е.Б.','ТОО «Омикрон Груп»','ТОО «Альфа Плюс»','ИП Волкова И.Ю.')
$products = @('КАСКО','ОГПО ВТС','Страхование имущества','Страхование от НС','Добровольное медстрахование')

# Премии по отчёту 1 (договоры ДС-2026/1001 … ДС-2026/1035)
$p1 = @{
  1001=45000; 1002=98500; 1003=62300; 1004=27000; 1005=150000; 1006=33750; 1007=87400; 1008=120000;
  1009=127150; 1010=54600; 1011=76250; 1012=110000; 1013=44850; 1014=39900; 1015=68000; 1016=142500;
  1017=16000; 1018=25000; 1019=93150; 1020=81000; 1021=71900; 1022=57800; 1023=104600; 1024=49500;
  1025=72000; 1026=135250; 1027=120850; 1028=66400; 1029=88800; 1030=128650; 1031=41250; 1032=97000;
  1033=118300; 1034=90000; 1035=140150
}
$refund1009 = -15000                    # повторная строка возврата по ДС-2026/1009 в отчёте 1
$onlyIn1 = @(1017, 1030, 1034)          # нет в отчёте 2
$diff2 = @{ 1004=39500; 1009=82150; 1013=44850.5; 1021=79900; 1027=116350 }   # другие суммы в отчёте 2
$onlyIn2 = @{ 1041=56000; 1042=23750 }                                # нет в отчёте 1
# Другое написание номера в отчёте 2 (проверка нормализации)
$spelling2 = @{ 1009='дс 2026 / 1009'; 1015='ДС 2026/1015'; 1022='дс-2026/1022'; 1041='ДС-2026/1041 ' }

function No($n) { "ДС-2026/$n" }
function Prod($n) { $products[($n * 3) % $products.Count] }

# ---------- Сборка XML Spreadsheet ----------
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
function Cell($v, $s = $null, $f = $null) { [pscustomobject]@{ V = $v; S = $s; F = $f } }

function Sheet-Xml($name, $rows, $widths, $filter) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append("<Worksheet ss:Name=`"$(X $name)`"><Table>")
  foreach ($w in $widths) { [void]$sb.Append("<Column ss:Width=`"$w`"/>") }
  foreach ($row in $rows) {
    [void]$sb.Append('<Row>')
    $ci = 0; $skipped = $false
    foreach ($cell in @($row)) {
      $ci++
      if ($null -eq $cell) { $skipped = $true; continue }
      if ($cell -isnot [pscustomobject]) { $cell = Cell $cell }
      $attr = ''
      if ($skipped) { $attr += " ss:Index=`"$ci`""; $skipped = $false }
      if ($cell.S) { $attr += " ss:StyleID=`"$($cell.S)`"" }
      if ($cell.F) { $attr += " ss:Formula=`"$(X $cell.F)`"" }
      $data = ''
      if ($null -ne $cell.V) {
        if ($cell.V -is [string]) { $data = "<Data ss:Type=`"String`">$(X $cell.V)</Data>" }
        elseif ($cell.V -is [datetime]) { $data = "<Data ss:Type=`"DateTime`">$($cell.V.ToString('yyyy-MM-ddTHH:mm:ss.fff', $inv))</Data>" }
        else { $data = "<Data ss:Type=`"Number`">$(([double]$cell.V).ToString('R', $inv))</Data>" }
      }
      [void]$sb.Append("<Cell$attr>$data</Cell>")
    }
    [void]$sb.Append('</Row>')
  }
  [void]$sb.Append('</Table></Worksheet>')
  if ($filter) { $script:filters[$name] = $filter }
  $sb.ToString()
}

$filters = @{}   # лист -> диапазон автофильтра (A1-нотация)

# $firstSheet — имя листа, который после открытия переносится в начало книги
# (сводку с формулами пишем последней, чтобы ссылки на другие листы разрешались при загрузке).
function Save-Book($fileName, [string[]]$sheets, $firstSheet = $null, $check = $null) {
  $xml = @"
<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Styles>
 <Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="Calibri" ss:Size="11"/></Style>
 <Style ss:ID="b"><Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1"/></Style>
 <Style ss:ID="title"><Font ss:FontName="Calibri" ss:Size="14" ss:Bold="1"/></Style>
 <Style ss:ID="m"><NumberFormat ss:Format="#,##0.00"/></Style>
 <Style ss:ID="mb"><Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1"/><NumberFormat ss:Format="#,##0.00"/></Style>
 <Style ss:ID="t"><NumberFormat ss:Format="@"/></Style>
 <Style ss:ID="d"><NumberFormat ss:Format="dd\.mm\.yyyy"/></Style>
 <Style ss:ID="tol"><NumberFormat ss:Format="0.00"/></Style>
</Styles>
$($sheets -join "`n")
</Workbook>
"@
  $sheetNames = $sheets | ForEach-Object { [regex]::Match($_, 'ss:Name="([^"]+)"').Groups[1].Value } |
    ForEach-Object { $_.Replace('&quot;', '"').Replace('&lt;', '<').Replace('&gt;', '>').Replace('&apos;', "'").Replace('&amp;', '&') }
  $src = Join-Path $tmp ([IO.Path]::ChangeExtension($fileName, '.xml'))
  [IO.File]::WriteAllText($src, $xml, (New-Object Text.UTF8Encoding $false))
  $dst = Join-Path $out $fileName
  if (Test-Path $dst) { Remove-Item $dst }
  # Для каждой книги — свой скрытый экземпляр Excel: повторные Open в одном экземпляре
  # нестабильно отклоняются (RPC_E_CALL_REJECTED).
  $xl = New-Object -ComObject Excel.Application
  $xlPid = 0
  [void][Win32.User32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
  try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($src)
    foreach ($name in $sheetNames) {
      if ($script:filters.ContainsKey($name)) { [void]$wb.Worksheets.Item($name).Range($script:filters[$name]).AutoFilter() }
    }
    if ($firstSheet) { $wb.Worksheets.Item($firstSheet).Move($wb.Worksheets.Item(1)) }   # лист, который должен быть первым
    $wb.Worksheets.Item(1).Activate()
    $xl.CalculateFull()
    $wb.SaveAs($dst, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
    if ($check) { $script:curWb = $wb; & $check }
    $wb.Close($false)
    Write-Host "Создан: $dst"
  }
  finally {
    for ($k = 0; $k -lt 5; $k++) { try { $xl.Quit(); break } catch { Start-Sleep -Seconds 1 } }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    # Если скрытый экземпляр Excel, запущенный здесь, не закрылся — завершаем именно его
    Start-Sleep -Seconds 2
    if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue }
  }
}

# ---------- Отчёт 1: отчёт агента (шапка, заголовок в строке 4, возврат, «Итого») ----------
$rows = New-Object System.Collections.ArrayList
[void]$rows.Add(@((Cell 'Отчёт агента о начисленных страховых премиях' 'title')))
[void]$rows.Add(@('Агент: ТОО «Агент Плюс» (вымышленные данные). Период: 01.10.2026 – 31.10.2026'))
[void]$rows.Add(@())
[void]$rows.Add(@('№ п/п','№ договора','Страхователь','Продукт','Дата договора','Страховая премия, тг' | ForEach-Object { Cell $_ 'b' }))
$i = 0
foreach ($n in ($p1.Keys | Sort-Object)) {
  [void]$rows.Add(@(($i + 1), (Cell (No $n) 't'), $insured[$i], (Prod $n), (Cell ([datetime]'2026-10-01').AddDays($i % 31) 'd'), (Cell $p1[$n] 'm')))
  $i++
}
[void]$rows.Add(@(($i + 1), (Cell (No 1009) 't'), $insured[8], (Prod 1009), (Cell ([datetime]'2026-10-28') 'd'), (Cell $refund1009 'm')))
$last1 = $rows.Count
[void]$rows.Add(@($null, (Cell 'Итого' 'b'), $null, $null, $null, (Cell $null 'mb' "=SUM(R5C:R${last1}C)")))
$rows1Excel = @{}; $r = 5
foreach ($n in ($p1.Keys | Sort-Object)) { $rows1Excel[$n] = @($r); $r++ }
$rows1Excel[1009] += $r
$sheet1 = Sheet-Xml 'Отчёт агента' $rows @(45, 105, 170, 165, 85, 130) $null

# ---------- Отчёт 2: реестр учётной системы (другой порядок строк и написание номеров) ----------
$r2 = New-Object System.Collections.ArrayList
foreach ($n in ($p1.Keys | Sort-Object)) {
  if ($onlyIn1 -contains $n) { continue }
  $sum = if ($diff2.ContainsKey($n)) { $diff2[$n] } else { $p1[$n] }
  [void]$r2.Add([pscustomobject]@{ N = $n; Sum = $sum })
}
foreach ($n in ($onlyIn2.Keys | Sort-Object)) { [void]$r2.Add([pscustomobject]@{ N = $n; Sum = $onlyIn2[$n] }) }
$r2 = @($r2 | Sort-Object @{ e = { Prod $_.N } }, @{ e = { $_.N }; Descending = $true })

$rows = New-Object System.Collections.ArrayList
[void]$rows.Add(@('Номер договора','Продукт','Премия, тг' | ForEach-Object { Cell $_ 'b' }))
$rows2Excel = @{}
foreach ($row in $r2) {
  $no = if ($spelling2.ContainsKey($row.N)) { $spelling2[$row.N] } else { No $row.N }
  [void]$rows.Add(@((Cell $no 't'), (Prod $row.N), (Cell $row.Sum 'm')))
  $rows2Excel[$row.N] = @($rows.Count)
}
$last2 = $rows.Count
[void]$rows.Add(@((Cell 'Итого' 'b'), $null, (Cell $null 'mb' "=SUM(R2C:R${last2}C)")))
$sheet2 = Sheet-Xml 'Реестр' $rows @(110, 165, 100) $null

# ---------- Эталонный результат сверки ----------
$sum1 = @{}; foreach ($n in ($p1.Keys | Sort-Object)) { $sum1[$n] = [double]$p1[$n] }; $sum1[1009] += $refund1009
$sum2 = @{}; foreach ($row in $r2) { $sum2[$row.N] = [double]$row.Sum }
$ord = @{ 'Расхождение суммы' = 0; 'Нет в отчёте 2' = 1; 'Нет в отчёте 1' = 2; 'Совпадает' = 3 }
$items = foreach ($n in (@($sum1.Keys) + @($sum2.Keys) | Sort-Object -Unique)) {
  $a = $sum1.ContainsKey($n); $b = $sum2.ContainsKey($n)
  $v1 = if ($a) { $sum1[$n] } else { 0 }; $v2 = if ($b) { $sum2[$n] } else { 0 }
  $d = [math]::Round($v1 - $v2, 2)
  $st = if (-not $b) { 'Нет в отчёте 2' } elseif (-not $a) { 'Нет в отчёте 1' } elseif ([math]::Abs($d) -le 0.01) { 'Совпадает' } else { 'Расхождение суммы' }
  [pscustomobject]@{ N = $n; A = $a; B = $b; V1 = $v1; V2 = $v2; D = $d; St = $st; Ord = $ord[$st]
    Rows1 = $(if ($a) { $rows1Excel[$n] } else { @() }); Rows2 = $(if ($b) { $rows2Excel[$n] } else { @() }) }
}
$items = @($items | Sort-Object Ord, @{ e = { if ($_.Ord -eq 0) { -[math]::Abs($_.D) } else { 0 } } }, N)

function Detail-Sheet($name, $list) {
  $rows = New-Object System.Collections.ArrayList
  [void]$rows.Add(@('№ договора','Премия — отчёт 1','Премия — отчёт 2','Разница (1 − 2)','Статус',
    'Кол-во строк в отчёте 1','Кол-во строк в отчёте 2','Номера строк в отчёте 1','Номера строк в отчёте 2','Примечание' | ForEach-Object { Cell $_ 'b' }))
  foreach ($it in $list) {
    $note = if ($it.Rows1.Count -gt 1) { "в отчёте 1 строк: $($it.Rows1.Count) (суммированы)" } else { $null }
    [void]$rows.Add(@(
      (Cell (No $it.N) 't'),
      $(if ($it.A) { Cell $it.V1 'm' } else { $null }),
      $(if ($it.B) { Cell $it.V2 'm' } else { $null }),
      (Cell $null 'm' '=RC[-2]-RC[-1]'),
      $it.St, $it.Rows1.Count, $it.Rows2.Count,
      $(if ($it.A) { Cell ($it.Rows1 -join ', ') 't' } else { $null }),
      $(if ($it.B) { Cell ($it.Rows2 -join ', ') 't' } else { $null }),
      $note))
  }
  $last = $rows.Count
  $sum = "=SUM(R2C:R${last}C)"
  [void]$rows.Add(@((Cell 'Итого' 'b'), (Cell $null 'mb' $sum), (Cell $null 'mb' $sum), (Cell $null 'mb' $sum), $null, (Cell $null 'b' $sum), (Cell $null 'b' $sum)))
  Sheet-Xml $name $rows @(95, 110, 110, 110, 115, 85, 85, 110, 110, 190) "A1:J${last}"
}

$ALL = "'Все договоры'!"
$S = New-Object System.Collections.ArrayList
[void]$S.Add(@((Cell 'Результат сверки отчётов (эталон)' 'title')))
[void]$S.Add(@('Дата сверки', '27.11.2026'))
[void]$S.Add(@())
[void]$S.Add(@('Параметр','Отчёт 1','Отчёт 2' | ForEach-Object { Cell $_ 'b' }))
[void]$S.Add(@('Файл', 'Отчет_1_агент.xlsx', 'Отчет_2_учет.xlsx'))
[void]$S.Add(@('Лист', 'Отчёт агента', 'Реестр'))
[void]$S.Add(@('Строка заголовков', 4, 1))
[void]$S.Add(@('Столбец «№ договора»', 'B — № договора', 'A — Номер договора'))
[void]$S.Add(@('Столбец «Премия»', 'F — Страховая премия, тг', 'C — Премия, тг'))
[void]$S.Add(@('Уникальных договоров',
  (Cell $null $null "=COUNT(${ALL}C2)-1"),
  (Cell $null $null "=COUNT(${ALL}C3)-1")))
[void]$S.Add(@('Сумма премий',
  (Cell $null 'm' "=SUMIF(${ALL}C5,""<>"",${ALL}C2)"),
  (Cell $null 'm' "=SUMIF(${ALL}C5,""<>"",${ALL}C3)")))
$sumRow = $S.Count
[void]$S.Add(@('Пропущено строк (итоговые)', 1, 1))
[void]$S.Add(@())
[void]$S.Add(@('Разница итоговых сумм (1 − 2)', (Cell $null 'm' "=R${sumRow}C2-R${sumRow}C3")))
[void]$S.Add(@('Допуск', (Cell 0.01 'tol')))
[void]$S.Add(@())
[void]$S.Add(@('Статус','Договоров','Премия — отчёт 1','Премия — отчёт 2','Разница (1 − 2)' | ForEach-Object { Cell $_ 'b' }))
$first = $S.Count + 1
foreach ($st in 'Совпадает','Расхождение суммы','Нет в отчёте 2','Нет в отчёте 1') {
  [void]$S.Add(@($st,
    (Cell $null $null "=COUNTIF(${ALL}C5,RC1)"),
    (Cell $null 'm' "=SUMIF(${ALL}C5,RC1,${ALL}C2)"),
    (Cell $null 'm' "=SUMIF(${ALL}C5,RC1,${ALL}C3)"),
    (Cell $null 'm' '=RC[-2]-RC[-1]')))
}
$lastS = $S.Count
$tot = "=SUM(R${first}C:R${lastS}C)"
[void]$S.Add(@((Cell 'Всего' 'b'), (Cell $null 'b' $tot), (Cell $null 'mb' $tot), (Cell $null 'mb' $tot), (Cell $null 'mb' $tot)))
$totRow = $S.Count
[void]$S.Add(@())
foreach ($t in @(
  (Cell 'Правила сверки' 'b'),
  'Договоры сопоставляются по номеру после нормализации: без пробелов, дефисов, «/», «\», «.», «_», без учёта регистра.',
  'Если договор встречается в отчёте несколько раз, премии по нему суммируются.',
  '«Совпадает» — договор есть в обоих отчётах и |Премия₁ − Премия₂| ≤ допуска.',
  '«Расхождение суммы» — договор есть в обоих отчётах, но разница больше допуска.',
  '«Нет в отчёте 2» / «Нет в отчёте 1» — договор есть только в одном отчёте; отсутствующая сумма принимается равной 0.',
  'Строки «Итого» не учитываются как договоры.')) { [void]$S.Add(@($t)) }

$sheetS = Sheet-Xml 'Сводка' $S @(260, 150, 150, 110, 110) $null
$sheetD = Detail-Sheet 'Расхождения' @($items | Where-Object { $_.St -ne 'Совпадает' })
$sheetA = Detail-Sheet 'Все договоры' $items

# ---------- Сохранение через Excel ----------
# OLE message filter: повторяет COM-вызовы, которые Excel отклонил, пока был занят
# (иначе — ошибка RPC_E_CALL_REJECTED сразу после сохранения предыдущей книги).
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
  [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
  [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class ComRetryFilter : IOleMessageFilter {
  public static void Register() { IOleMessageFilter old; CoRegisterMessageFilter(new ComRetryFilter(), out old); }
  public static void Revoke() { IOleMessageFilter old; CoRegisterMessageFilter(null, out old); }
  int IOleMessageFilter.HandleInComingCall(int t, IntPtr h, int d, IntPtr i) { return 0; }
  int IOleMessageFilter.RetryRejectedCall(IntPtr h, int tick, int type) { return tick < 60000 ? 200 : -1; }
  int IOleMessageFilter.MessagePending(IntPtr h, int d, int t) { return 2; }
  [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
}
'@
[ComRetryFilter]::Register()

Add-Type -Namespace Win32 -Name User32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);'

# Контроль: пересчитанные итоги эталона (читаются до закрытия книги)
$checkResult = {
  $ws = $script:curWb.Worksheets.Item('Сводка')
  $v = { param($a) $ws.Range($a).Value2 }
  Write-Host ''
  Write-Host 'Проверка эталона (лист «Сводка»):'
  for ($r = $first; $r -le $totRow; $r++) {
    Write-Host ("  {0,-18} {1,4} {2,14:N2} {3,14:N2} {4,14:N2}" -f (& $v "A$r"), (& $v "B$r"), (& $v "C$r"), (& $v "D$r"), (& $v "E$r"))
  }
  Write-Host ("  Уникальных договоров: {0} / {1}; суммы премий: {2:N2} / {3:N2}" -f (& $v "B$($sumRow-1)"), (& $v "C$($sumRow-1)"), (& $v "B$sumRow"), (& $v "C$sumRow"))
}

try {
  Save-Book 'Отчет_1_агент.xlsx' @($sheet1)
  Save-Book 'Отчет_2_учет.xlsx' @($sheet2)
  Save-Book 'Результат_сверки.xlsx' @($sheetD, $sheetA, $sheetS) 'Сводка' $checkResult
}
finally {
  Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
}
