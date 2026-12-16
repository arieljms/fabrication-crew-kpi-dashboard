# Membuat excel/kpi_workbook.xlsx dari CSV di data/.
# Butuh Microsoft Excel (2021 atau 365) terpasang. Jalankan dari folder proyek:  .\src\build_excel.ps1
# Simpan ke tempat lain (untuk uji coba):  .\src\build_excel.ps1 -Out C:\...\coba.xlsx
# Data SINTETIS. CSV dibuat oleh src/generate_data.py, angka acuan oleh notebooks/analysis.ipynb.
# Gaya mengikuti proyek 1 (fabrication-bottleneck-analysis): Calibri, hitam-putih-abu, judul 16 / subjudul 9.
param([string]$Out)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$data = Join-Path $root 'data'
if (-not $Out) { $Out = Join-Path $root 'excel\kpi_workbook.xlsx' }
$invariant = [Globalization.CultureInfo]::InvariantCulture

# warna Excel ditulis sebagai satu angka: merah + hijau*256 + biru*65536
function Get-Color($r, $g, $b) { $r + 256 * $g + 65536 * $b }
$BLACK = Get-Color 0 0 0
$WHITE = Get-Color 255 255 255
$GRAY = Get-Color 110 110 110       # teks pendukung (6E6E6E)
$LINEGRAY = Get-Color 217 217 217   # garis tipis dan sorotan (D9D9D9)
$DARK = Get-Color 64 64 64          # 404040
$MID = Get-Color 118 118 118        # 767676
$LIGHT = Get-Color 191 191 191      # BFBFBF
$DARKRED = Get-Color 156 0 6        # 9C0006, hanya untuk garis target
# status (satu-satunya warna selain abu): warna bawaan Excel supaya familiar
$GOODFILL = Get-Color 198 239 206; $GOODTEXT = Get-Color 0 97 0
$WARNFILL = Get-Color 255 235 156; $WARNTEXT = Get-Color 156 87 0
$BADFILL = Get-Color 255 199 206;  $BADTEXT = Get-Color 156 0 6

# konstanta Excel. Awalan XL_ penting: PowerShell tidak membedakan huruf besar-kecil
$XL_SUM = -4157; $XL_COUNT = -4112
$XL_LINE = 4; $XL_COLUMN = 51; $XL_SCATTER = -4169

# ---------- angka dari file acuan (dibuat notebook) ----------
$acuanFile = Join-Path $data 'angka_acuan.csv'
if (-not (Test-Path -LiteralPath $acuanFile)) { throw "angka_acuan.csv tidak ada. Jalankan notebooks/analysis.ipynb dulu." }
$acuan = @{}
foreach ($row in Import-Csv -LiteralPath $acuanFile) { if ($row.scope -eq 'ALL') { $acuan[$row.metric] = [double]::Parse($row.value, $invariant) } }

# ---------- fungsi bantu ----------
function Add-Sheet($workbook, $name, $title, $subtitle) {
    $sheet = $workbook.Worksheets.Item($name)
    # Sheet harus aktif dulu: rumus spill (UNIQUE dkk) di sheet yang belum pernah diaktifkan membuat Excel mati
    $sheet.Activate()
    $cell = $sheet.Cells.Item(1, 1)
    $cell.Value2 = $title
    $cell.Font.Size = 16
    $cell.Font.Bold = $true
    $cell.Font.Color = $BLACK
    $sheet.Cells.Item(2, 1).Value2 = $subtitle
    $sheet.Cells.Item(2, 1).Font.Size = 9
    $sheet.Cells.Item(2, 1).Font.Italic = $true
    $sheet.Cells.Item(2, 1).Font.Color = $GRAY
    return $sheet
}

function Set-Header($range) {
    $range.Font.Bold = $true
    $range.VerticalAlignment = -4108      # tengah
    $border = $range.Borders.Item(9)      # garis bawah
    $border.LineStyle = 1
    $border.Weight = -4138
    $border.Color = $BLACK
}

# garis tipis abu-abu antar baris, tinggi baris 20, menjorok 1: gaya tabel laporan proyek 1
function Set-BodyStyle($range, $height = 20) {
    foreach ($edge in 9, 12) {
        $border = $range.Borders.Item($edge)
        $border.LineStyle = 1
        $border.Color = $LINEGRAY
    }
    if ($height -gt 0) { $range.RowHeight = $height }   # 0 = tinggi baris dibiarkan (dipakai bila berdampingan dengan pivot)
    $range.VerticalAlignment = -4108
}

function Set-Note($cell) {
    $cell.Font.Size = 9
    $cell.Font.Italic = $true
    $cell.Font.Color = $GRAY
}

# Tulis satu CSV kecil ke sheet yang sudah ada, jadikan Excel Table.
function Add-DataTable($workbook, $file, $sheetName, $tableName, $textColumns) {
    $rows = @(Import-Csv -LiteralPath (Join-Path $data $file))
    $columns = @($rows[0].PSObject.Properties.Name)
    $sheet = $workbook.Worksheets.Item($sheetName)
    $values = New-Object 'object[,]' ($rows.Count + 1), $columns.Count
    for ($c = 0; $c -lt $columns.Count; $c++) {
        $name = $columns[$c]
        $values[0, $c] = [string]$name
        if ($textColumns -contains $name) { $sheet.Columns.Item($c + 1).NumberFormat = '@' }
        for ($r = 0; $r -lt $rows.Count; $r++) {
            $raw = $rows[$r].$name
            if ($textColumns -contains $name) { $values[($r + 1), $c] = [string]$raw }
            else { $values[($r + 1), $c] = [double]::Parse($raw, $invariant) }
        }
    }
    $range = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($rows.Count + 1, $columns.Count))
    $range.Value($null) = $values
    $table = $sheet.ListObjects.Add(1, $range, [Type]::Missing, 1)
    $table.Name = $tableName
    $table.TableStyle = 'TableStyleLight1'
    [void]$sheet.Columns.AutoFit()
    return $table
}

function Freeze-TopRow($sheet) {
    $sheet.Activate()
    $excel.ActiveWindow.SplitColumn = 0
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
}

# Muat satu query Power Query ke sheet sebagai Excel Table.
function Add-QueryTable($workbook, $sheet, $queryName, $tableName) {
    $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$queryName;Extended Properties=`"`""
    $lo = $sheet.ListObjects.Add(0, $conn, $true, 1, $sheet.Range('A1'))
    $qt = $lo.QueryTable
    $qt.CommandType = 2
    $qt.CommandText = "SELECT * FROM [$queryName]"
    $qt.BackgroundQuery = $false
    $qt.Refresh($false)
    $lo.Name = $tableName
    $lo.TableStyle = 'TableStyleLight1'
    $qt.AdjustColumnWidth = $false
    return $lo
}

# Rumus untuk "baris ini" di tabel tblLog. Bentuk pendek [@kolom] ditolak Excel lewat skrip.
# (nama fungsi tidak boleh R: itu alias bawaan PowerShell untuk Invoke-History)
# Cari kolom tabel menurut namanya (Item('nama') ditolak PowerShell untuk ListColumns)
function Get-Col($listObject, $name) {
    foreach ($c in $listObject.ListColumns) { if ($c.Name -eq $name) { return $c } }
    throw "kolom $name tidak ada"
}

function This($column) { "tblLog[[#This Row],[$column]]" }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal')
    $normal.Font.Name = 'Calibri'
    $normal.Font.Size = 11

    # urutan sheet dari kiri ke kanan
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $wb.Worksheets.Item(1).Name = 'README'
    foreach ($name in 'Raw', 'Clean', 'Teams', 'Norms', 'Pivot_Team', 'Pivot_Rework', 'Dashboard', 'Checks') {
        $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
        $s.Name = $name
    }
    $note = 'Data sintetis (simulasi), seed 42, 6 kru, minggu ISO 1-26 tahun 2026.'

    # ---------- Teams dan Norms ----------
    $tTeams = Add-DataTable $wb 'teams.csv' 'Teams' 'tblTeams' @('team_id', 'discipline', 'supervisor', 'unit')
    $tNorms = Add-DataTable $wb 'norms.csv' 'Norms' 'tblNorms' @('discipline', 'unit', 'source_note')
    $wsNorms = $wb.Worksheets.Item('Norms')
    $wsNorms.Columns.Item(4).ColumnWidth = 70
    $wsNorms.Columns.Item(4).WrapText = $true
    $wsNorms.Range('C2:C4').NumberFormat = '0.00'
    $wsNorms.Columns.Item(5).ColumnWidth = 3
    Freeze-TopRow $wb.Worksheets.Item('Teams')

    # blok parameter (sel bernama): target dan batas, semuanya ASUMSI kecuali yang bertanda FAKTA
    $params = @(
        @('tgt_PF', 0.95, '0.00', 'Target PF minimal [ASUMSI]'),
        @('tgt_Rework', 0.05, '0.0%', 'Target Rework % maksimal [ASUMSI]'),
        @('tgt_OT', 0.15, '0.0%', 'Target Overtime % maksimal [ASUMSI]'),
        @('tgt_Attendance', 0.95, '0.0%', 'Target Attendance minimal [ASUMSI]'),
        @('tgt_PlanAch', 1.0, '0.0%', 'Target Plan Achievement minimal [ASUMSI]'),
        @('tol_status', 0.10, '0%', 'Batas kuning: meleset sampai 10% dari target'),
        @('lim_OT_pp', 18, '0', 'Batas lembur jam per orang per minggu [FAKTA]'),
        @('chk_PF_min', 0.5, '0.0', 'Batas bawah PF yang wajar'),
        @('chk_PF_max', 1.5, '0.0', 'Batas atas PF yang wajar'),
        @('n_weeks', 26, '0', 'Jumlah minggu per kru'),
        @('d_to_thursday', 3, '0', 'Hari dari Senin ke Kamis: bulan minggu = bulan hari Kamisnya (aturan ISO)'),
        @('ref_total_hours', $acuan['total_hours'], '#,##0.0', 'Total jam acuan dari notebooks/analysis.ipynb (angka_acuan.csv)')
    )
    $wsNorms.Range('F1:H1').Value2 = [object[]]('Parameter', 'Nilai', 'Keterangan')
    Set-Header $wsNorms.Range('F1:H1')
    $row = 2
    foreach ($p in $params) {
        $wsNorms.Range("F$row").Value2 = $p[0]
        $wsNorms.Range("G$row").Formula = ([double]$p[1]).ToString($invariant)   # Formula selalu memakai format angka bahasa Inggris
        $wsNorms.Range("G$row").NumberFormat = $p[2]
        $wsNorms.Range("H$row").Value2 = $p[3]
        $wsNorms.Range("H$row").Font.Color = $GRAY
        [void]$wb.Names.Add($p[0], "=Norms!`$G`$$row")
        $row++
    }
    Set-BodyStyle $wsNorms.Range("F2:H$($row - 1)")
    $wsNorms.Range("G2:G$($row - 1)").Font.Bold = $true
    $wsNorms.Range("G2:G$($row - 1)").HorizontalAlignment = -4131
    $wsNorms.Columns.Item(6).ColumnWidth = 18
    $wsNorms.Columns.Item(7).ColumnWidth = 12
    $wsNorms.Columns.Item(8).ColumnWidth = 70
    $wsNorms.Range('A2:D4').RowHeight = 48
    $wsNorms.Range('A2:D4').VerticalAlignment = -4108
    Freeze-TopRow $wsNorms

    # ---------- Power Query: Raw dan Clean ----------
    $csv = Join-Path $data 'weekly_log.csv'
    $mRaw = @'
let
    Source   = Csv.Document(File.Contents("__CSV__"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    AsText   = Table.TransformColumnTypes(Promoted, List.Transform(Table.ColumnNames(Promoted), each {_, type text}))
in
    AsText
'@
    $mRaw = $mRaw.Replace('__CSV__', $csv)
    $mOtLimit = @'
let Source = Excel.CurrentWorkbook(){[Name = "lim_OT_pp"]}[Content]{0}[Column1] in Source
'@
    $mTeams = @'
let
    Source = Excel.CurrentWorkbook(){[Name = "tblTeams"]}[Content],
    Typed  = Table.TransformColumnTypes(Source, {{"team_id", type text}, {"headcount", Int64.Type}})
in
    Typed
'@
    $mClean = @'
let
    Source  = Raw,

    // 2.1 team_id: trim, huruf besar, spasi di tengah jadi strip
    TeamFix = Table.TransformColumns(Source, {{"team_id", each Text.Replace(Text.Upper(Text.Trim(_)), " ", "-"), type text}}),

    // 2.2 angka bertipe teks: koma jadi titik, kosong jadi null (tidak diisi)
    NumCols = {"working_days", "planned_hours", "regular_hours", "overtime_hours", "planned_output", "output_qty", "rework_hours"},
    ToNum   = Table.TransformColumns(TeamFix, List.Transform(NumCols, (c) => {c,
                  each if _ = null or Text.Trim(_) = "" then null else Number.FromText(Text.Replace(_, ",", "."), "en-US"),
                  type nullable number})),
    Dated   = Table.TransformColumnTypes(ToNum, {{"week_start", type date}}, "en-US"),

    // 2.3 baris dobel (sama persis)
    NoDupes = Table.Distinct(Dated),

    // 2.5 lembur melebihi batas: diperbaiki hanya kalau dibagi 10 menjadi masuk akal
    WithHC  = Table.NestedJoin(NoDupes, {"team_id"}, TeamsRef, {"team_id"}, "t", JoinKind.LeftOuter),
    WithHC2 = Table.ExpandTableColumn(WithHC, "t", {"headcount"}),
    Flag    = Table.AddColumn(WithHC2, "ot_fixed", each [overtime_hours] / [headcount] > OtLimit and [overtime_hours] / 10 / [headcount] <= OtLimit, type logical),
    NewOT   = Table.AddColumn(Flag, "ot_new", each if [ot_fixed] then Number.Round([overtime_hours] / 10, 1) else [overtime_hours], type number),
    Swap    = Table.RenameColumns(Table.RemoveColumns(NewOT, {"overtime_hours"}), {{"ot_new", "overtime_hours"}}),
    Ordered = Table.ReorderColumns(Swap, {"record_id", "week_start", "team_id", "working_days", "planned_hours", "regular_hours", "overtime_hours", "planned_output", "output_qty", "rework_hours", "rework_reason", "headcount", "ot_fixed"})
in
    Ordered
'@
    [void]$wb.Queries.Add('Raw', $mRaw)
    [void]$wb.Queries.Add('OtLimit', $mOtLimit)
    [void]$wb.Queries.Add('TeamsRef', $mTeams)
    [void]$wb.Queries.Add('Clean', $mClean)

    $loRaw = Add-QueryTable $wb $wb.Worksheets.Item('Raw') 'Raw' 'tblRaw'
    $wsClean = $wb.Worksheets.Item('Clean')
    $loLog = Add-QueryTable $wb $wsClean 'Clean' 'tblLog'
    "tblRaw: $($loRaw.ListRows.Count) baris | tblLog: $($loLog.ListRows.Count) baris"

    # ---------- kolom hitung di tblLog ----------
    $calc = @(
        @('discipline', "=XLOOKUP($(This 'team_id'),tblTeams[team_id],tblTeams[discipline])", '@'),
        @('norm', "=XLOOKUP($(This 'discipline'),tblNorms[discipline],tblNorms[norm_hours_per_unit])", '0.00'),
        @('has_output', "=ISNUMBER($(This 'output_qty'))", 'General'),
        @('AH', "=$(This 'regular_hours')+$(This 'overtime_hours')", '#,##0.0'),
        @('EH', "=IF($(This 'has_output'),$(This 'output_qty')*$(This 'norm'),0)", '#,##0.0'),
        @('PEH', "=$(This 'planned_output')*$(This 'norm')", '#,##0.0'),
        @('AH_valid', "=IF($(This 'has_output'),$(This 'AH'),0)", '#,##0.0'),
        @('PEH_valid', "=IF($(This 'has_output'),$(This 'PEH'),0)", '#,##0.0'),
        @('PF', "=IF($(This 'has_output'),$(This 'EH')/$(This 'AH'),`"`")", '0.00'),
        @('Rework %', "=$(This 'rework_hours')/$(This 'AH')", '0.0%'),
        @('OT %', "=$(This 'overtime_hours')/$(This 'regular_hours')", '0.0%'),
        @('Attendance', "=$(This 'regular_hours')/$(This 'planned_hours')", '0.0%'),
        @('Plan Ach', "=IF($(This 'has_output'),$(This 'EH')/$(This 'PEH'),`"`")", '0.0%'),
        @('Status PF', "=IF($(This 'has_output'),LET(r,$(This 'PF')/tgt_PF,IF(r>=1,`"GREEN`",IF(r>=1-tol_status,`"YELLOW`",`"RED`"))),`"`")", 'General'),
        @('iso_week', "=ISOWEEKNUM($(This 'week_start'))", '0'),
        @('month', "=DATE(YEAR($(This 'week_start')+d_to_thursday),MONTH($(This 'week_start')+d_to_thursday),1)", 'mmm yyyy')
    )
    $excel.AutoCorrect.AutoExpandListRange = $true
    foreach ($c in $calc) {
        # Kolom baru dibuat dengan mengetik judulnya tepat di kanan tabel: Excel melebarkan tabel otomatis.
        # (ListColumns.Add tidak bisa dipanggil dari PowerShell untuk tabel hasil Power Query)
        $wsClean.Cells.Item(1, $loLog.ListColumns.Count + 1).Value2 = $c[0]
        $col = Get-Col $loLog $c[0]
        $col.DataBodyRange.Formula2 = $c[1]
        if ($c[2] -ne '@') { $col.DataBodyRange.NumberFormat = $c[2] }
    }
    (Get-Col $loLog 'week_start').DataBodyRange.NumberFormat = 'yyyy-mm-dd'
    $wb.Worksheets.Item('Raw').Columns.Item(1).NumberFormat = '@'
    [void]$wb.Worksheets.Item('Raw').Columns.AutoFit()
    [void]$wsClean.Columns.AutoFit()
    foreach ($n in 'Raw', 'Clean') { Freeze-TopRow $wb.Worksheets.Item($n) }
    $excel.Calculate()
    "kolom hitung selesai: $($loLog.ListColumns.Count) kolom"

    # ---------- fungsi gaya untuk pivot, status warna, dan grafik ----------
    function Set-PivotStyle($pivot, $rowTitle) {
        $pivot.TableStyle2 = 'PivotStyleLight1'
        $pivot.HasAutoFormat = $false         # lebar kolom tidak diubah saat refresh
        $pivot.CompactLayoutRowHeader = $rowTitle
        $pivot.GrandTotalName = 'Total'
    }

    # Warna status. Rumus format bersyarat dihitung relatif terhadap sel yang aktif,
    # jadi sel pertama di area itu dipilih dulu.
    function Add-StatusFormat($sheet, $range, $targetName, $higherIsBetter) {
        $sheet.Activate()
        [void]$range.Cells.Item(1, 1).Select()
        $c = $range.Cells.Item(1, 1).Address($false, $false)
        $ok = "ISNUMBER($c)"
        $ratio = "$c/$targetName"
        if ($higherIsBetter) {
            $rules = @(@("AND($ok,$ratio>=1)", $GOODFILL, $GOODTEXT),
                       @("AND($ok,$ratio<1,$ratio>=1-tol_status)", $WARNFILL, $WARNTEXT),
                       @("AND($ok,$ratio<1-tol_status)", $BADFILL, $BADTEXT))
        } else {
            $rules = @(@("AND($ok,$ratio<=1)", $GOODFILL, $GOODTEXT),
                       @("AND($ok,$ratio>1,$ratio<=1+tol_status)", $WARNFILL, $WARNTEXT),
                       @("AND($ok,$ratio>1+tol_status)", $BADFILL, $BADTEXT))
        }
        foreach ($r in $rules) {
            $fc = $range.FormatConditions.Add(2, [Type]::Missing, "=$($r[0])")
            $fc.Interior.Color = $r[1]
            $fc.Font.Color = $r[2]
        }
    }

    function New-Chart($sheet, $type, $left, $top, $width, $height, $title) {
        $shape = $sheet.Shapes.AddChart2(-1, $type, $left, $top, $width, $height)
        $shape.Placement = 3          # tidak ikut melar saat lebar kolom diubah
        $shape.Line.Visible = 0
        $chart = $shape.Chart
        while ($chart.SeriesCollection().Count -gt 0) { [void]$chart.SeriesCollection(1).Delete() }
        $chart.HasTitle = $true
        $chart.ChartTitle.Text = $title
        $chart.HasLegend = $true
        $chart.Legend.Position = -4107   # legenda di bawah
        $chart.ChartArea.Format.TextFrame2.TextRange.Font.Name = 'Calibri'
        $titleFont = $chart.ChartTitle.Format.TextFrame2.TextRange.Font
        $titleFont.Size = 14
        $titleFont.Bold = -1
        $titleFont.Fill.ForeColor.RGB = $BLACK
        return $chart
    }

    function Set-AxisTitle($axis, $text) {
        $axis.HasTitle = $true
        $axis.AxisTitle.Text = $text
    }

    # ---------- Dashboard: data bantu (daftar minggu dan matriks PF), dibuat dulu supaya nama list_weeks ada ----------
    $ds = Add-Sheet $wb 'Dashboard' 'Dashboard KPI mingguan kru fabrikasi' "$note Pilih minggu di sel B4. Hijau = memenuhi target, kuning = meleset sampai 10%, merah = meleset lebih dari 10%."
    $ds.Range('A60').Value2 = 'Data bantu untuk grafik dan sparkline (jangan diubah). #N/A di blok ini sengaja: minggu tanpa output dibuat jadi celah di grafik.'
    Set-Note $ds.Range('A60')
    $ds.Range('A62').Value2 = 'Daftar minggu'
    $ds.Range('A63').Formula2 = '=UNIQUE(tblLog[week_start])'
    $ds.Range('A63:A88').NumberFormat = 'dd-mmm-yy'
    [void]$wb.Names.Add('list_weeks', '=Dashboard!$A$63#')
    $ds.Range('B62').Value2 = 'Kru'
    $ds.Range('C62').Formula2 = '=TRANSPOSE($A$63#)'
    $ds.Range('C62:AB62').NumberFormat = 'dd-mmm'
    $ds.Range('B63:B68').Formula2 = '=INDEX(tblTeams[team_id],ROWS(B$63:B63))'
    $ds.Range('C63:AB68').Formula2 = '=LET(e,SUMIFS(tblLog[EH],tblLog[week_start],C$62,tblLog[team_id],$B63),h,SUMIFS(tblLog[AH_valid],tblLog[week_start],C$62,tblLog[team_id],$B63),IF(h=0,NA(),e/h))'
    $ds.Range('C63:AB68').NumberFormat = '0.00'
    $ds.Range('B69').Value2 = 'Target PF'
    $ds.Range('C69:AB69').Formula2 = '=tgt_PF'
    $ds.Range('C69:AB69').NumberFormat = '0.00'
    $ds.Range('B72:D72').Value2 = [object[]]('Kru', 'Rework %', 'Target')
    $ds.Range('B73:B78').Formula2 = '=A7'
    $ds.Range('C73:C78').Formula2 = '=D7'
    $ds.Range('D73:D78').Formula2 = '=tgt_Rework'
    $ds.Range('C73:D78').NumberFormat = '0.0%'
    $ds.Range('A62:AB78').Font.Size = 9
    $ds.Range('A62:AB78').Font.Color = $GRAY

    # ---------- Dashboard: pilihan minggu dan kartu KPI ----------
    $ds.Range('A4').Value2 = 'Minggu (Senin)'
    $ds.Range('A4').Font.Bold = $true
    $ds.Range('B4').Formula = ([datetime]'2026-06-22').ToOADate().ToString($invariant)
    $ds.Range('B4').NumberFormat = 'dd-mmm-yyyy'
    $ds.Range('B4').Font.Bold = $true
    $ds.Range('B4').Interior.Color = $LINEGRAY
    $ds.Range('B4').HorizontalAlignment = -4131
    [void]$wb.Names.Add('sel_week', '=Dashboard!$B$4')
    $validation = $ds.Range('B4').Validation
    $validation.Delete()
    [void]$validation.Add(3, 1, 1, '=list_weeks')
    $validation.InCellDropdown = $true
    $ds.Range('C4').Value2 = 'Minggu ISO'
    $ds.Range('C4').Font.Bold = $true
    $ds.Range('D4').Formula2 = '=ISOWEEKNUM(sel_week)'
    $ds.Range('E4').Value2 = 'Hari kerja'
    $ds.Range('E4').Font.Bold = $true
    $ds.Range('F4').Formula2 = '=MAXIFS(tblLog[working_days],tblLog[week_start],sel_week)'
    $ds.Range('D4').HorizontalAlignment = -4131
    $ds.Range('F4').HorizontalAlignment = -4131

    $ds.Range('A6:I6').Value2 = [object[]]('Kru', 'Disiplin', 'PF', 'Rework %', 'OT %', 'Attendance', 'Plan Achievement', 'Jam rework', 'Tren PF 26 minggu')
    Set-Header $ds.Range('A6:I6')
    $ds.Range('C6:H6').HorizontalAlignment = -4152
    $ds.Range('A7:A12').Formula2 = '=INDEX(tblTeams[team_id],ROWS($A$7:A7))'
    $ds.Range('B7:B12').Formula2 = '=XLOOKUP($A7,tblTeams[team_id],tblTeams[discipline])'
    $ds.Range('A13').Value2 = 'Semua kru'
    # satu rumus per kolom: {C} diganti kriteria minggu (dan kru, untuk baris per kru)
    $cardFormulas = @(
        @('C', '=LET(e,SUMIFS(tblLog[EH],{C}),h,SUMIFS(tblLog[AH_valid],{C}),IF(h=0,"n/a",e/h))', '0.00'),
        @('D', '=LET(w,SUMIFS(tblLog[rework_hours],{C}),a,SUMIFS(tblLog[AH],{C}),IF(a=0,"n/a",w/a))', '0.0%'),
        @('E', '=LET(o,SUMIFS(tblLog[overtime_hours],{C}),g,SUMIFS(tblLog[regular_hours],{C}),IF(g=0,"n/a",o/g))', '0.0%'),
        @('F', '=LET(g,SUMIFS(tblLog[regular_hours],{C}),p,SUMIFS(tblLog[planned_hours],{C}),IF(p=0,"n/a",g/p))', '0.0%'),
        @('G', '=LET(e,SUMIFS(tblLog[EH],{C}),p,SUMIFS(tblLog[PEH_valid],{C}),IF(p=0,"n/a",e/p))', '0.0%'),
        @('H', '=SUMIFS(tblLog[rework_hours],{C})', '#,##0.0')
    )
    foreach ($f in $cardFormulas) {
        $perTeam = $f[1].Replace('{C}', 'tblLog[week_start],sel_week,tblLog[team_id],$A7')
        $total = $f[1].Replace('{C}', 'tblLog[week_start],sel_week')
        $ds.Range("$($f[0])7:$($f[0])12").Formula2 = $perTeam
        $ds.Range("$($f[0])13").Formula2 = $total
        $ds.Range("$($f[0])7:$($f[0])13").NumberFormat = $f[2]
    }
    $ds.Range('A14').Value2 = 'Target'
    $ds.Range('C14').Formula2 = '=tgt_PF'
    $ds.Range('D14').Formula2 = '=tgt_Rework'
    $ds.Range('E14').Formula2 = '=tgt_OT'
    $ds.Range('F14').Formula2 = '=tgt_Attendance'
    $ds.Range('G14').Formula2 = '=tgt_PlanAch'
    $ds.Range('C14').NumberFormat = '0.00'
    $ds.Range('D14:G14').NumberFormat = '0.0%'
    Set-BodyStyle $ds.Range('A7:I14')
    $ds.Range('A13:I13').Font.Bold = $true
    $ds.Range('C7:H13').Font.Bold = $true
    $ds.Range('C7:H14').HorizontalAlignment = -4152
    $ds.Range('A14:I14').Font.Color = $GRAY
    $ds.Range('A14:I14').Font.Italic = $true
    $ds.Range('A13:I13').Borders.Item(8).LineStyle = 1
    $ds.Range('A13:I13').Borders.Item(8).Color = $BLACK
    Add-StatusFormat $ds $ds.Range('C7:C13') 'tgt_PF' $true
    Add-StatusFormat $ds $ds.Range('D7:D13') 'tgt_Rework' $false
    Add-StatusFormat $ds $ds.Range('E7:E13') 'tgt_OT' $false
    Add-StatusFormat $ds $ds.Range('F7:F13') 'tgt_Attendance' $true
    Add-StatusFormat $ds $ds.Range('G7:G13') 'tgt_PlanAch' $true
    $sparks = $ds.Range('I7:I12').SparklineGroups.Add(1, 'Dashboard!C63:AB68')
    $sparks.SeriesColor.Color = $BLACK
    $sparks.LineWeight = 1.25
    $ds.Range('A15').Value2 = 'Plan Achievement turun di minggu libur karena rencana output dibuat untuk minggu 5 hari. PF tetap menunjukkan kecepatan kerja.'
    Set-Note $ds.Range('A15')
    $ds.Columns.Item(1).ColumnWidth = 16
    $ds.Columns.Item(2).ColumnWidth = 16
    foreach ($c in 3..8) { $ds.Columns.Item($c).ColumnWidth = 14 }
    $ds.Columns.Item(7).ColumnWidth = 19
    $ds.Columns.Item(9).ColumnWidth = 26

    # ---------- Pivot_Team: tiga pivot (PF, Rework %, OT %) kru x bulan, satu slicer untuk ketiganya ----------
    $pt = Add-Sheet $wb 'Pivot_Team' 'PF, Rework % dan Overtime % per kru per bulan' "$note Rasio dari jumlah (jumlah dibagi jumlah), bukan rata-rata rasio mingguan. Bulan = bulan hari Kamis minggu itu."
    $cacheT = $wb.PivotCaches().Create(1, 'tblLog')
    $specs = @(
        @('PF_pv', '=EH/AH_valid', 'PF gabungan', '0.00', 'Performance Factor (Earned Hours dibagi Actual Hours)', 5),
        @('Rework_pv', '=rework_hours/AH', 'Rework % gabungan', '0.0%', 'Rework % (jam rework dibagi jam aktual)', 16),
        @('OT_pv', '=overtime_hours/regular_hours', 'OT % gabungan', '0.0%', 'Overtime % (jam lembur dibagi jam reguler)', 27)
    )
    $pivots = @()
    foreach ($sp in $specs) {
        $pv = $cacheT.CreatePivotTable($pt.Range("A$($sp[5])"), "pt_$($sp[0])")
        [void]$pv.CalculatedFields().Add($sp[0], $sp[1], $true)
        $pv.PivotFields('team_id').Orientation = 1
        $pv.PivotFields('month').Orientation = 2
        $df = $pv.AddDataField($pv.PivotFields($sp[0]), $sp[2], $XL_SUM)
        $df.NumberFormat = $sp[3]
        Set-PivotStyle $pv 'Kru'
        $pv.CompactLayoutColumnHeader = 'Bulan'
        $label = $pt.Range("A$($sp[5] - 1)")
        $label.Value2 = $sp[4]
        $label.Font.Bold = $true
        $pivots += $pv
    }
    $slicerCache = $wb.SlicerCaches.Add2($pivots[0], 'discipline')
    foreach ($i in 1, 2) { [void]$slicerCache.PivotTables.AddPivotTable($pivots[$i]) }
    $slicer = $slicerCache.Slicers.Add($pt, [Type]::Missing, 'slDisiplin', 'Disiplin', $pt.Range('K5').Top, $pt.Range('K5').Left, 150, 120)
    $slicer.Style = 'SlicerStyleOther1'   # abu-abu, bukan biru bawaan
    $pt.Columns.Item(1).ColumnWidth = 20
    foreach ($c in 2..9) { $pt.Columns.Item($c).ColumnWidth = 12 }

    # ---------- Pivot_Rework: rework per alasan x kru, plus tabel sumber Pareto ----------
    $pr = Add-Sheet $wb 'Pivot_Rework' 'Jam rework per alasan dan kru' "$note Alasan diurutkan dari jam terbesar. Tabel di kolom J-L adalah sumber grafik Pareto."
    $cacheR = $wb.PivotCaches().Create(1, 'tblLog')
    $pvr = $cacheR.CreatePivotTable($pr.Range('A5'), 'pt_Rework')
    $pvr.PivotFields('rework_reason').Orientation = 1
    $pvr.PivotFields('team_id').Orientation = 2
    $df = $pvr.AddDataField($pvr.PivotFields('rework_hours'), 'Jam rework', $XL_SUM)
    $df.NumberFormat = '#,##0.0'
    Set-PivotStyle $pvr 'Alasan'
    $pvr.CompactLayoutColumnHeader = 'Kru'
    $pvr.PivotFields('rework_reason').AutoSort(2, 'Jam rework')
    $pr.Range('A4').Value2 = 'Jam rework per alasan dan kru'
    $pr.Range('A4').Font.Bold = $true
    $pr.Range('J4:L4').Value2 = [object[]]('Alasan', 'Jam rework', 'Kumulatif %')
    Set-Header $pr.Range('J4:L4')
    $pr.Range('J5').Formula2 = '=SORTBY(UNIQUE(tblLog[rework_reason]),SUMIFS(tblLog[rework_hours],tblLog[rework_reason],UNIQUE(tblLog[rework_reason])),-1)'
    $pr.Range('K5:K9').Formula2 = '=SUMIFS(tblLog[rework_hours],tblLog[rework_reason],J5)'
    $pr.Range('L5:L9').Formula2 = '=SUM(K$5:K5)/SUM(K$5:K$9)'
    $pr.Range('K5:K9').NumberFormat = '#,##0.0'
    $pr.Range('L5:L9').NumberFormat = '0.0%'
    Set-BodyStyle $pr.Range('J5:L9') 0
    $pr.Range('K4:L4').HorizontalAlignment = -4152
    $pr.Columns.Item(1).ColumnWidth = 18
    foreach ($c in 2..8) { $pr.Columns.Item($c).ColumnWidth = 12 }
    $pr.Columns.Item(9).ColumnWidth = 3
    $pr.Columns.Item(10).ColumnWidth = 20
    $pr.Columns.Item(11).ColumnWidth = 14
    $pr.Columns.Item(12).ColumnWidth = 14

    # ---------- Dashboard: empat grafik ----------
    $top1 = $ds.Range('A17').Top
    $left1 = $ds.Range('A17').Left
    $w = 560; $h = 290; $gap = 15
    $disciplineColor = @($BLACK, $BLACK, $MID, $MID, $LIGHT, $LIGHT)   # warna = disiplin, urutan kru di tblTeams

    # 1. PF mingguan per kru + garis target
    $c1 = New-Chart $ds $XL_LINE $left1 $top1 $w $h 'Performance Factor mingguan per kru'
    foreach ($i in 0..5) {
        $s = $c1.SeriesCollection().NewSeries()
        $s.Name = "=Dashboard!`$B`$$(63 + $i)"
        $s.Values = $ds.Range("C$(63 + $i):AB$(63 + $i)")
        $s.XValues = $ds.Range('C62:AB62')
        $s.Format.Line.ForeColor.RGB = $disciplineColor[$i]
        $s.Format.Line.Weight = 1.75
        if ($i % 2 -eq 1) { $s.Format.Line.DashStyle = 4 }   # kru nomor 2: garis putus-putus
        $s.MarkerStyle = -4142
    }
    $s = $c1.SeriesCollection().NewSeries()
    $s.Name = 'Target PF'
    $s.Values = $ds.Range('C69:AB69')
    $s.XValues = $ds.Range('C62:AB62')
    $s.Format.Line.ForeColor.RGB = $DARKRED
    $s.Format.Line.Weight = 1.25
    $s.Format.Line.DashStyle = 3
    $s.MarkerStyle = -4142
    $c1.Axes(1).CategoryType = 2
    $c1.Axes(1).TickLabels.NumberFormat = 'dd-mmm'
    $c1.Axes(1).TickLabelSpacing = 2
    Set-AxisTitle $c1.Axes(1) 'Minggu (Senin)'
    $c1.Axes(2).MinimumScale = 0.8
    $c1.Axes(2).MaximumScale = 1.1
    $c1.Axes(2).TickLabels.NumberFormat = '0.00'
    $c1.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = $LINEGRAY
    Set-AxisTitle $c1.Axes(2) 'PF (Earned Hours / Actual Hours)'

    # 2. Rework % per kru vs target (minggu terpilih)
    $c2 = New-Chart $ds $XL_COLUMN ($left1 + $w + $gap) $top1 $w $h 'Rework % per kru, minggu terpilih'
    $s = $c2.SeriesCollection().NewSeries()
    $s.Name = 'Rework %'
    $s.Values = $ds.Range('C73:C78')
    $s.XValues = $ds.Range('B73:B78')
    $s.Format.Fill.ForeColor.RGB = $MID
    $s = $c2.SeriesCollection().NewSeries()
    $s.Name = 'Target'
    $s.Values = $ds.Range('D73:D78')
    $s.XValues = $ds.Range('B73:B78')
    $s.ChartType = $XL_LINE
    $s.Format.Line.ForeColor.RGB = $DARKRED
    $s.Format.Line.Weight = 1.75
    $s.Format.Line.DashStyle = 3
    $s.MarkerStyle = -4142
    $c2.ChartGroups(1).GapWidth = 60
    $c2.Axes(2).MinimumScale = 0
    $c2.Axes(2).TickLabels.NumberFormat = '0%'
    $c2.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = $LINEGRAY
    Set-AxisTitle $c2.Axes(2) 'Jam rework / jam aktual'

    # 3. Pareto rework per alasan
    $c3 = New-Chart $ds $XL_COLUMN $left1 ($top1 + $h + $gap) $w $h 'Pareto jam rework per alasan'
    $s = $c3.SeriesCollection().NewSeries()
    $s.Name = 'Jam rework'
    $s.Values = $pr.Range('K5:K9')
    $s.XValues = $pr.Range('J5:J9')
    $s.Format.Fill.ForeColor.RGB = $MID
    $s = $c3.SeriesCollection().NewSeries()
    $s.Name = 'Kumulatif %'
    $s.Values = $pr.Range('L5:L9')
    $s.XValues = $pr.Range('J5:J9')
    $s.ChartType = 65
    $s.AxisGroup = 2
    $s.Format.Line.ForeColor.RGB = $BLACK
    $s.MarkerBackgroundColor = $BLACK
    $s.MarkerForegroundColor = $BLACK
    $c3.ChartGroups(1).GapWidth = 60
    $c3.Axes(2, 2).MinimumScale = 0
    $c3.Axes(2, 2).MaximumScale = 1
    $c3.Axes(2, 2).TickLabels.NumberFormat = '0%'
    $c3.Axes(2, 1).MajorGridlines.Format.Line.ForeColor.RGB = $LINEGRAY
    Set-AxisTitle $c3.Axes(2, 1) 'Jam rework'
    Set-AxisTitle $c3.Axes(2, 2) 'Kumulatif %'

    # 4. Scatter OT % vs Rework % per kru-minggu
    $c4 = New-Chart $ds $XL_SCATTER ($left1 + $w + $gap) ($top1 + $h + $gap) $w $h 'Overtime % vs Rework % (per kru-minggu)'
    $s = $c4.SeriesCollection().NewSeries()
    $s.Name = 'Kru-minggu'
    $s.XValues = (Get-Col $loLog 'OT %').DataBodyRange
    $s.Values = (Get-Col $loLog 'Rework %').DataBodyRange
    $s.MarkerStyle = 8
    $s.MarkerSize = 5
    $s.MarkerBackgroundColor = $DARK
    $s.MarkerForegroundColor = $DARK
    $c4.HasLegend = $false
    $c4.Axes(1).TickLabels.NumberFormat = '0%'
    $c4.Axes(2).TickLabels.NumberFormat = '0%'
    $c4.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = $LINEGRAY
    Set-AxisTitle $c4.Axes(1) 'Overtime % (lembur / jam reguler)'
    Set-AxisTitle $c4.Axes(2) 'Rework % (rework / jam aktual)'

    # ---------- Checks ----------
    $ck = Add-Sheet $wb 'Checks' 'Pengecekan data' "$note Semua uji harus TRUE."
    $ck.Range('A4:C4').Value2 = [object[]]('Uji', 'Hasil', 'Cara membaca')
    Set-Header $ck.Range('A4:C4')
    $tests = @(
        @('Jumlah baris = kru x minggu', '=ROWS(tblLog[record_id])=ROWS(tblTeams[team_id])*n_weeks', '6 kru x 26 minggu'),
        @('Tiap kru tepat 26 baris', '=SUMPRODUCT(--(COUNTIFS(tblLog[team_id],tblTeams[team_id])<>n_weeks))=0', 'Tidak ada kru yang kurang atau lebih'),
        @('Total jam = acuan notebook', '=ROUND(SUM(tblLog[AH]),1)=ref_total_hours', 'Jam reguler + lembur, dibandingkan dengan notebooks/analysis.ipynb'),
        @('Lembur per orang <= batas', '=SUMPRODUCT(--(tblLog[overtime_hours]/tblLog[headcount]>lim_OT_pp))=0', 'Batas 18 jam per orang per minggu'),
        @('PF per baris di rentang wajar', '=SUMPRODUCT(--ISNUMBER(tblLog[PF]),--(((tblLog[PF]<chk_PF_min)+(tblLog[PF]>chk_PF_max))>0))=0', 'Antara chk_PF_min dan chk_PF_max'),
        @('Tidak ada error di tblLog', '=SUMPRODUCT(--ISERROR(tblLog[#Data]))=0', 'Tidak ada #N/A atau #DIV/0!'),
        @('Tidak ada error di kartu Dashboard', '=SUMPRODUCT(--ISERROR(Dashboard!C7:H13))=0', 'Untuk minggu yang sedang dipilih')
    )
    $row = 5
    foreach ($t in $tests) {
        $ck.Range("A$row").Value2 = $t[0]
        $ck.Range("B$row").Formula2 = $t[1]
        $ck.Range("C$row").Value2 = $t[2]
        $row++
    }
    $lastTest = $row - 1
    $allRow = $row
    $ck.Range("A$allRow").Value2 = 'Semua uji lulus'
    $ck.Range("B$allRow").Formula2 = "=AND(B5:B$lastTest)"
    Set-BodyStyle $ck.Range("A5:C$allRow")
    $ck.Range("A$allRow`:B$allRow").Font.Bold = $true
    $ck.Range("C5:C$lastTest").Font.Color = $GRAY
    $ck.Range("B5:B$allRow").HorizontalAlignment = -4131
    foreach ($spec in @(@(0, $GOODFILL, $GOODTEXT, 'TRUE'), @(1, $BADFILL, $BADTEXT, 'FALSE'))) {
        $fc = $ck.Range("B5:B$allRow").FormatConditions.Add(1, 3, "=$($spec[3])")
        $fc.Interior.Color = $spec[1]
        $fc.Font.Color = $spec[2]
    }
    # informasi: bukan lulus/gagal, dibandingkan dengan angka yang diharapkan dari notebook
    $rawCount = @(Import-Csv -LiteralPath $csv).Count
    $infoTop = $allRow + 3
    $ck.Range("A$($infoTop - 1):C$($infoTop - 1)").Value2 = [object[]]('Informasi', 'Nilai', 'Diharapkan (dari notebook)')
    Set-Header $ck.Range("A$($infoTop - 1):C$($infoTop - 1)")
    $infos = @(
        @('Baris tanpa output (tidak diisi)', '=COUNTIF(tblLog[has_output],FALSE)', $acuan['rows_without_output']),
        @('Baris lembur diperbaiki (dibagi 10)', '=COUNTIF(tblLog[ot_fixed],TRUE)', $acuan['rows_ot_fixed']),
        @('Baris dobel dibuang (Raw dikurangi Clean)', '=ROWS(tblRaw[record_id])-ROWS(tblLog[record_id])', ($rawCount - $acuan['rows']))
    )
    $r2 = $infoTop
    foreach ($i in $infos) {
        $ck.Range("A$r2").Value2 = $i[0]
        $ck.Range("B$r2").Formula2 = $i[1]
        $ck.Range("C$r2").Formula = ([double]$i[2]).ToString($invariant)
        $r2++
    }
    Set-BodyStyle $ck.Range("A$infoTop`:C$($r2 - 1)")
    $ck.Range("B$infoTop`:C$($r2 - 1)").HorizontalAlignment = -4131
    $ck.Columns.Item(1).ColumnWidth = 44
    $ck.Columns.Item(2).ColumnWidth = 14
    $ck.Columns.Item(3).ColumnWidth = 64

    # ---------- README ----------
    $readme = $wb.Worksheets.Item('README')
    $readme.Range('A1').Value2 = 'KPI Workbook: Produktivitas Kru Fabrikasi'
    $readme.Range('A1').Font.Size = 18
    $readme.Range('A1').Font.Bold = $true
    $readme.Range('A1').Font.Color = $BLACK
    $readme.Range('A2').Value2 = 'Semua data SINTETIS (simulasi), bukan data perusahaan mana pun. Dataset: seed 42, 6 kru, minggu ISO 1-26 tahun 2026.'
    $readme.Range('A2').Font.Italic = $true
    $readme.Range('A2').Font.Color = $GRAY
    $contents = @(
        @('Sheet', 'Isi'),
        @('Raw', 'Isi weekly_log.csv apa adanya (semua kolom teks), dibaca Power Query. Tidak diedit.'),
        @('Clean', 'Hasil Power Query (tabel tblLog): team_id dirapikan, angka koma jadi angka, baris dobel dibuang, lembur salah titik diperbaiki. Di kanan: kolom hitung.'),
        @('Teams / Norms', 'Tabel kru dan norma jam per unit (tblTeams, tblNorms). Di Norms juga ada target dan batas (sel bernama).'),
        @('Pivot_Team', 'PF, Rework %, dan Overtime % per kru per bulan, dengan slicer Disiplin.'),
        @('Pivot_Rework', 'Jam rework per alasan dan kru, dan tabel sumber Pareto.'),
        @('Dashboard', 'Pilih minggu di sel B4: kartu KPI per kru berwarna, tren PF, dan 4 grafik.'),
        @('Checks', 'Pengecekan data. Semua uji harus TRUE.')
    )
    $row = 4
    foreach ($entry in $contents) {
        $readme.Cells.Item($row, 1).Value2 = $entry[0]
        $readme.Cells.Item($row, 2).Value2 = $entry[1]
        $row++
    }
    Set-Header $readme.Range('A4:B4')
    Set-BodyStyle $readme.Range("A5:B$($row - 1)")
    $readme.Range("A5:A$($row - 1)").Font.Bold = $true
    $readme.Range("A4:B$($row - 1)").RowHeight = 20
    $readme.Range("A4:B$($row - 1)").IndentLevel = 1
    $notes = @(
        'PF = Earned Hours / Actual Hours. Semua rasio dihitung dari jumlah (jumlah dibagi jumlah), bukan rata-rata rasio mingguan.',
        'Status warna: hijau = memenuhi target, kuning = meleset sampai 10%, merah = meleset lebih dari 10%. Target adalah ASUMSI (sheet Norms).',
        'Baris tanpa output_qty tidak diisi: dikeluarkan dari PF dan Plan Achievement, tetap dihitung di KPI berbasis jam.',
        'Kalau data diubah: tab Data > Refresh All, supaya Power Query, pivot, dan grafik ikut berubah.',
        'Power Query membaca CSV dari folder data/ proyek ini. Kalau folder dipindah, ubah lokasi file di query Raw.',
        'XLOOKUP, LET, dan UNIQUE butuh Excel 2021 atau Microsoft 365.',
        'Workbook ini dibuat ulang dengan: .\src\build_excel.ps1'
    )
    $row++
    foreach ($text in $notes) {
        $readme.Cells.Item($row, 1).Value2 = $text
        $readme.Cells.Item($row, 1).Font.Color = $GRAY
        $row++
    }
    $readme.Columns.Item(1).ColumnWidth = 24
    $readme.Columns.Item(2).ColumnWidth = 110

    # ---------- tampilan akhir ----------
    foreach ($sheet in $wb.Worksheets) {
        $sheet.PageSetup.Orientation = 2
        if ($sheet.Name -in 'README', 'Pivot_Team', 'Pivot_Rework', 'Dashboard', 'Checks') {
            $sheet.PageSetup.Zoom = $false           # cetak: muat selebar satu halaman
            $sheet.PageSetup.FitToPagesWide = 1
            $sheet.PageSetup.FitToPagesTall = $false
            $sheet.Activate()
            $excel.ActiveWindow.DisplayGridlines = $false
            [void]$sheet.Range('A1').Select()
            $excel.ActiveWindow.ScrollColumn = 1
            $excel.ActiveWindow.ScrollRow = 1
        }
    }
    $ds.PageSetup.PrintArea = 'A1:T58'        # data bantu tidak ikut tercetak
    $excel.CalculateFull()
    $readme.Activate()
    $wb.SaveAs($Out, 51)
    "tersimpan: $Out"
    $wb.Close($false)
}
finally {
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
