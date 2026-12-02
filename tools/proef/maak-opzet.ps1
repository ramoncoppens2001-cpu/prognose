# Maakt "Prognose 2027 - opzet.xlsx": één werkboek in Savills-stijl met de regels, de forecast en de raamovereenkomsten.
# De regels: staat er een querytekst (query-<jaar>.pq naast dit script, of -Query <pad>), dan zet het script die query in het
# werkboek en laadt hij de tabel op het regelsblad vanaf B7. Excel haalt de regels dan op uit SharePoint: die zijn echt en
# vertrouwelijk. Zonder querytekst, of met -Voorbeeld, staan er acht verzonnen voorbeeldregels.
# De forecast en de raamovereenkomsten zijn altijd verzonnen.
param([string]$Uit = '', [int]$Jaar = 2027, [switch]$Pdf, [string]$Query = '', [switch]$Voorbeeld)
$ErrorActionPreference = 'Stop'
# Excel leest opmaakcodes en lijsten in de taal van de aanroeper. Met en-US betekent '#,##0' en 'dd-mm-yyyy' wat er staat.
[Threading.Thread]::CurrentThread.CurrentCulture = 'en-US'; [Threading.Thread]::CurrentThread.CurrentUICulture = 'en-US'
$hier = Split-Path -Parent $MyInvocation.MyCommand.Path
$project = Split-Path -Parent (Split-Path -Parent $hier)
if (-not $Uit) { $Uit = Join-Path $project "Prognose $Jaar - opzet.xlsx" }
$logo = Join-Path $hier 'logo-voorbeeld.png'
# De querytekst (Power Query, zoals in de Geavanceerde editor). Staat niet in git: er staat het adres van de SharePoint-site in.
if ($Voorbeeld) { $Query = '' } elseif (-not $Query) { $std = Join-Path $hier "query-$Jaar.pq"; if (Test-Path $std) { $Query = $std } }
$mTekst = if ($Query) { [IO.File]::ReadAllText((Resolve-Path $Query).Path, [Text.Encoding]::UTF8).Trim() } else { '' }
$qNaam = "Werklijst ($Jaar)"

function K([string]$hex) { [int]('0x' + $hex.Substring(4, 2) + $hex.Substring(2, 2) + $hex.Substring(0, 2)) }   # Excel wil BGR
$navy = K '25273A'; $grijs = K '696975'; $geel = K 'FFDF00'; $lijn = K 'E8E8EB'; $rood = K 'CE181E'; $oranje = K 'B85300'; $zwart = 0
$datum = { param($j, $m, $d) (Get-Date -Year $j -Month $m -Day $d -Hour 0 -Minute 0 -Second 0 -Millisecond 0).ToOADate() }

$voor = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$xl = New-Object -ComObject Excel.Application
$mijn = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $voor -notcontains $_.Id } | ForEach-Object Id)
$xl.Visible = $false; $xl.DisplayAlerts = $false
# Opmaakcodes en lijsten in de taal van dit Excel (bij Nederlands: punt voor duizendtallen, jjjj voor het jaar, puntkomma in lijsten).
$dz = [string]$xl.International(4); $jr = [string]$xl.International(19); $mn = [string]$xl.International(20); $dg = [string]$xl.International(21); $lijstTeken = [string]$xl.International(5)
$fmtGetal = "#${dz}##0"; $fmtDatum = "$dg$dg-$mn$mn-$jr$jr$jr$jr"
$wb = $null
try {
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

  # Standaardstijl: Arial 9, navy. Geldt voor elke cel, ook voor wat een query later laadt.
  $normaal = $null
  foreach ($n in 'Normal', 'Standaard') { try { $normaal = $wb.Styles.Item($n); break } catch {} }
  if (-not $normaal) { $normaal = $wb.Styles.Item(1) }
  $normaal.Font.Name = 'Arial'; $normaal.Font.Size = 9; $normaal.Font.Color = $navy

  # Tabelstijl "Savills": grijze kop met een navy lijn, lichte lijnen tussen de rijen, eerste kolom vet.
  $ts = $wb.TableStyles.Add('Savills'); $ts.ShowAsAvailableTableStyle = $true
  $el = $ts.TableStyleElements
  $heel = $el.Item(0); $heel.Font.Color = $navy
  foreach ($i in 12, 9) { $b = $heel.Borders.Item($i); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $lijn }
  $kop = $el.Item(1); $kop.Font.Color = $grijs; $kop.Font.Bold = $false
  $b = $kop.Borders.Item(9); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $navy
  $tot = $el.Item(2); $tot.Font.Bold = $true; $tot.Font.Color = $navy
  $b = $tot.Borders.Item(8); $b.LineStyle = 1; $b.Weight = -4138; $b.Color = $navy
  $eerste = $el.Item(3); $eerste.Font.Bold = $true
  $wb.DefaultTableStyle = 'Savills'

  function Kop($ws, $naam, $titel, $sub, $chip, [int]$kolommen, $tabKleur) {
    $ws.Name = $naam; $ws.Activate()
    $xl.ActiveWindow.DisplayGridlines = $false; $xl.ActiveWindow.Zoom = 100
    $ws.Columns.Item(1).ColumnWidth = 2.4
    $c = $ws.Range('B2'); $c.Value2 = $titel; $c.Font.Size = 22; $ws.Rows.Item(2).RowHeight = 30; $c.VerticalAlignment = -4108
    $c = $ws.Range('B3'); $c.Value2 = $sub; $c.Font.Color = $grijs
    $b = $ws.Range($ws.Cells.Item(5, 2), $ws.Cells.Item(5, 1 + $kolommen)).Borders.Item(8); $b.LineStyle = 1; $b.Weight = -4138; $b.Color = $navy
    if ($chip) { $c = $ws.Range('B6'); $c.Value2 = $chip; $c.Interior.Color = $geel; $c.Font.Bold = $true; $c.Font.Size = 8; $c.Font.Color = $zwart; $c.HorizontalAlignment = -4108; $c.VerticalAlignment = -4108 }
    $ws.Tab.Color = $tabKleur
  }
  function Tabel($ws, $naam, [string[]]$koppen, $rijen) {
    $r = $rijen.Count; $k = $koppen.Count
    for ($j = 0; $j -lt $k; $j++) { $ws.Cells.Item(7, 2 + $j).Value2 = [string]$koppen[$j] }
    for ($i = 0; $i -lt $r; $i++) { for ($j = 0; $j -lt $k; $j++) { $v = $rijen[$i][$j]; if ($null -ne $v) {
      # Altijd als tekst via Formula: PowerShell 7 onthoudt per regel code één type voor een COM-eigenschap. Excel maakt van "4750" zelf een getal.
      $ws.Cells.Item(8 + $i, 2 + $j).Formula = $(if ($v -is [string]) { $v } else { ([double]$v).ToString([cultureinfo]::InvariantCulture) }) } } }
    $bereik = $ws.Range($ws.Cells.Item(7, 2), $ws.Cells.Item(7 + $r, 1 + $k))
    $lo = $ws.ListObjects.Add(1, $bereik, $null, 1)
    TabelOpmaak $ws $lo $naam
    $lo
  }
  function TabelOpmaak($ws, $lo, $naam) {
    $lo.Name = $naam; $lo.TableStyle = 'Savills'; $lo.ShowTableStyleRowStripes = $false; $lo.ShowTableStyleFirstColumn = $true
    $h = $lo.HeaderRowRange; $h.Font.Size = 8; $h.WrapText = $true; $h.VerticalAlignment = -4107; $ws.Rows.Item(7).RowHeight = 30
  }
  # Laadt een query uit het werkboek als tabel, met de kop op de opgegeven cel. Opmaak en kolombreedtes blijven staan bij vernieuwen.
  function QueryTabel($ws, [string]$query, [string]$cel) {
    $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=`"$query`";Extended Properties=`"`""
    $lo = $ws.ListObjects.Add(0, $conn, [Type]::Missing, 1, $ws.Range($cel))
    $qt = $lo.QueryTable; $qt.CommandType = 2; $qt.CommandText = "SELECT * FROM [$query]"
    $qt.RowNumbers = $false; $qt.PreserveFormatting = $true; $qt.AdjustColumnWidth = $false; $qt.RefreshStyle = 1
    $qt.RefreshOnFileOpen = $true; $qt.BackgroundQuery = $false                                      # eerst klaar met ophalen, dan pas verder: zo sla je nooit een half vernieuwd bestand op
    try { [void]$qt.Refresh($false) }
    catch { throw "De query '$query' kon de regels niet ophalen. Open Excel, meld je aan bij SharePoint (Gegevens > Gegevens ophalen > Instellingen voor gegevensbron) en probeer het opnieuw. Melding van Excel: $($_.Exception.Message)" }
    try { $qt.WorkbookConnection.Name = "Query - $query" } catch {}                                   # de naam die Excel zelf ook geeft
    $lo
  }
  function Kolom($lo, [string]$naam) { foreach ($c in $lo.ListColumns) { if ($c.Name -eq $naam) { return $c } }; $null }
  function Logo($ws, [int]$kolom) {
    if (-not (Test-Path $logo)) { return }
    $cel = $ws.Cells.Item(1, $kolom); $links = [double]$cel.Left + [double]$cel.Width - 44
    [void]$ws.Shapes.AddPicture($logo, 0, -1, $links, 3, 44, 44)
  }
  function Rechts($lo, [string[]]$namen) { foreach ($n in $namen) { $r = $lo.ListColumns.Item($n).Range; $r.HorizontalAlignment = -4152; $r.IndentLevel = 1 } }   # getallen rechts, met wat lucht naar de volgende kolom
  function Vast($ws, [int]$rij, [int]$kolom) { $ws.Activate(); $w = $xl.ActiveWindow; $w.FreezePanes = $false; $w.SplitRow = $rij; $w.SplitColumn = $kolom; $w.FreezePanes = $true; [void]$ws.Range('B8').Select() }
  function Breedtes($ws, [double[]]$b) { for ($i = 0; $i -lt $b.Count; $i++) { $ws.Columns.Item(2 + $i).ColumnWidth = $b[$i] } }

  # ---------- 1. de regels: hier komt later de tabel van de SharePoint-query ----------
  $ws1 = $wb.Worksheets.Item(1)
  $koppen1 = 'FLOW ID', 'Client', 'One off / recurring', 'Property (city, address)', 'Type', 'Purpose', 'Team', 'Projected month', 'Secured Fee', 'Instruction status', 'Invoiced amount', 'Invoice nr.', 'Invoice date', 'Opportunity number', 'Client in Dynamics?'
  $sub1 = if ($mTekst) { 'Eén regel per opdracht, uit de SharePoint-lijst. Typ hier niets: wijzig een regel in SharePoint en kies daarna Gegevens > Alles vernieuwen.' }
          else { 'Eén regel per opdracht. Deze voorbeeldregels maken plaats voor de tabel uit SharePoint; zie het tabblad Lees mij.' }
  Kop $ws1 "<<<$Jaar>>>" "Prognose $Jaar" $sub1 "REGELS $Jaar" $koppen1.Count (K 'FFDF00')
  $rijen1 = @(
    , @(6001, 'Voorbeeld Bank N.V.', 'One off', 'Amsterdam, Voorbeeldstraat 1', 'Office', 'Loan security - new/refi', 'Banking', $null, 0, 'Invoiced', 4750, 'INV07200001', (& $datum $Jaar 1 18), 'OPPO050001', 'Y')
    , @(6002, 'Voorbeeld Bank N.V.', 'One off', 'Utrecht, Stationsplein 10', 'Retail', 'Loan security - new/refi', 'Banking', $null, 0, 'Invoiced', 3250, 'INV07200014', (& $datum $Jaar 2 3), 'OPPO050002', 'Y')
    , @(6003, 'Demo Vastgoedfonds', 'Recurring', 'Portefeuille Noord', 'Residential', 'Accounts', 'Residential', $null, 0, 'Invoiced', 8500, 'INV07200020', (& $datum $Jaar 2 22), 'OPPO050003', 'Y')
    , @(6004, 'Demo Vastgoedfonds', 'Recurring', 'Portefeuille Noord', 'Residential', 'Accounts', 'Residential', 'Jun', 8500, 'Running', $null, $null, $null, 'OPPO050003', 'Y')
    , @(6005, 'Proef Investors B.V.', 'One off', 'Rotterdam, Havenweg 5', 'Industrial', 'Acquisition / disposal', 'International', 'Mar', 8000, 'Running', $null, $null, $null, 'OPPO050004', 'N')
    , @(6006, 'Proef Investors B.V.', 'Recurring', 'Logistiek Zuid', 'Industrial', 'Accounts', 'International', 'Dec', 11000, 'Running', $null, $null, $null, 'OPPO050005', 'Y')
    , @(6007, 'Test Hotels B.V.', 'One off', 'Den Haag, Plein 3', 'Hotel', 'Other', 'Specials', 'Dec', -1250, 'Accrual - YE', $null, $null, $null, 'OPPO050006', 'Y')
    , @(6008, 'Test Hotels B.V.', 'One off', 'Maastricht, Markt 8', 'Hotel', 'Loan security - monitoring', 'Specials', $null, 0, 'Cancelled', $null, $null, $null, 'OPPO050007', 'Y')
  )
  if ($mTekst) {
    # De query komt in het werkboek en laadt direct op dit blad: de kop op rij 7, de eerste regel op rij 8.
    [void]$wb.Queries.Add($qNaam, $mTekst)
    $lo1 = QueryTabel $ws1 $qNaam 'B7'
    TabelOpmaak $ws1 $lo1 "Regels$Jaar"
    $namen = @($lo1.ListColumns | ForEach-Object Name)
    $mist = @($koppen1 | Where-Object { $namen -notcontains $_ }); $extra = @($namen | Where-Object { $koppen1 -notcontains $_ })
    "query '$qNaam': $($lo1.ListRows.Count) regels, $($namen.Count) kolommen"
    if ($mist.Count) { "let op: deze kolommen mist de query: $($mist -join ', ')" }
    if ($extra.Count) { "let op: deze kolommen kent het dashboard niet: $($extra -join ', ')" }
  }
  else { $lo1 = Tabel $ws1 "Regels$Jaar" $koppen1 $rijen1 }
  if ($lo1.ListRows.Count -gt 0) {
    foreach ($p in @(@('Secured Fee', $fmtGetal), @('Invoiced amount', $fmtGetal), @('Invoice date', $fmtDatum))) { $c = Kolom $lo1 $p[0]; if ($c) { $c.DataBodyRange.NumberFormatLocal = $p[1] } }
    $c = Kolom $lo1 'FLOW ID'; if ($c) { $c.DataBodyRange.HorizontalAlignment = -4131 }
  }
  Rechts $lo1 @(@('Secured Fee', 'Invoiced amount') | Where-Object { Kolom $lo1 $_ })
  $c = Kolom $lo1 'Invoice date'; if ($c) { $c.Range.HorizontalAlignment = -4131 }
  if ($mTekst -and $lo1.ListRows.Count -gt 0) {
    # Controle op de vorm van wat er geladen is, zonder namen of bedragen: getal, tekst of leeg, en welke maanden en statussen er voorkomen.
    foreach ($n in 'Projected month', 'Secured Fee', 'Invoiced amount', 'Invoice date') {
      $c = Kolom $lo1 $n; if (-not $c) { continue }
      $getal = 0; $tekst = 0; $leeg = 0; $tijd = 0
      foreach ($x in @($c.DataBodyRange.Value2)) {
        if ($null -eq $x -or "$x" -eq '') { $leeg++ } elseif ($x -is [string]) { $tekst++ }
        else { $getal++; if ([math]::Abs([double]$x - [math]::Round([double]$x)) -gt 1e-6) { $tijd++ } }
      }
      "  ${n}: $getal getal, $tekst tekst, $leeg leeg" + $(if ($n -eq 'Invoice date' -and $tijd) { " - let op: $tijd met een tijdstip erbij" } else { '' })
    }
    foreach ($n in 'Projected month', 'Instruction status', 'Team') {
      $c = Kolom $lo1 $n; if (-not $c) { continue }
      $soorten = @($c.DataBodyRange.Value2) | ForEach-Object { if ($null -eq $_ -or "$_" -eq '') { '(leeg)' } else { "$_" } } | Group-Object | Sort-Object Count -Descending
      "  ${n}: " + (($soorten | Select-Object -First 25 | ForEach-Object { "$($_.Name) ($($_.Count))" }) -join ', ')
    }
  }
  Breedtes $ws1 @(12, 26, 13, 30, 13, 24, 14, 11, 13, 15, 13, 15, 12, 14, 11)
  Logo $ws1 (1 + $koppen1.Count); Vast $ws1 7 3

  # ---------- 2. de forecast: bovenaan wat er in vorige jaren is gefactureerd (ter vergelijking), onderaan de rij die je invult ----------
  $ws2 = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  $koppen2 = @('Jaar', 'Soort') + 'Jan', 'Feb', 'Mrt', 'Apr', 'Mei', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dec' + @('Totaal')
  Kop $ws2 'Forecast' 'Forecast' "Bovenaan wat er in vorige jaren per maand is gefactureerd, ter vergelijking. Je vult alleen de gele rij in: de forecast voor $Jaar, voor alle teams samen. Alle bedragen zijn een voorbeeld." 'FORECAST' $koppen2.Count (K '25273A')
  $rijen2 = @(
    , @(($Jaar - 3), 'Gefactureerd', 150000, 190000, 420000, 310000, 180000, 330000, 260000, 240000, 170000, 390000, 240000, 870000, $null)
    , @(($Jaar - 2), 'Gefactureerd', 165000, 215000, 480000, 365000, 190000, 385000, 290000, 300000, 185000, 450000, 255000, 1020000, $null)
    , @(($Jaar - 1), 'Gefactureerd', 185000, 230000, 545000, 410000, 205000, 420000, 320000, 345000, 210000, 505000, 275000, 1150000, $null)
    , @($Jaar, 'Forecast', 200000, 250000, 600000, 450000, 225000, 450000, 350000, 375000, 225000, 550000, 300000, 1250000, $null)
  )
  $lo2 = Tabel $ws2 'Forecast' $koppen2 $rijen2
  $lo2.ListColumns.Item('Totaal').DataBodyRange.Formula = '=SUM(Forecast[@[Jan]:[Dec]])'
  $lo2.DataBodyRange.NumberFormatLocal = $fmtGetal
  $lo2.ListColumns.Item('Jaar').DataBodyRange.NumberFormatLocal = '0'; $lo2.ListColumns.Item('Jaar').DataBodyRange.HorizontalAlignment = -4131
  $lo2.ListColumns.Item('Totaal').Range.Font.Bold = $true
  $lo2.ShowAutoFilterDropDown = $false
  $v = $lo2.ListColumns.Item('Soort').DataBodyRange.Validation; $v.Delete(); [void]$v.Add(3, 1, 1, ('Forecast,Gefactureerd' -replace ',', $lijstTeken)); $v.ShowError = $false; $v.IgnoreBlank = $true
  # vorige jaren in grijs; de rij die je invult met een lichtgele achtergrond onder de maanden
  $n2 = $rijen2.Count
  $ws2.Range($ws2.Cells.Item(8, 2), $ws2.Cells.Item(6 + $n2, 1 + $koppen2.Count)).Font.Color = $grijs
  $ws2.Range($ws2.Cells.Item(7 + $n2, 4), $ws2.Cells.Item(7 + $n2, 15)).Interior.Color = (K 'FFF6B8')
  Rechts $lo2 (@('Jan', 'Feb', 'Mrt', 'Apr', 'Mei', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dec', 'Totaal'))
  Breedtes $ws2 (@(9, 14) + (1..12 | ForEach-Object { 11 }) + @(13))
  Logo $ws2 (1 + $koppen2.Count); Vast $ws2 7 3

  # ---------- 3. de raamovereenkomsten ----------
  $ws3 = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  $koppen3 = 'Client', 'Asset', 'Valid until', 'Status', 'Type', 'Team', 'Planning', "Total Fee $Jaar", 'Total Fee Share', 'Q1', 'Q2', 'Q3', 'Q4', 'Feeshare %', 'Fee(share) info'
  Kop $ws3 'Framework Agreements' "Raamovereenkomsten $Jaar" 'Eén regel per afspraak. Status, Total Fee en Total Fee Share rekent Excel uit. De regels hieronder zijn een voorbeeld.' 'RAAMOVEREENKOMSTEN' $koppen3.Count (K '008A9C')
  $rijen3 = @(
    , @('Demo Vastgoedfonds', 'Portefeuille Noord', (& $datum ($Jaar + 1) 12 31), $null, 'Residential', 'Residential', 'Quarterly', $null, $null, 8500, 8500, 8500, 12500, -0.1, '10% feeshare')
    , @('Proef Investors B.V.', 'Logistiek Zuid', (& $datum $Jaar 12 31), $null, 'Industrial', 'International', 'Semi-annually', $null, $null, 0, 10750, 0, 11000, $null, $null)
    , @('Voorbeeld Bank N.V.', $null, 'Continuous', $null, 'Variable', 'Banking', 'Variable', $null, $null, 0, 0, 0, 0, $null, 'Prijsafspraak, geen vaste planning')
    , @('Test Hotels B.V.', 'Den Haag, Plein 3', (& $datum $Jaar 3 31), $null, 'Hotel', 'Specials', 'Annual', $null, $null, 37250, 0, 0, 0, $null, $null)
    , @('Kantoorfonds Voorbeeld', 'Kantoren Randstad', (& $datum ($Jaar - 1) 12 31), $null, 'Office', 'International', 'Annual', $null, $null, 0, 0, 27500, 0, $null, $null)
    , @('Zorgvastgoed Demo', 'Zorgportefeuille', (& $datum ($Jaar + 2) 6 30), $null, 'Healthcare', 'Specials', 'Annual', $null, $null, 0, 9250, 0, 0, $null, $null)
  )
  $lo3 = Tabel $ws3 'Raamovereenkomsten' $koppen3 $rijen3
  $lo3.ListColumns.Item('Status').DataBodyRange.Formula = '=IF([@[Valid until]]="","Unknown",IF(ISTEXT([@[Valid until]]),"Active",IF([@[Valid until]]<TODAY(),"Expired",IF([@[Valid until]]<TODAY()+90,"Renewal Due","Active"))))'
  $lo3.ListColumns.Item('Total Fee Share').DataBodyRange.Formula = '=SUM(Raamovereenkomsten[@[Q1]:[Q4]])*[@[Feeshare %]]'
  $lo3.ListColumns.Item("Total Fee $Jaar").DataBodyRange.Formula = '=SUM(Raamovereenkomsten[@[Q1]:[Q4]])+[@[Total Fee Share]]'
  $lo3.ListColumns.Item('Valid until').DataBodyRange.NumberFormatLocal = $fmtDatum; $lo3.ListColumns.Item('Valid until').DataBodyRange.HorizontalAlignment = -4131
  foreach ($n in "Total Fee $Jaar", 'Total Fee Share', 'Q1', 'Q2', 'Q3', 'Q4') { $lo3.ListColumns.Item($n).DataBodyRange.NumberFormatLocal = $fmtGetal }
  $lo3.ListColumns.Item('Feeshare %').DataBodyRange.NumberFormatLocal = '0%'
  $lo3.ListColumns.Item("Total Fee $Jaar").Range.Font.Bold = $true
  foreach ($paar in @(@('Team', 'Banking,Residential,International,Specials,Other'), @('Planning', 'Quarterly,Semi-annually,Annual,Variable'))) {
    $v = $lo3.ListColumns.Item($paar[0]).DataBodyRange.Validation; $v.Delete(); [void]$v.Add(3, 1, 1, ($paar[1] -replace ',', $lijstTeken)); $v.ShowError = $false; $v.IgnoreBlank = $true
  }
  $st = $lo3.ListColumns.Item('Status').DataBodyRange
  $fc = $st.FormatConditions.Add(1, 3, '="Expired"'); $fc.Font.Color = $rood; $fc.Font.Bold = $true
  $fc = $st.FormatConditions.Add(1, 3, '="Renewal Due"'); $fc.Font.Color = $oranje; $fc.Font.Bold = $true
  Rechts $lo3 @("Total Fee $Jaar", 'Total Fee Share', 'Q1', 'Q2', 'Q3', 'Q4', 'Feeshare %')
  Breedtes $ws3 @(26, 24, 12, 12, 13, 15, 15, 13, 12, 10, 10, 10, 10, 10, 34)
  Logo $ws3 (1 + $koppen3.Count); Vast $ws3 7 2

  # ---------- 3b. per maand: de hulpkolommen P t/m AM uit het bestand van 2026, op een eigen blad ----------
  # Elke kolom wordt op naam uit het regelsblad gehaald (koprij = rij 7), op hetzelfde rijnummer. Het blad hangt dus niet aan de
  # tabel van de query: die kan niets verplaatsen, en het blijft werken nadat de voorbeeldtabel is vervangen door de query.
  # De verwijzingen gaan via hele kolommen (INDEX op $A:$Z), zodat ook het verwijderen van hele rijen ze niet breekt.
  function Kl([int]$n) { $s = ''; while ($n -gt 0) { $s = [string][char](65 + (($n - 1) % 26)) + $s; $n = [math]::Floor(($n - 1) / 26) }; $s }
  $ws5 = $wb.Worksheets.Add([Type]::Missing, $ws1)
  $maxRij = 2000; $rN = 7 + $maxRij; $n1 = $koppen1.Count
  $bron = "'<<<$Jaar>>>'!`$A:`$Z"
  $mndKop = 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dec'     # zoals in de kolom Projected month
  $kA = 2; $kZ = 1 + $n1; $s1 = $kZ + 1; $s2 = $s1 + 11; $i1 = $s2 + 1; $i2 = $i1 + 11             # links B-P, Secured Q-AB, Invoiced AC-AN
  $kol = @{}; for ($j = 0; $j -lt $n1; $j++) { $kol[$koppen1[$j]] = Kl (2 + $j) }
  $cM = $kol['Projected month']; $cF = $kol['Secured Fee']; $cS = $kol['Instruction status']; $cI = $kol['Invoiced amount']; $cD = $kol['Invoice date']; $cC = $kol['Client']
  Kop $ws5 'Per maand' "Per maand $Jaar" "Per regel het bedrag in de maand, zoals in het bestand van 2026: eerst wat secured is en nog niet gefactureerd, daarna wat gefactureerd is. Excel rekent dit blad zelf uit vanuit het blad <<<$Jaar>>>; je vult hier niets in." '' ($n1 + 24) (K 'BDD9DE')
  # rij 7: de koppen. Links dezelfde namen als in het regelsblad, daarna de maanden als tekst en de maanden als datum (de eerste van de maand).
  for ($j = 0; $j -lt $n1; $j++) { $ws5.Cells.Item(7, 2 + $j).Formula = [string]$koppen1[$j] }
  for ($m = 0; $m -lt 12; $m++) {
    $ws5.Cells.Item(7, $s1 + $m).Formula = [string]$mndKop[$m]
    $ws5.Cells.Item(7, $i1 + $m).Formula = ([double](& $datum $Jaar ($m + 1) 1)).ToString([cultureinfo]::InvariantCulture)
  }
  # de datumkoppen tonen dezelfde maandnaam als het eerste blok (de waarde blijft de datum, daar rekenen de formules mee)
  for ($m = 0; $m -lt 12; $m++) { $ws5.Cells.Item(7, $i1 + $m).NumberFormatLocal = '"' + $mndKop[$m] + '"' }
  # rij 4 (verborgen): in welke kolom van het regelsblad staat deze kolomnaam
  $ws5.Range("$(Kl $kA)4:$(Kl $kZ)4").Formula = "=MATCH($(Kl $kA)`$7,INDEX($bron,7,0),0)"
  # rij 4 onder de maanden: de andere schrijfwijze van de maand (Mrt/Mar, Mei/May, Okt/Oct), zodat een regel bij beide meetelt
  $mndAnders = 'Jan', 'Feb', 'Mrt', 'Apr', 'Mei', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
  for ($m = 0; $m -lt 12; $m++) { $ws5.Cells.Item(4, $s1 + $m).Formula = [string]$mndAnders[$m] }
  $ws5.Rows.Item(4).Hidden = $true
  # de regels zelf, op hetzelfde rijnummer als in het regelsblad
  $ws5.Range("$(Kl $kA)8:$(Kl $kZ)$rN").Formula = "=IF(INDEX($bron,ROW(),$(Kl $kA)`$4)=`"`",`"`",INDEX($bron,ROW(),$(Kl $kA)`$4))"
  # Secured - NOT invoiced en Invoiced: dezelfde formules als in 2026
  $ws5.Range("$(Kl $s1)8:$(Kl $s2)$rN").Formula = "=IF(OR(`$${cS}8=`"Invoiced`",`$${cS}8=`"Accrual - YE`"),0,IF(OR(`$${cM}8=$(Kl $s1)`$7,`$${cM}8=$(Kl $s1)`$4),`$${cF}8,`"`"))"
  $ws5.Range("$(Kl $i1)8:$(Kl $i2)$rN").Formula = "=IF(`$${cD}8<$(Kl $i1)`$7,`"`",IF(`$${cD}8<EDATE($(Kl $i1)`$7,1),`$${cI}8,`"`"))"
  # rij 6: de totalen, bovenaan omdat het aantal regels wisselt. Rij 5: de naam van elk blok met het jaartotaal.
  $ws5.Range("$(Kl $kA)6").Formula = 'Totaal'
  $ws5.Range("${cC}6").Formula = "=COUNTIF(${cC}8:${cC}$rN,`"?*`")"                                 # het aantal regels, om naast het regelsblad te leggen
  foreach ($c in @($cF, $cI)) { $ws5.Range("${c}6").Formula = "=SUM(${c}8:${c}$rN)" }
  $ws5.Range("$(Kl $s1)6:$(Kl $i2)6").Formula = "=SUM($(Kl $s1)8:$(Kl $s1)$rN)"
  # Het jaartotaal staat rechts in de band, in twee samengevoegde cellen: één kolom is te smal voor een bedrag in de miljoenen.
  $ws5.Range("$(Kl $s1)5").Formula = 'Secured - NOT invoiced'; $ws5.Range("$(Kl ($s2 - 2))5").Formula = 'Jaar'; $ws5.Range("$(Kl ($s2 - 1))5").Formula = "=SUM($(Kl $s1)6:$(Kl $s2)6)"
  $ws5.Range("$(Kl $i1)5").Formula = 'Invoiced'; $ws5.Range("$(Kl ($i2 - 2))5").Formula = 'Jaar'; $ws5.Range("$(Kl ($i2 - 1))5").Formula = "=SUM($(Kl $i1)6:$(Kl $i2)6)"
  foreach ($k in @($s2, $i2)) { $ws5.Range("$(Kl ($k - 1))5:$(Kl $k)5").Merge() }
  $ws5.Range("$(Kl $kA)5").Formula = "=IF(ISNA(SUM($(Kl $kA)4:$(Kl $kZ)4)),`"Let op: niet elke kolom is gevonden in het blad <<<$Jaar>>>. De kolomnamen moeten daar op rij 7 staan en precies zo heten als hier.`",IF(INDEX($bron,$($rN + 1),${cC}4)<>`"`",`"Let op: meer dan $maxRij regels. Kopieer de onderste rij van dit blad verder naar beneden.`",`"`"))"
  # opmaak
  $fmtStreep = "$fmtGetal;-$fmtGetal;`"-`""                                                         # in de totalen: een nul als streepje
  $fmtLeeg = "$fmtGetal;-$fmtGetal;"                                                                # in de regels: een nul blijft leeg, zodat alleen de bedragen opvallen
  $ws5.Rows.Item(3).RowHeight = 20; $ws5.Range('B3').VerticalAlignment = -4160                      # wat lucht onder de uitleg: rij 4 is verborgen
  $r = $ws5.Range("$(Kl $kA)5"); $r.Font.Color = $rood; $r.Font.Bold = $true; $r.VerticalAlignment = -4108
  # rij 5: per blok een gekleurde band met links de naam en rechts het jaartotaal
  $ws5.Rows.Item(5).RowHeight = 20
  $r = $ws5.Range("$(Kl $s1)5:$(Kl $s2)5"); $r.Interior.Color = (K 'BDD9DE'); $r.Font.Bold = $true; $r.VerticalAlignment = -4108
  $r = $ws5.Range("$(Kl $i1)5:$(Kl $i2)5"); $r.Interior.Color = (K '008A9C'); $r.Font.Bold = $true; $r.Font.Color = (K 'FFFFFF'); $r.VerticalAlignment = -4108
  foreach ($c in @((Kl $s1), (Kl $i1))) { $r = $ws5.Range("${c}5"); $r.HorizontalAlignment = -4131; $r.IndentLevel = 1 }
  foreach ($k in @($s2, $i2)) {
    $r = $ws5.Range("$(Kl ($k - 1))5:$(Kl $k)5"); $r.NumberFormatLocal = $fmtGetal; $r.HorizontalAlignment = -4152; $r.IndentLevel = 1
    $r = $ws5.Range("$(Kl ($k - 2))5"); $r.HorizontalAlignment = -4152; $r.Font.Bold = $false
  }
  # rij 6: de totalen als één lichte balk over de hele breedte, vet, met een nul als streepje net als in de regels eronder
  $ws5.Rows.Item(6).RowHeight = 22
  $r = $ws5.Range("$(Kl $kA)6:$(Kl $i2)6"); $r.Interior.Color = (K 'F3EFEB'); $r.Font.Bold = $true; $r.VerticalAlignment = -4108
  $r = $ws5.Range("${cC}6"); $r.NumberFormatLocal = '[=1]0" regel";0" regels"'; $r.Font.Bold = $false; $r.Font.Color = $grijs; $r.HorizontalAlignment = -4131
  $r = $ws5.Range("$(Kl $s1)6:$(Kl $i2)6"); $r.NumberFormatLocal = $fmtStreep
  # rij 7: de koppen, zoals de kop van de tabellen op de andere bladen
  $r = $ws5.Range("$(Kl $kA)7:$(Kl $i2)7"); $r.Font.Color = $grijs; $r.Font.Size = 8; $r.WrapText = $true; $r.VerticalAlignment = -4107; $ws5.Rows.Item(7).RowHeight = 30
  $b = $r.Borders.Item(9); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $navy
  # de regels: bedragen rechts met wat lucht naar de volgende kolom, FLOW ID vet zoals de eerste kolom van de tabellen
  foreach ($c in @($cF, $cI)) { $r = $ws5.Range("${c}6:${c}$rN"); $r.NumberFormatLocal = $fmtGetal; $r.HorizontalAlignment = -4152; $r.IndentLevel = 1; $r = $ws5.Range("${c}7"); $r.HorizontalAlignment = -4152; $r.IndentLevel = 1 }
  $r = $ws5.Range("$(Kl $s1)8:$(Kl $i2)$rN"); $r.NumberFormatLocal = $fmtLeeg
  $r = $ws5.Range("$(Kl $s1)6:$(Kl $i2)$rN"); $r.HorizontalAlignment = -4152; $r.IndentLevel = 1
  $r = $ws5.Range("${cD}8:${cD}$rN"); $r.NumberFormatLocal = $fmtDatum; $r.HorizontalAlignment = -4131
  $r = $ws5.Range("$(Kl $kA)8:$(Kl $kA)$rN"); $r.HorizontalAlignment = -4131; $r.Font.Bold = $true
  # afdrukken en PDF: liggend, alle kolommen op één pagina breed, de koppen op elke pagina.
  # Een afdrukbereik dat meegroeit met het aantal regels (OFFSET in de naam Print_Area) negeert Excel; daarom staat er geen afdrukbereik.
  try { $ps = $ws5.PageSetup; $ps.Orientation = 2; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false; $ps.PrintTitleRows = '$5:$7' }
  catch { "let op: afdrukinstellingen van Per maand niet gezet ($($_.Exception.Message))" }
  # een lichte lijn onder elke gevulde regel (de formule van voorwaardelijke opmaak telt vanaf de actieve cel: B8)
  [void]$ws5.Range("$(Kl $kA)8").Select()
  $fc = $ws5.Range("$(Kl $kA)8:$(Kl $i2)$rN").FormatConditions.Add(2, [Type]::Missing, "=`$${cC}8<>`"`"")
  $b = $fc.Borders.Item(-4107); $b.LineStyle = 1; $b.Color = $lijn
  [void]$ws5.Range("$(Kl $kA)7:$(Kl $i2)$rN").AutoFilter()
  Breedtes $ws5 (@(12, 26, 13, 30, 13, 24, 14, 11, 13, 15, 13, 15, 12, 14, 11) + (1..24 | ForEach-Object { 11 }))
  Logo $ws5 (1 + $n1); Vast $ws5 7 3

  # ---------- 4. uitleg ----------
  $ws4 = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  Kop $ws4 'Lees mij' "Zo werkt dit werkboek" "Prognose ${Jaar}: de regels uit SharePoint, de forecast en de raamovereenkomsten in één bestand voor het dashboard." '' 1 (K '92939C')
  $ws4.Columns.Item(2).ColumnWidth = 120
  $tekst = @(
    @('k', 'Wat staat waar'),
    @('t', "<<<$Jaar>>> - de regels, één per opdracht. Dit tabblad komt uit SharePoint en wordt ververst met de query."),
    @('t', "Per maand: per regel het bedrag in de maand, zoals de kolommen P t/m AM in het bestand van 2026. Eerst Secured - NOT invoiced, daarna Invoiced, met de totalen bovenaan. Excel rekent dit blad zelf uit; je vult er niets in. Het dashboard leest het niet."),
    @('t', "Forecast: je vult één rij in, de gele: wat we in $Jaar per maand verwachten. De kolom Totaal rekent Excel uit."),
    @('t', 'De rijen Gefactureerd daarboven laten zien wat er in vorige jaren per maand is gefactureerd. Neem ze over uit de rij Invoiced van de oude prognosebestanden, of uit het dashboard (Instellingen, Vorige jaren en forecast, Bekijk). Het dashboard gebruikt ze ook als vorige jaren, als het die nog niet kent. In SharePoint onthoudt het dashboard niets, dus daar zijn deze rijen de vorige jaren.'),
    @('t', 'Framework Agreements: de raamovereenkomsten. Houd dit zelf bij. Status, Total Fee en Total Fee Share rekent Excel uit.'),
    @('t', '')
  )
  if ($mTekst) { $tekst += @(
    @('k', 'De regels uit SharePoint'),
    @('t', "De tabel op het tabblad <<<$Jaar>>> hangt aan de SharePoint-lijst, via de query $qNaam. Je hoeft niets te koppelen: Excel haalt de regels op als je het bestand opent en als je Gegevens > Alles vernieuwen kiest."),
    @('t', 'Vraagt Excel je om aan te melden? Kies Microsoft-account en meld je aan met je account van het werk. Lukt het ophalen niet, dan blijven de regels van de vorige keer staan.'),
    @('t', 'Typ niets in de tabel zelf: bij het vernieuwen wordt dat overschreven. Wijzig een regel in SharePoint.'),
    @('t', "De query haalt 15 kolommen uit de lijst en geeft ze de namen die het dashboard kent. Bekijken of aanpassen: Gegevens > Query's en verbindingen, dubbelklik op $qNaam."),
    @('t', '')
  ) }
  else { $tekst += @(
    @('k', 'De SharePoint-query koppelen (één keer)'),
    @('t', "1. Zet in SharePoint de standaardweergave van de lijst op precies de 15 kolommen van het tabblad <<<$Jaar>>>, met dezelfde namen."),
    @('t', "2. Ga naar het tabblad <<<$Jaar>>>. Selecteer de hele rijen van de voorbeeldtabel (rij 7 tot en met de laatste regel), klik rechts en kies Verwijderen."),
    @('t', '3. Kies Gegevens > Gegevens ophalen > Uit onlineservices > Uit SharePoint Online-lijst. Plak het adres van de site (niet van de lijst), kies implementatie 2.0 en weergave Standaard.'),
    @('t', '4. Kies de lijst en daarna Laden naar > Tabel > Bestaand werkblad, cel B7.'),
    @('t', '5. Heeft de tabel een andere kleur gekregen? Klik in de tabel en kies bij Tabelontwerp de stijl Savills (bovenaan, onder Aangepast).'),
    @('t', '6. Zet bij Gegevens > Query''s en verbindingen > Eigenschappen het vinkje Vernieuwen bij openen van bestand aan.'),
    @('t', '')
  ) }
  $tekst += @(
    @('k', 'Elke keer dat je het dashboard bijwerkt'),
    @('t', '1. Open dit werkboek en kies Gegevens > Alles vernieuwen. Wacht tot Excel klaar is.'),
    @('t', '2. Sla het op.'),
    @('t', '3. Sleep het bestand in het dashboard. Dat leest de drie tabbladen in één keer.'),
    @('t', ''),
    @('k', 'Het blad Per maand doorsturen'),
    @('t', 'Klik rechts op het tabblad Per maand, kies Verplaatsen of kopiëren, vink Kopie maken aan en kies (nieuwe map). Selecteer in de kopie alles, kopieer, en plak als waarden. Zo stuur je alleen de cijfers mee, zonder de query naar SharePoint.'),
    @('t', ''),
    @('k', 'Laat dit staan'),
    @('t', "De naam van het tabblad <<<$Jaar>>>: daaraan ziet het dashboard welk jaar het is."),
    @('t', 'De namen van de tabbladen Forecast en Framework Agreements, en de namen van de kolommen. Kolommen toevoegen mag; de volgorde maakt niet uit.'),
    @('t', 'De plek van de tabel met regels: de kolomnamen op rij 7, de eerste regel op rij 8. Het blad Per maand zoekt elke kolom op zijn naam in rij 7 en leest de regel op hetzelfde rijnummer.'),
    @('t', 'De woorden Forecast en Gefactureerd in de kolom Soort: daaraan ziet het dashboard welke rij de forecast is.'),
    @('t', 'Vorige jaren per team staan niet in dit werkboek. Die onthoudt het dashboard als je de oude prognosebestanden toevoegt, behalve in SharePoint.')
  )
  $rij = 7
  foreach ($t in $tekst) { $c = $ws4.Cells.Item($rij, 2); $c.Value2 = [string]$t[1]; $c.WrapText = $true; $c.VerticalAlignment = -4160; if ($t[0] -eq 'k') { $c.Font.Bold = $true; $c.Font.Size = 11 }; $rij++ }
  $ws4.Range($ws4.Cells.Item(7, 2), $ws4.Cells.Item($rij, 2)).Rows.AutoFit() | Out-Null
  Logo $ws4 2

  $ws1.Activate(); [void]$ws1.Range('B8').Select()
  if (Test-Path $Uit) { Remove-Item $Uit -Force }
  $wb.SaveAs($Uit, 51)
  if ($Pdf) { $pdfPad = [IO.Path]::ChangeExtension($Uit, '.pdf'); foreach ($ws in $ws1, $ws5, $ws2, $ws3, $ws4) { $ws.PageSetup.Orientation = 2; $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = 1 }; $wb.ExportAsFixedFormat(0, $pdfPad); "pdf: $pdfPad" }
  "gemaakt: $Uit ($([math]::Round((Get-Item $Uit).Length / 1kb)) kB)"
}
finally {
  if ($wb) { try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Start-Sleep -Seconds 2
  foreach ($id in $mijn) { $p = Get-Process -Id $id -ErrorAction SilentlyContinue; if ($p) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue } }   # alleen het Excel dat dit script zelf startte
}


