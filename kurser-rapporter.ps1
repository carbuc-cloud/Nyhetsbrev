<#
  Kurser och rapportdatum för nyhetsbrevet.
  Läses in av nyhetsbrev.ps1. Om filen saknas, eller om något här går fel, skickas mejlet som vanligt utan sektionen.

  kurser.txt        vilka kurser som hämtas (Yahoo Finance för aktier, Avanza för fonder)
  rapportdatum.txt  kommande rapporter och stämmor, som du fyller på själv
  Börsvärde och P/E räknas ut från Yahoo Finance rapportdata (se KR-Fundamenta).

  Valfria inställningar i installningar.json (annars gäller standardvärdena):
    "kursLarmProcent": 3        markera innehav som rört sig minst så här mycket under dagen
    "rapportDagarFramat": 30    hur långt fram rapportkalendern visar
#>

function KR-Las-Rader([string]$fil) {
    if (-not (Test-Path $fil)) { return @() }
    $ut = @()
    foreach ($rad in (Get-Content $fil -Encoding UTF8)) {
        $r = $rad.Trim()
        if ($r -eq '' -or $r.StartsWith('#')) { continue }
        $ut += , @($r.Split('|') | ForEach-Object { $_.Trim() })
    }
    return $ut
}

function KR-Hamta-Json([string]$url) {
    $ua = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36'
    for ($forsok = 1; $forsok -le 2; $forsok++) {
        try { return Invoke-RestMethod -Uri $url -UseBasicParsing -UserAgent $ua -TimeoutSec 15 -Headers @{ Accept = 'application/json' } }
        catch {
            if ($forsok -lt 2 -and $_.Exception.Message -match '429|503|timed out') { Start-Sleep -Seconds 5; continue }
            throw
        }
    }
}

function KR-Procent($nu, $da) {
    if ($null -eq $nu -or $null -eq $da -or [double]$da -eq 0) { return $null }
    return ([double]$nu / [double]$da - 1) * 100
}

# Aktie från Yahoo Finance: senaste kurs, förändring senaste handelsdag, 1 vecka och i år
function KR-Kurs-Yahoo([string]$symbol) {
    $d = KR-Hamta-Json "https://query1.finance.yahoo.com/v8/finance/chart/$([uri]::EscapeDataString($symbol))?range=1y&interval=1d"
    $res = $d.chart.result[0]
    if (-not $res) { throw "inget svar för $symbol" }
    $start = [datetime]'1970-01-01'
    $dagar = @()
    $stang = $res.indicators.quote[0].close
    for ($i = 0; $i -lt $res.timestamp.Count; $i++) {
        if ($null -eq $stang[$i]) { continue }
        $dagar += [pscustomobject]@{ Dag = $start.AddSeconds([double]$res.timestamp[$i]).ToLocalTime().Date; Kurs = [double]$stang[$i] }
    }
    if ($dagar.Count -lt 2) { throw "för lite kursdata för $symbol" }
    $senast = $dagar[-1].Kurs
    $tid = $dagar[-1].Dag
    if ($res.meta.regularMarketPrice) { $senast = [double]$res.meta.regularMarketPrice }
    if ($res.meta.regularMarketTime) { $tid = $start.AddSeconds([double]$res.meta.regularMarketTime).ToLocalTime() }
    $fore = @($dagar | Where-Object { $_.Dag -lt $tid.Date })
    $vecka = @($dagar | Where-Object { $_.Dag -le $tid.Date.AddDays(-7) })
    $arsskifte = @($dagar | Where-Object { $_.Dag.Year -lt $tid.Year })
    $fund = $null
    try { $fund = KR-Fundamenta $symbol $senast ([string]$res.meta.currency) } catch { }
    return [pscustomobject]@{
        Kurs  = $senast
        Valuta = [string]$res.meta.currency
        Borsvarde = if ($fund) { $fund.Borsvarde } else { $null }
        PE    = if ($fund) { $fund.PE } else { $null }
        Tid   = $tid
        Dag   = if ($fore.Count) { KR-Procent $senast $fore[-1].Kurs } else { $null }
        Vecka = if ($vecka.Count) { KR-Procent $senast $vecka[-1].Kurs } else { $null }
        IAr   = if ($arsskifte.Count) { KR-Procent $senast $arsskifte[-1].Kurs } else { $null }
    }
}

# Börsvärde och P/E räknas ut från Yahoos rapportdata: antal aktier gånger kurs, och börsvärde delat med
# vinsten de senaste fyra kvartalen (eller senaste helåret om kvartalen saknas).
# Börsvärdet räknar alla aktieslag till den här aktiens kurs, så det är en uppskattning.
function KR-Fundamenta([string]$symbol, [double]$kurs, [string]$valuta) {
    $slut = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $start = $slut - 86400 * 500
    $typer = 'quarterlyOrdinarySharesNumber,annualOrdinarySharesNumber,quarterlyNetIncomeCommonStockholders,annualNetIncomeCommonStockholders'
    $d = KR-Hamta-Json "https://query1.finance.yahoo.com/ws/fundamentals-timeseries/v1/finance/timeseries/$([uri]::EscapeDataString($symbol))?type=$typer&period1=$start&period2=$slut"
    $serie = @{}
    foreach ($r in $d.timeseries.result) {
        $typ = [string]@($r.meta.type)[0]
        $serie[$typ] = @($r.$typ | Where-Object { $_ -and $_.reportedValue } | Sort-Object asOfDate)
    }
    $aktier = $null
    foreach ($t in 'quarterlyOrdinarySharesNumber', 'annualOrdinarySharesNumber') {
        if (-not $aktier -and $serie[$t] -and $serie[$t].Count) { $aktier = [double]$serie[$t][-1].reportedValue.raw }
    }
    $vinst = $null; $vinstValuta = $null
    $kv = $serie['quarterlyNetIncomeCommonStockholders']
    if ($kv -and $kv.Count -ge 4) {
        $sista4 = @($kv[-4..-1])
        $spann = ([datetime]$sista4[3].asOfDate - [datetime]$sista4[0].asOfDate).TotalDays
        $farsk = ((Get-Date) - [datetime]$sista4[3].asOfDate).TotalDays
        if ($spann -lt 300 -and $farsk -lt 200) {
            $vinst = ($sista4 | ForEach-Object { [double]$_.reportedValue.raw } | Measure-Object -Sum).Sum
            $vinstValuta = [string]$sista4[3].currencyCode
        }
    }
    $ar = $serie['annualNetIncomeCommonStockholders']
    if ($null -eq $vinst -and $ar -and $ar.Count -and ((Get-Date) - [datetime]$ar[-1].asOfDate).TotalDays -lt 460) {
        $vinst = [double]$ar[-1].reportedValue.raw
        $vinstValuta = [string]$ar[-1].currencyCode
    }
    $borsvarde = if ($aktier) { $aktier * $kurs } else { $null }
    $pe = $null
    if ($borsvarde -and $null -ne $vinst) {
        if ($vinstValuta -and $valuta -and $vinstValuta -ne $valuta) {
            $fx = KR-Hamta-Json "https://query1.finance.yahoo.com/v8/finance/chart/$vinstValuta$valuta=X?range=5d&interval=1d"
            $vinst = $vinst * [double]$fx.chart.result[0].meta.regularMarketPrice
        }
        $pe = if ($vinst -gt 0) { $borsvarde / $vinst } else { -1 }
    }
    return [pscustomobject]@{ Borsvarde = $borsvarde; PE = $pe }
}

# Fond från Avanza: senaste NAV-kurs och utveckling
function KR-Kurs-AvanzaFond([string]$id) {
    $d = KR-Hamta-Json "https://www.avanza.se/_api/fund-guide/guide/$id"
    if ($null -eq $d.nav) { throw "inget NAV för fond $id" }
    $tid = $null
    if ($d.navDate) { try { $tid = [datetime]$d.navDate } catch { } }
    return [pscustomobject]@{
        Kurs  = [double]$d.nav
        Valuta = if ($d.currency) { [string]$d.currency } else { 'SEK' }
        Borsvarde = $null
        PE    = $null
        Tid   = $tid
        Dag   = $d.developmentOneDay
        Vecka = $d.developmentOneWeek
        IAr   = $d.developmentThisYear
    }
}

function KR-Hamta-Kurser([string]$mapp) {
    $ut = @()
    foreach ($r in (KR-Las-Rader (Join-Path $mapp 'kurser.txt'))) {
        if ($r.Count -lt 3) { continue }
        $rad = [pscustomobject]@{ Namn = $r[0]; Kalla = $r[1].ToLower(); Kod = $r[2]; Data = $null; Fel = $null }
        try {
            Start-Sleep -Milliseconds 400
            switch ($rad.Kalla) {
                'yahoo'       { $rad.Data = KR-Kurs-Yahoo $rad.Kod }
                'avanza-fond' { $rad.Data = KR-Kurs-AvanzaFond $rad.Kod }
                default       { throw "okänd källa '$($rad.Kalla)'" }
            }
        } catch {
            $rad.Fel = $_.Exception.Message
        }
        $ut += $rad
    }
    return $ut
}

function KR-Las-Rapporter([string]$mapp) {
    $ut = @()
    foreach ($r in (KR-Las-Rader (Join-Path $mapp 'rapportdatum.txt'))) {
        if ($r.Count -lt 3) { continue }
        try { $dag = [datetime]::ParseExact($r[0], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) } catch { continue }
        $handelse = $r[2]
        $osaker = $handelse.EndsWith('?')
        if ($osaker) { $handelse = $handelse.TrimEnd('?').Trim() }
        $ut += [pscustomobject]@{ Dag = $dag; Namn = $r[1]; Handelse = $handelse; Osaker = $osaker }
    }
    return $ut
}

# Små nyckeltal till bolagsnamnet: kurs, dagsförändring, börsvärde och P/E
function KR-Nyckeltal-Html($k, [bool]$medKurs) {
    $sv = [Globalization.CultureInfo]::GetCultureInfo('sv-SE')
    if (-not $k.Data) { return '' }
    $d = $k.Data
    $delar = @()
    if ($medKurs) {
        $kursTxt = $d.Kurs.ToString('N2', $sv) + $(if ($d.Valuta -eq 'SEK') { ' kr' } else { " $($d.Valuta)" })
        if ($null -ne $d.Dag) {
            $v = [double]$d.Dag
            $farg = if ($v -gt 0.005) { '#1a7f37' } elseif ($v -lt -0.005) { '#c62828' } else { '#4a5a6e' }
            $tecken = if ($v -gt 0.005) { '+' } elseif ($v -lt -0.005) { '−' } else { '' }
            $kursTxt += " <span style=""color:$farg;font-weight:600"">$tecken$([math]::Abs($v).ToString('0.0', $sv)) %</span>"
        }
        $delar += $kursTxt
    }
    if ($d.Borsvarde) {
        $b = [double]$d.Borsvarde
        $delar += 'Börsvärde ' + $(if ($b -ge 1e11) { ($b / 1e9).ToString('N0', $sv) + ' mdkr' } elseif ($b -ge 1e9) { ($b / 1e9).ToString('N1', $sv) + ' mdkr' } else { ($b / 1e6).ToString('N0', $sv) + ' mnkr' })
    }
    if ($null -ne $d.PE) {
        $delar += 'P/E ' + $(if ($d.PE -lt 0) { 'neg.' } else { ([double]$d.PE).ToString('N1', $sv) })
    }
    return ($delar -join ' · ')
}

# Bygger HTML-sektionen och ett tillägg till ämnesraden. Gör inga nätverksanrop.
function KR-Bygg-Sektion($kurser, $rapporter, [datetime]$nu, [double]$larm, [int]$dagarFramat) {
    $sv = [Globalization.CultureInfo]::GetCultureInfo('sv-SE')
    $enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
    $pct = {
        param($v, [bool]$fet)
        if ($null -eq $v) { return '<span style="color:#a0aab8">–</span>' }
        $v = [double]$v
        $farg = if ($v -gt 0.005) { '#1a7f37' } elseif ($v -lt -0.005) { '#c62828' } else { '#4a5a6e' }
        $tecken = if ($v -gt 0.005) { '+' } elseif ($v -lt -0.005) { '−' } else { '' }
        $txt = $tecken + [math]::Abs($v).ToString('0.0', $sv) + ' %'
        $vikt = if ($fet) { 'font-weight:700;' } else { '' }
        return "<span style=""color:$farg;$vikt"">$txt</span>"
    }
    $amne = @()
    $sb = New-Object System.Text.StringBuilder
    $td = 'padding:7px 6px;border-bottom:1px solid #eef1f5;font-size:14px'

    # --- Kurser ---
    if (@($kurser).Count -gt 0) {
        [void]$sb.Append("<tr><td style=""background:#ffffff;padding:22px 32px 8px 32px"">")
        [void]$sb.Append("<div style=""border-left:4px solid #1b6ca8;padding-left:12px;margin-bottom:10px""><span style=""font-size:20px;font-weight:700;color:#0b2545"">Kurser</span></div>")
        [void]$sb.Append("<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" style=""border-collapse:collapse"">")
        [void]$sb.Append("<tr style=""font-size:11px;letter-spacing:.5px;text-transform:uppercase;color:#8a97a8""><td style=""padding:4px 6px"">Innehav</td><td align=""right"" style=""padding:4px 6px"">Senast</td><td align=""right"" style=""padding:4px 6px"">Dag</td><td align=""right"" style=""padding:4px 6px"">1 v</td><td align=""right"" style=""padding:4px 6px"">I år</td></tr>")
        $felLista = @()
        $senasteTid = $null
        foreach ($k in $kurser) {
            if (-not $k.Data) { $felLista += $k.Namn; continue }
            $d = $k.Data
            $stor = ($null -ne $d.Dag) -and ([math]::Abs([double]$d.Dag) -ge $larm)
            if ($stor) {
                $v = [double]$d.Dag
                $amne += "$($k.Namn) $(if ($v -ge 0) { '+' } else { '−' })$([math]::Abs($v).ToString('0.0', $sv)) %"
            }
            if ($k.Kalla -eq 'yahoo' -and $d.Tid -and (-not $senasteTid -or $d.Tid -gt $senasteTid)) { $senasteTid = $d.Tid }
            $bakgrund = if ($stor) { 'background:#fff6e5;' } else { '' }
            $kurs = $d.Kurs.ToString('N2', $sv)
            $namnCell = & $enc $k.Namn
            if ($k.Kalla -eq 'avanza-fond' -and $d.Tid) { $namnCell += " <span style=""font-size:11px;color:#8a97a8"">NAV $($d.Tid.ToString('d MMM', $sv))</span>" }
            $smatt = KR-Nyckeltal-Html $k $false
            if ($smatt) { $namnCell += "<div style=""font-size:11px;font-weight:400;color:#8a97a8;margin-top:1px"">$smatt</div>" }
            [void]$sb.Append("<tr style=""$bakgrund""><td style=""$td;color:#14213d;font-weight:600"">$namnCell</td><td align=""right"" style=""$td;color:#22303f"">$kurs</td><td align=""right"" style=""$td"">$(& $pct $d.Dag $stor)</td><td align=""right"" style=""$td"">$(& $pct $d.Vecka $false)</td><td align=""right"" style=""$td"">$(& $pct $d.IAr $false)</td></tr>")
        }
        [void]$sb.Append("</table>")
        $not = @()
        if ($senasteTid) { $not += "Aktiekurser per $($senasteTid.ToString('d MMM HH:mm', $sv))" }
        $not += "markerade rader har rört sig minst $($larm.ToString('0.#', $sv)) % under dagen"
        if ($felLista.Count) { $not += "kunde inte hämta: $($felLista -join ', ')" }
        [void]$sb.Append("<div style=""font-size:11px;color:#8a97a8;margin:8px 0 6px 0"">$(& $enc (($not -join ', ') + '.'))</div>")
        [void]$sb.Append("</td></tr>")
    }

    # --- Rapportkalender ---
    $rapIdag = @()
    $rapImorgon = @()
    $idag = $nu.Date
    $kommande = @($rapporter | Where-Object { $_.Dag -ge $idag -and $_.Dag -le $idag.AddDays($dagarFramat) } | Sort-Object Dag, Namn)
    $aktier = @($kurser | Where-Object { $_.Kalla -eq 'yahoo' } | ForEach-Object { $_.Namn })
    $saknas = @($aktier | Where-Object { $n = $_; -not ($rapporter | Where-Object { $_.Namn -eq $n -and $_.Dag -ge $idag }) })
    [void]$sb.Append("<tr><td style=""background:#ffffff;padding:18px 32px 14px 32px;border-bottom:1px solid #e3e8ef"">")
    [void]$sb.Append("<div style=""border-left:4px solid #1b6ca8;padding-left:12px;margin-bottom:10px""><span style=""font-size:20px;font-weight:700;color:#0b2545"">Kommande rapporter</span> <span style=""font-size:12px;color:#8a97a8;margin-left:6px"">närmaste $dagarFramat dagarna</span></div>")
    if ($kommande.Count -eq 0) {
        [void]$sb.Append("<div style=""font-size:14px;color:#6b7a8f"">Inga rapporter eller stämmor inlagda de närmaste $dagarFramat dagarna.</div>")
    } else {
        [void]$sb.Append("<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" style=""border-collapse:collapse"">")
        foreach ($h in $kommande) {
            $kvar = ($h.Dag - $idag).Days
            if ($kvar -eq 0) { $etikett = 'Idag'; $ef = 'background:#c62828;color:#fff' }
            elseif ($kvar -eq 1) { $etikett = 'Imorgon'; $ef = 'background:#e8a317;color:#fff' }
            elseif ($kvar -le 7) { $etikett = "Om $kvar dagar"; $ef = 'background:#fdf0d5;color:#8a5a00' }
            else { $etikett = "Om $kvar dagar"; $ef = 'background:#e8eef6;color:#13315c' }
            if ($kvar -eq 0 -and $rapIdag -notcontains $h.Namn) { $rapIdag += $h.Namn }
            if ($kvar -eq 1 -and $rapImorgon -notcontains $h.Namn) { $rapImorgon += $h.Namn }
            $dagText = $h.Dag.ToString('ddd d MMM', $sv)
            $osakerText = if ($h.Osaker) { ' <span style="font-size:11px;color:#a0aab8">(ej bekräftat)</span>' } else { '' }
            [void]$sb.Append("<tr><td style=""$td;width:110px;color:#4a5a6e;white-space:nowrap"">$(& $enc $dagText)</td><td style=""$td;color:#14213d""><b>$(& $enc $h.Namn)</b> · $(& $enc $h.Handelse)$osakerText</td><td align=""right"" style=""$td;white-space:nowrap""><span style=""display:inline-block;padding:2px 8px;border-radius:999px;font-size:11px;$ef"">$etikett</span></td></tr>")
        }
        [void]$sb.Append("</table>")
    }
    if ($saknas.Count) {
        [void]$sb.Append("<div style=""font-size:11px;color:#8a97a8;margin-top:8px"">Inget kommande datum inlagt för: $(& $enc ($saknas -join ', ')). Lägg till i rapportdatum.txt.</div>")
    }
    [void]$sb.Append("</td></tr>")

    if ($rapIdag.Count) { $amne += "Rapport idag: $($rapIdag -join ', ')" }
    if ($rapImorgon.Count) { $amne += "Rapport imorgon: $($rapImorgon -join ', ')" }
    $etiketter = @{}
    foreach ($k in $kurser) { $e = KR-Nyckeltal-Html $k $true; if ($e) { $etiketter[$k.Namn] = $e } }
    return [pscustomobject]@{ Html = $sb.ToString(); Amne = ($amne -join ' · '); Etiketter = $etiketter }
}

# Huvudfunktionen som nyhetsbrev.ps1 anropar
function Hamta-KurserOchRapporter([string]$Mapp, [datetime]$Nu, $Installningar) {
    $larm = 3.0
    $dagarFramat = 30
    if ($Installningar -and $Installningar.kursLarmProcent) { $larm = [double]$Installningar.kursLarmProcent }
    if ($Installningar -and $Installningar.rapportDagarFramat) { $dagarFramat = [int]$Installningar.rapportDagarFramat }
    $kurser = @(KR-Hamta-Kurser $Mapp)
    foreach ($k in $kurser) { if ($k.Fel) { Logga "Kurs $($k.Namn): $($k.Fel)" } }
    $rapporter = @(KR-Las-Rapporter $Mapp)
    return KR-Bygg-Sektion $kurser $rapporter $Nu $larm $dagarFramat
}
