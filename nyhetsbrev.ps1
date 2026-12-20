<#
  Nyhetsbrev för dina innehav
  Hämtar nyheter om bolagen i innehav.txt, läser in texten från artiklarna och mejlar en sammanställning.

  Användning:
    .\nyhetsbrev.ps1               Hämtar nyheter sedan förra körningen och skickar mejl
    .\nyhetsbrev.ps1 -Forhandsvisa Sparar mejlet som forhandsvisning.html, skickar inget (lägg till -Visa för att öppna det)
    .\nyhetsbrev.ps1 -Timmar 24    Tar med nyheter från de senaste 24 timmarna (struntar i förra körningen)
#>
param(
    [switch]$Forhandsvisa,
    [switch]$Visa,
    [int]$Timmar = 0
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$ProgressPreference = 'SilentlyContinue'
$mapp = $PSScriptRoot
$loggfil = Join-Path $mapp 'logg.txt'
$senasteFil = Join-Path $mapp 'senaste-korning.txt'
$inloggningFil = Join-Path $mapp 'inloggning.xml'
$sv = [Globalization.CultureInfo]::GetCultureInfo('sv-SE')
$inv = [Globalization.CultureInfo]::InvariantCulture
$utf8 = New-Object Text.UTF8Encoding $false
$webblasare = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36'

function Logga([string]$text) {
    $rad = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $text
    Add-Content -Path $loggfil -Value $rad -Encoding UTF8
    Write-Host $rad
}

function Html([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }

function Ren-Text([string]$s) {
    if (-not $s) { return '' }
    $s = $s -replace '(?is)<(script|style)[^>]*>.*?</\1>', ' '
    $s = $s -replace '(?s)<[^>]+>', ' '
    $s = [System.Net.WebUtility]::HtmlDecode($s)
    $s = $s -replace '[\s\u00A0]+', ' '
    return $s.Trim()
}

function Hamta-Sida([string]$url) {
    $r = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 12 -UserAgent $webblasare -MaximumRedirection 5
    $bytes = $r.RawContentStream.ToArray()
    $html = $utf8.GetString($bytes)
    $huvud = if ($html.Length -gt 3000) { $html.Substring(0, 3000) } else { $html }
    if ($huvud -match '(?i)charset=["'']?(iso-8859-1|windows-1252|latin1)') {
        try { $html = [Text.Encoding]::GetEncoding(1252).GetString($bytes) } catch { $html = [Text.Encoding]::Latin1.GetString($bytes) }
    }
    return $html
}

function Meta([string]$html, [string]$namn) {
    $m = [regex]::Match($html, '(?is)<meta[^>]+(?:property|name)\s*=\s*["'']' + $namn + '["''][^>]*>')
    if (-not $m.Success) { return '' }
    $c = [regex]::Match($m.Value, '(?is)content\s*=\s*"([^"]*)"|content\s*=\s*''([^'']*)''')
    if (-not $c.Success) { return '' }
    return (Ren-Text ($c.Groups[1].Value + $c.Groups[2].Value))
}

# Läser in artikeln och plockar ut ingress och de första styckena
function Hamta-Artikeltext([string]$url, [int]$maxTecken) {
    $res = [pscustomobject]@{ Ingress = ''; Text = ''; Bild = ''; Sprak = '' }
    try { $html = Hamta-Sida $url } catch { return $res }
    $lang = [regex]::Match($html, '(?is)<html[^>]*\slang\s*=\s*["'']?([a-zA-Z]{2,3})')
    if ($lang.Success) { $res.Sprak = $lang.Groups[1].Value.ToLower() }
    $res.Ingress = Meta $html 'og:description'
    if (-not $res.Ingress) { $res.Ingress = Meta $html 'description' }
    $bild = Meta $html 'og:image'
    if ($bild -match '^https://') { $res.Bild = $bild }

    $kropp = $html
    $art = [regex]::Match($html, '(?is)<article[^>]*>(.*)</article>')
    if ($art.Success -and $art.Groups[1].Value.Length -gt 500) { $kropp = $art.Groups[1].Value }
    $kropp = $kropp -replace '(?is)<(script|style|nav|footer|aside|form|figure|header)[^>]*>.*?</\1>', ' '
    $stycken = @()
    $langd = 0
    $skrap = '(?i)cookie|prenumer|logga in|subscribe|sign in|annons|©|copyright|javascript|nyhetsbrev|newsletter|all rights reserved|läs också|läs mer:'
    foreach ($p in [regex]::Matches($kropp, '(?is)<p(?:\s[^>]*)?>(.*?)</p>')) {
        $t = Ren-Text $p.Groups[1].Value
        if ($t.Length -lt 60 -or $t -match $skrap) { continue }
        if ($res.Ingress -and ($t -eq $res.Ingress -or $res.Ingress.StartsWith($t) -or $t.StartsWith($res.Ingress))) { continue }
        if ($stycken -contains $t) { continue }
        $stycken += $t
        $langd += $t.Length
        if ($langd -ge $maxTecken) { break }
    }
    $text = ($stycken -join "`n`n")
    if ($text.Length -gt $maxTecken) {
        $klipp = $text.Substring(0, $maxTecken)
        $punkt = $klipp.LastIndexOf('. ')
        if ($punkt -gt $maxTecken * 0.5) { $klipp = $klipp.Substring(0, $punkt + 1) }
        $text = $klipp.TrimEnd() + ' …'
    }
    $res.Text = $text
    return $res
}

# Hämtar ett nyhetsflöde, med paus mellan anrop och ett nytt försök om servern ber oss vänta (429)
function Hamta-Flode([System.Net.WebClient]$wc, [string]$url) {
    for ($forsok = 1; $forsok -le 3; $forsok++) {
        Start-Sleep -Milliseconds 1200
        try { $doc = [xml]$wc.DownloadString($url); return ,$doc }
        catch {
            if ($forsok -lt 3 -and $_.Exception.Message -match '429|503') { Start-Sleep -Seconds (8 * $forsok); continue }
            throw
        }
    }
}

# Gissar språket från texten (när sidan inte själv anger språk). Sant = annat språk än sv/en/da/no.
function Ar-FelSprak([string]$text) {
    if (-not $text) { return $false }
    $bokstaver = ([regex]::Matches($text, '\p{L}')).Count
    if ($bokstaver -lt 20) { return $false }
    $ickeLatin = ([regex]::Matches($text, '[\p{IsCyrillic}\p{IsGreek}\p{IsArabic}\p{IsHebrew}\p{IsCJKUnifiedIdeographs}\p{IsHiragana}\p{IsKatakana}\p{IsHangulSyllables}\p{IsThai}\p{IsDevanagari}]')).Count
    if ($ickeLatin / $bokstaver -gt 0.2) { return $true }
    $ord = @([regex]::Matches($text.ToLower(), '\p{L}+') | ForEach-Object { $_.Value })
    $ok = @('och','att','det','som','för','med','på','är','av','till','inte','har','ett','om','den','från','efter','också','sig','vid','under','mot','nya','the','and','of','to','in','for','is','on','with','as','by','at','from','its','has','after','says','shares','was','are','will','og','er','til','af','ikke','fra','ble','skal','også','efter','etter','mod','mot')
    $annat = @('der','die','und','das','mit','für','ist','auf','nicht','ein','eine','sich','auch','le','la','les','des','et','est','une','du','pour','dans','sur','qui','el','los','las','del','y','que','por','con','una','il','di','che','della','per','het','een','van','voor','niet','zijn','się','nie','jest','oraz','dla','że','ja','ei','ovat','että','não','uma','do','da','em','para')
    $poangOk = @($ord | Where-Object { $ok -contains $_ }).Count
    $poangAnnat = @($ord | Where-Object { $annat -contains $_ }).Count
    return ($poangAnnat -ge 2 -and $poangAnnat -gt $poangOk)
}

function Ar-Utesluten([string]$text, $uteslut) {
    foreach ($u in $uteslut) {
        if ($u -and $text.IndexOf($u, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}

function Nod([System.Xml.XmlNode]$item, [string]$namn) {
    $n = $item.SelectSingleNode("*[local-name()='$namn']")
    if ($n) { return $n.InnerText } else { return '' }
}

try {
    # --- Läs inställningar och innehav ---
    $inst = Get-Content (Join-Path $mapp 'installningar.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $maxPerBolag = if ($inst.maxNyheterPerBolag) { [int]$inst.maxNyheterPerBolag } else { 5 }
    $maxTecken = if ($inst.maxTeckenPerNyhet) { [int]$inst.maxTeckenPerNyhet } else { 1200 }
    $bolag = @()
    $grupp = 'Aktier'
    foreach ($rad in (Get-Content (Join-Path $mapp 'innehav.txt') -Encoding UTF8)) {
        $r = $rad.Trim()
        if ($r -match '^#\s*Fonder') { $grupp = 'Fonder' }
        if ($r -eq '' -or $r.StartsWith('#')) { continue }
        $delar = $r.Split('|', 2)
        $namn = $delar[0].Trim()
        if ($delar.Count -eq 2 -and $delar[1].Trim() -ne '') { $sok = $delar[1].Trim() } else { $sok = '"' + $namn + '" (aktie OR aktien OR börsen OR vd OR rapport OR kvartal OR stock OR shares OR earnings OR CEO)' }
        # Ord med minustecken framför (-"Volvo Cars" eller -XC90) filtreras även bort av programmet självt
        $uteslut = @()
        foreach ($m in [regex]::Matches($sok, '(?:^|\s)-(?:"([^"]+)"|([^\s"()]+))')) {
            $uteslut += ($m.Groups[1].Value + $m.Groups[2].Value)
        }
        $bolag += [pscustomobject]@{ Namn = $namn; Sok = $sok; Grupp = $grupp; Uteslut = $uteslut }
    }
    if ($bolag.Count -eq 0) { throw 'innehav.txt innehåller inga bolag.' }

    # --- Bestäm tidsfönster ---
    $nu = Get-Date
    if ($Timmar -gt 0) {
        $fran = $nu.AddHours(-$Timmar)
    } elseif (Test-Path $senasteFil) {
        $fran = [datetime]::Parse((Get-Content $senasteFil -Raw).Trim(), $inv)
        if ($fran -lt $nu.AddHours(-48)) { $fran = $nu.AddHours(-48) }
    } else {
        $fran = $nu.AddHours(-[int]$inst.timmarBakatForstaGangen)
    }
    $timmarBakat = [math]::Ceiling(($nu - $fran).TotalHours) + 1

    $bingMarknad = @{ 'sv' = 'sv-SE'; 'en' = 'en-US'; 'da' = 'da-DK'; 'no' = 'nb-NO' }
    $googleUtgava = @{ 'sv' = 'hl=sv&gl=SE&ceid=SE:sv'; 'en' = 'hl=en-US&gl=US&ceid=US:en'; 'da' = 'hl=da&gl=DK&ceid=DK:da'; 'no' = 'hl=no&gl=NO&ceid=NO:no' }
    # Artiklar vars sida anger ett annat språk än dessa sorteras bort
    $tillatnaSprak = @('sv', 'en', 'da', 'no', 'nb', 'nn')

    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [Text.Encoding]::UTF8

    # --- Hämta nyheter per bolag ---
    $resultat = @()
    $totalt = 0
    foreach ($b in $bolag) {
        $sedda = @{}
        $artiklar = @()
        $fel = $null
        foreach ($sprak in $inst.sprak) {
            if (-not $bingMarknad.ContainsKey($sprak)) { continue }
            $poster = @()
            # 1) Bing Nyheter: ger direktlänk till artikeln och en sammanfattning
            try {
                $wc.Headers['User-Agent'] = $webblasare
                $q = [uri]::EscapeDataString($b.Sok)
                $url = "https://www.bing.com/news/search?q=$q&format=rss&mkt=$($bingMarknad[$sprak])&qft=sortbydate%3d%221%22&count=30"
                $xml = Hamta-Flode $wc $url
                foreach ($item in $xml.rss.channel.item) {
                    $lank = [string]$item.link
                    $m = [regex]::Match($lank, '[?&]url=([^&]+)')
                    if ($m.Success) { $lank = [uri]::UnescapeDataString($m.Groups[1].Value) }
                    $poster += [pscustomobject]@{
                        Rubrik = Ren-Text ([string]$item.title); Lank = $lank; Direkt = $true
                        Kalla = Nod $item 'Source'; Datum = [string]$item.pubDate; Sammanfattning = Ren-Text (Nod $item 'description')
                    }
                }
            } catch {
                Logga "$($b.Namn): Bing ($sprak) misslyckades: $($_.Exception.Message)"
            }
            # 2) Reserv: Google Nyheter (bara rubriker)
            if ($poster.Count -eq 0) {
                try {
                    $q = [uri]::EscapeDataString("$($b.Sok) when:$($timmarBakat)h")
                    $xml = Hamta-Flode $wc "https://news.google.com/rss/search?q=$q&$($googleUtgava[$sprak])"
                    foreach ($item in $xml.rss.channel.item) {
                        $kalla = Nod $item 'source'
                        $rubrik = [string]$item.title
                        if ($kalla -and $rubrik.EndsWith(" - $kalla")) { $rubrik = $rubrik.Substring(0, $rubrik.Length - $kalla.Length - 3) }
                        $poster += [pscustomobject]@{
                            Rubrik = $rubrik; Lank = [string]$item.link; Direkt = $false
                            Kalla = $kalla; Datum = [string]$item.pubDate; Sammanfattning = ''
                        }
                    }
                } catch {
                    $fel = "Kunde inte hämta nyheter: $($_.Exception.Message)"
                    Logga "$($b.Namn): $fel"
                }
            }
            foreach ($p in $poster) {
                try { $tid = [datetime]::Parse($p.Datum, $inv) } catch { continue }
                if ($tid -lt $fran) { continue }
                if (Ar-Utesluten "$($p.Rubrik) $($p.Sammanfattning)" $b.Uteslut) { continue }
                $nyckel = ($p.Rubrik.ToLower() -replace '[^\p{L}\p{N}]', '')
                if (-not $nyckel -or $sedda.ContainsKey($nyckel)) { continue }
                $sedda[$nyckel] = $true
                $p | Add-Member -NotePropertyName Tid -NotePropertyValue $tid
                # Svenska och engelska först, danska och norska fyller bara ut
                $p | Add-Member -NotePropertyName Prio -NotePropertyValue $(if ($sprak -in @('sv', 'en')) { 0 } else { 1 })
                $artiklar += $p
            }
        }
        $artiklar = @($artiklar | Sort-Object @{ Expression = 'Prio'; Ascending = $true }, @{ Expression = 'Tid'; Descending = $true } | Select-Object -First ($maxPerBolag + 3))

        # Läs in texten från varje artikel
        $behall = @()
        foreach ($a in $artiklar) {
            if ($behall.Count -ge $maxPerBolag) { break }
            $ingress = $a.Sammanfattning
            $text = ''
            $bild = ''
            if ($a.Direkt) {
                $t = Hamta-Artikeltext $a.Lank $maxTecken
                if ($t.Ingress.Length -gt $ingress.Length) { $ingress = $t.Ingress }
                $text = $t.Text
                $bild = $t.Bild
                if ($t.Sprak -and $tillatnaSprak -notcontains $t.Sprak) { continue }
            }
            if ($ingress -and $text.StartsWith($ingress)) { $ingress = '' }
            $a | Add-Member -NotePropertyName Ingress -NotePropertyValue $ingress
            $a | Add-Member -NotePropertyName Text -NotePropertyValue $text
            $a | Add-Member -NotePropertyName Bild -NotePropertyValue $bild
            if (Ar-Utesluten "$ingress $text" $b.Uteslut) { continue }
            if (Ar-FelSprak "$($a.Rubrik) $ingress $(if ($text.Length -gt 600) { $text.Substring(0, 600) } else { $text })") { continue }
            $behall += $a
        }
        $artiklar = $behall
        $totalt += $artiklar.Count
        $resultat += [pscustomobject]@{ Namn = $b.Namn; Grupp = $b.Grupp; Artiklar = $artiklar; Fel = $fel }
    }

    # --- Kurser och rapportdatum (kurser-rapporter.ps1). Fel här stoppar aldrig mejlet. ---
    $kursDel = $null
    $kursSkript = Join-Path $mapp 'kurser-rapporter.ps1'
    if (Test-Path $kursSkript) {
        try { . $kursSkript; $kursDel = Hamta-KurserOchRapporter -Mapp $mapp -Nu $nu -Installningar $inst }
        catch { Logga "Kurser och rapportdatum kunde inte hämtas: $($_.Exception.Message)" }
    }

    # --- Bygg mejlet ---
    $dagTid = if ($nu.Hour -lt 14) { 'Morgonbrev' } else { 'Kvällsbrev' }
    $rubrikDatum = $nu.ToString('dddd d MMMM yyyy', $sv)
    $rubrikDatum = $rubrikDatum.Substring(0, 1).ToUpper() + $rubrikDatum.Substring(1)
    $tidsText = "Nyheter från {0} till {1}" -f $fran.ToString('d MMM HH:mm', $sv), $nu.ToString('d MMM HH:mm', $sv)
    $medNyheter = @($resultat | Where-Object { $_.Artiklar.Count -gt 0 })
    $utanNyheter = @($resultat | Where-Object { $_.Artiklar.Count -eq 0 })

    $f = 'font-family:-apple-system,Segoe UI,Helvetica,Arial,sans-serif'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("<!DOCTYPE html><html><head><meta charset=""utf-8""><meta name=""viewport"" content=""width=device-width,initial-scale=1""></head>")
    [void]$sb.Append("<body style=""margin:0;padding:0;background:#eef1f5;$f"">")
    [void]$sb.Append("<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" style=""background:#eef1f5""><tr><td align=""center"" style=""padding:24px 12px"">")
    [void]$sb.Append("<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" style=""max-width:680px"">")

    # Sidhuvud
    [void]$sb.Append("<tr><td style=""background:#0b2545;background:linear-gradient(135deg,#0b2545,#13315c);border-radius:14px 14px 0 0;padding:28px 32px;color:#fff"">")
    [void]$sb.Append("<div style=""font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#8da9c4"">$dagTid · Dina innehav</div>")
    [void]$sb.Append("<div style=""font-size:26px;font-weight:700;margin-top:6px"">$(Html $rubrikDatum)</div>")
    [void]$sb.Append("<div style=""font-size:13px;color:#b8c7d9;margin-top:6px"">$(Html $tidsText)</div>")
    [void]$sb.Append("</td></tr>")

    # Sammanfattning
    [void]$sb.Append("<tr><td style=""background:#ffffff;padding:20px 32px;border-bottom:1px solid #e3e8ef"">")
    [void]$sb.Append("<table role=""presentation"" cellpadding=""0"" cellspacing=""0""><tr>")
    foreach ($ruta in @(@($totalt, 'nyheter'), @($medNyheter.Count, 'innehav med nyheter'), @($bolag.Count, 'bevakade innehav'))) {
        [void]$sb.Append("<td style=""padding-right:28px""><div style=""font-size:24px;font-weight:700;color:#0b2545"">$($ruta[0])</div><div style=""font-size:12px;color:#6b7a8f"">$($ruta[1])</div></td>")
    }
    [void]$sb.Append("</tr></table>")
    if ($medNyheter.Count -gt 0) {
        [void]$sb.Append("<div style=""margin-top:14px"">")
        foreach ($r in $medNyheter) {
            [void]$sb.Append("<a href=""#b$([array]::IndexOf($resultat, $r))"" style=""display:inline-block;margin:0 6px 6px 0;padding:4px 10px;border-radius:999px;background:#e8eef6;color:#13315c;font-size:12px;text-decoration:none"">$(Html $r.Namn) <b>$($r.Artiklar.Count)</b></a>")
        }
        [void]$sb.Append("</div>")
    }
    [void]$sb.Append("</td></tr>")

    # Kurser och kommande rapporter
    if ($kursDel) { [void]$sb.Append($kursDel.Html) }

    # Nyheter per innehav
    foreach ($r in $medNyheter) {
        $id = "b$([array]::IndexOf($resultat, $r))"
        [void]$sb.Append("<tr><td id=""$id"" style=""background:#ffffff;padding:26px 32px 6px 32px"">")
        $etikettHtml = ''
        if ($kursDel -and $kursDel.Etiketter[$r.Namn]) { $etikettHtml = "<div style=""font-size:12px;color:#6b7a8f;margin-top:3px"">$($kursDel.Etiketter[$r.Namn])</div>" }
        [void]$sb.Append("<div style=""border-left:4px solid #1b6ca8;padding-left:12px;margin-bottom:14px""><span style=""font-size:20px;font-weight:700;color:#0b2545"">$(Html $r.Namn)</span> <span style=""font-size:12px;color:#8a97a8;margin-left:6px"">$($r.Grupp) · $($r.Artiklar.Count) nyheter</span>$etikettHtml</div>")
        foreach ($a in $r.Artiklar) {
            $meta = $a.Tid.ToString('d MMM HH:mm', $sv)
            if ($a.Kalla) { $meta = "$($a.Kalla) · $meta" }
            [void]$sb.Append("<div style=""padding:16px 0 20px 0;border-bottom:1px solid #eef1f5"">")
            [void]$sb.Append("<div style=""font-size:11px;letter-spacing:.5px;text-transform:uppercase;color:#8a97a8"">$(Html $meta)</div>")
            [void]$sb.Append("<div style=""font-size:18px;font-weight:700;line-height:1.3;color:#14213d;margin:4px 0 10px 0"">$(Html $a.Rubrik)</div>")
            if ($a.Bild) {
                [void]$sb.Append("<img src=""$(Html $a.Bild)"" alt="""" width=""616"" style=""width:100%;max-width:616px;height:auto;border-radius:8px;margin-bottom:12px;display:block"">")
            }
            if ($a.Ingress) {
                [void]$sb.Append("<p style=""font-size:15px;line-height:1.55;color:#22303f;font-weight:600;margin:0 0 10px 0"">$(Html $a.Ingress)</p>")
            }
            if ($a.Text) {
                foreach ($stycke in ($a.Text -split "`n`n")) {
                    [void]$sb.Append("<p style=""font-size:15px;line-height:1.6;color:#3a4756;margin:0 0 10px 0"">$(Html $stycke)</p>")
                }
            }
            if (-not $a.Ingress -and -not $a.Text) {
                [void]$sb.Append("<p style=""font-size:14px;color:#8a97a8;font-style:italic;margin:0 0 10px 0"">Texten kunde inte hämtas (artikeln kan vara låst).</p>")
            }
            [void]$sb.Append("<a href=""$(Html $a.Lank)"" style=""font-size:13px;color:#1b6ca8;text-decoration:none;font-weight:600"">Läs hela artikeln hos $(Html $(if ($a.Kalla) { $a.Kalla } else { 'källan' })) →</a>")
            [void]$sb.Append("</div>")
        }
        [void]$sb.Append("</td></tr>")
    }

    if ($medNyheter.Count -eq 0) {
        [void]$sb.Append("<tr><td style=""background:#ffffff;padding:32px;text-align:center;color:#6b7a8f;font-size:15px"">Inga nya nyheter om dina innehav sedan förra brevet.</td></tr>")
    }

    # Innehav utan nyheter
    if ($utanNyheter.Count -gt 0) {
        $namnLista = ($utanNyheter | ForEach-Object { if ($_.Fel) { "$($_.Namn) (fel vid hämtning)" } else { $_.Namn } }) -join ', '
        [void]$sb.Append("<tr><td style=""background:#f7f9fb;padding:18px 32px;font-size:13px;color:#6b7a8f;border-top:1px solid #e3e8ef""><b style=""color:#4a5a6e"">Inga nyheter:</b> $(Html $namnLista)</td></tr>")
    }

    # Sidfot
    [void]$sb.Append("<tr><td style=""background:#0b2545;border-radius:0 0 14px 14px;padding:16px 32px;font-size:11px;color:#8da9c4"">Källor: Bing Nyheter och artiklarnas egna sidor. Texten är ett utdrag, läs hela artikeln hos källan. Ändra dina innehav i innehav.txt.</td></tr>")
    [void]$sb.Append("</table></td></tr></table></body></html>")

    $html = $sb.ToString()
    $amne = "{0}: {1} nyheter om dina innehav ({2})" -f $dagTid, $totalt, $nu.ToString('d MMM', $sv)
    if ($kursDel -and $kursDel.Amne) { $amne += " · $($kursDel.Amne)" }

    if ($Forhandsvisa) {
        $fil = Join-Path $mapp 'forhandsvisning.html'
        [IO.File]::WriteAllText($fil, $html, (New-Object Text.UTF8Encoding $true))
        Logga "Förhandsvisning sparad: $fil ($totalt nyheter)"
        if ($Visa) { Start-Process $fil }
        return
    }

    # --- Skicka mejlet ---
    # I molnet (GitHub Actions) kommer lösenordet från en hemlighet, på datorn från inloggning.xml
    if ($env:GMAIL_APPLOSENORD) {
        $anvandare = $inst.avsandare
        $losenord = $env:GMAIL_APPLOSENORD -replace '\s', ''
    } else {
        if ($env:GITHUB_ACTIONS) { throw 'Hemligheten GMAIL_APPLOSENORD saknas eller är tom i GitHub (Settings > Secrets and variables > Actions > Repository secrets).' }
        if (-not (Test-Path $inloggningFil)) { throw 'Inget lösenord sparat. Kör installera.ps1 först.' }
        $cred = Import-Clixml $inloggningFil
        $anvandare = $cred.UserName
        $losenord = $cred.GetNetworkCredential().Password
    }
    $msg = New-Object System.Net.Mail.MailMessage
    $msg.From = $inst.avsandare
    foreach ($m in ($inst.mottagare -split '[,;]')) { if ($m.Trim()) { $msg.To.Add($m.Trim()) } }
    $msg.Subject = $amne
    $msg.SubjectEncoding = [Text.Encoding]::UTF8
    $msg.Body = $html
    $msg.BodyEncoding = [Text.Encoding]::UTF8
    $msg.IsBodyHtml = $true
    $smtp = New-Object System.Net.Mail.SmtpClient($inst.smtpServer, [int]$inst.smtpPort)
    $smtp.EnableSsl = $true
    $smtp.Credentials = New-Object System.Net.NetworkCredential($anvandare, $losenord)
    $smtp.Send($msg)
    $msg.Dispose()

    if ($Timmar -eq 0) { Set-Content -Path $senasteFil -Value $nu.ToString('o') -Encoding ASCII }
    Logga "Mejl skickat till $($inst.mottagare): $totalt nyheter."
} catch {
    Logga "FEL: $($_.Exception.Message) (rad $($_.InvocationInfo.ScriptLineNumber))"
    exit 1
}
