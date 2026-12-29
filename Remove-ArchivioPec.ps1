<#
.SYNOPSIS
    Cancella messaggi e cartelle dall'ARCHIVIO PEC di Aruba in un intervallo di date.

.DESCRIPTION
    Si collega esclusivamente a imaps.archivio.pec.it: qualsiasi altro host nel
    file .env (compreso quello della casella PEC) viene rifiutato.

    Senza -Esegui lo script SIMULA: legge e mostra cosa verrebbe cancellato.
    Con -Esegui chiede di digitare CANCELLA e poi elimina in modo DEFINITIVO.

    Messaggi: cancellati se la loro data è compresa tra -Dal e -Al (estremi inclusi).
    Cartelle (INBOX.<anno>.<mese>[.<tipo>]): cancellate solo se il mese è interamente
    compreso nell'intervallo, non è il mese corrente e la cartella è rimasta vuota.
    La cartella dell'anno è cancellata se non contiene più nulla. INBOX non si tocca.

.PARAMETER Dal
    Data iniziale inclusa: gg/mm/aaaa oppure aaaa-mm-gg.
    Se omessa: tre mesi prima della data finale.

.PARAMETER Al
    Data finale inclusa: gg/mm/aaaa oppure aaaa-mm-gg. Non può essere nel futuro.
    Se omessa: la data odierna.

.PARAMETER TipoData
    Ricezione = data di registrazione sul server IMAP (INTERNALDATE).
    Invio     = intestazione "Date" del messaggio.

.PARAMETER Esegui
    Esegue davvero la cancellazione.

.EXAMPLE
    .\Remove-ArchivioPec.ps1
    Simula la cancellazione degli ultimi tre mesi.

.EXAMPLE
    .\Remove-ArchivioPec.ps1 -Dal 01/01/2023 -Al 31/12/2024

.EXAMPLE
    .\Remove-ArchivioPec.ps1 -Dal 01/01/2023 -Al 31/12/2024 -Esegui
#>
[CmdletBinding()]
param(
    [string]$Dal,
    [string]$Al,
    [ValidateSet('Ricezione', 'Invio')][string]$TipoData = 'Ricezione',
    [string]$EnvFile,
    [switch]$Esegui
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$HostArchivio = 'imaps.archivio.pec.it'   # unico host ammesso
$SuffissoUtente = '@archivio.pec.it'
$Porta = 993
$DimensioneBlocco = 200
$Invariante = [Globalization.CultureInfo]::InvariantCulture
$Latin1 = [Text.Encoding]::GetEncoding(28591)

$script:Client = $null
$script:Ssl = $null
$script:Reader = $null
$script:Contatore = 0
$script:LogFile = Join-Path $PSScriptRoot ('archivio-pec_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))

# Scrive ogni riga sia a video sia nel file di log, con data, ora e livello.
function Write-Log {
    param(
        [string]$Testo,
        [ValidateSet('INFO', 'OK', 'AVVISO', 'ERRORE')][string]$Livello = 'INFO'
    )
    $colore = @{ INFO = 'Gray'; OK = 'Green'; AVVISO = 'Yellow'; ERRORE = 'Red' }[$Livello]
    foreach ($riga in ($Testo -split '\r?\n')) {
        Write-Host $riga -ForegroundColor $colore
        $voceLog = '{0:yyyy-MM-dd HH:mm:ss} [{1,-6}] {2}' -f (Get-Date), $Livello, $riga
        Add-Content -LiteralPath $script:LogFile -Encoding UTF8 -Value $voceLog
    }
}

function ConvertTo-Data([string]$Testo) {
    $data = [datetime]::MinValue
    [string[]]$formati = 'dd/MM/yyyy', 'd/M/yyyy', 'yyyy-MM-dd'
    if (-not [datetime]::TryParseExact($Testo, $formati, $Invariante, [Globalization.DateTimeStyles]::None, [ref]$data)) {
        throw "Data non valida: '$Testo'. Usare gg/mm/aaaa oppure aaaa-mm-gg."
    }
    $data
}

function Read-EnvFile([string]$Percorso) {
    if (-not (Test-Path -LiteralPath $Percorso)) { throw "File non trovato: $Percorso" }
    $valori = @{}
    foreach ($riga in Get-Content -LiteralPath $Percorso -Encoding UTF8) {
        if ($riga -match '^\s*([^#=\s]+)\s*=\s*(.*?)\s*$') {
            $chiave = $Matches[1]
            $valore = $Matches[2]
            if ($valore -match '^"(.*)"$' -or $valore -match "^'(.*)'$") { $valore = $Matches[1] }
            $valori[$chiave] = $valore
        }
    }
    foreach ($chiave in 'HOST', 'USERNAME', 'PASSWORD') {
        if (-not $valori[$chiave]) { throw "Parametro $chiave mancante in $Percorso" }
    }
    $valori
}

function ConvertTo-ImapString([string]$Testo) {
    if ($Testo -match '[\r\n]') { throw 'Valore non valido: contiene un ritorno a capo.' }
    '"' + $Testo.Replace('\', '\\').Replace('"', '\"') + '"'
}

function Read-ImapLine {
    $riga = $script:Reader.ReadLine()
    if ($null -eq $riga) { throw 'Il server ha chiuso la connessione.' }
    # Letterali IMAP: {n} seguito da n byte (Latin1: 1 byte = 1 carattere)
    while ($riga -match '\{(\d+)\}$') {
        $n = [int]$Matches[1]
        $buffer = New-Object char[] $n
        if ($script:Reader.ReadBlock($buffer, 0, $n) -ne $n) { throw 'Risposta del server incompleta.' }
        $seguito = $script:Reader.ReadLine()
        $riga = ($riga -replace '\{\d+\}$', '') + (ConvertTo-ImapString (-join $buffer)) + $seguito
    }
    $riga
}

# -Descrizione sostituisce il comando nei messaggi di errore, così la password non compare mai.
function Invoke-Imap([string]$Comando, [string]$Descrizione = $Comando) {
    $script:Contatore++
    $tag = "A$($script:Contatore)"
    $byte = $Latin1.GetBytes("$tag $Comando`r`n")
    $script:Ssl.Write($byte, 0, $byte.Length)
    $script:Ssl.Flush()
    $righe = New-Object Collections.Generic.List[string]
    while ($true) {
        $riga = Read-ImapLine
        if ($riga.StartsWith("$tag ")) { break }
        $righe.Add($riga)
    }
    if ($riga -notmatch "^$tag OK") {
        if ($Descrizione.Length -gt 80) { $Descrizione = $Descrizione.Substring(0, 80) + '...' }
        throw "Il server ha rifiutato '$Descrizione': $($riga.Substring($tag.Length + 1))"
    }
    $righe.Add($riga)
    , $righe.ToArray()
}

function Connect-Archivio($Config) {
    $script:Client = New-Object Net.Sockets.TcpClient($HostArchivio, $Porta)
    $script:Ssl = New-Object Net.Security.SslStream($script:Client.GetStream())
    $script:Ssl.ReadTimeout = 300000
    $script:Ssl.WriteTimeout = 60000
    $script:Ssl.AuthenticateAsClient($HostArchivio)   # verifica il certificato
    $script:Reader = New-Object IO.StreamReader($script:Ssl, $Latin1)
    $null = Read-ImapLine
    $null = Invoke-Imap "LOGIN $(ConvertTo-ImapString $Config.USERNAME) $(ConvertTo-ImapString $Config.PASSWORD)" 'LOGIN'
    $capacita = (Invoke-Imap 'CAPABILITY') -join ' '
    if ($capacita -notmatch '\bUIDPLUS\b') {
        throw 'Il server non supporta UIDPLUS: impossibile cancellare in modo selettivo.'
    }
}

function Disconnect-Archivio {
    if ($script:Ssl) { try { $null = Invoke-Imap 'LOGOUT' } catch { Write-Verbose "LOGOUT: $_" } }
    if ($script:Client) { $script:Client.Close() }
    $script:Ssl = $null
    $script:Client = $null
}

function Get-Cartelle {
    foreach ($riga in (Invoke-Imap 'LIST "" "*"')) {
        if ($riga -match '^\* LIST \(([^)]*)\) (?:"[^"]*"|NIL) (.+)$') {
            $attributi = $Matches[1]
            $nome = $Matches[2]
            if ($nome -match '^"(.*)"$') { $nome = $Matches[1] -replace '\\(.)', '$1' }
            [pscustomobject]@{ Nome = $nome; Selezionabile = ($attributi -notmatch '\\(Noselect|NonExistent)') }
        }
    }
}

function Get-NumeroMessaggi([string]$Nome) {
    $testo = (Invoke-Imap "STATUS $(ConvertTo-ImapString $Nome) (MESSAGES)") -join "`n"
    if ($testo -notmatch 'MESSAGES (\d+)') { throw "Conteggio non disponibile per $Nome" }
    [int]$Matches[1]
}

# Apre la cartella (EXAMINE = sola lettura) e restituisce UIDVALIDITY e UID nell'intervallo.
function Find-Messaggi([string]$Nome, [string]$Criterio) {
    $apertura = (Invoke-Imap "EXAMINE $(ConvertTo-ImapString $Nome)") -join "`n"
    if ($apertura -notmatch 'UIDVALIDITY (\d+)') { throw "UIDVALIDITY non disponibile per $Nome" }
    $validita = $Matches[1]
    $uid = @(foreach ($riga in (Invoke-Imap "UID SEARCH $Criterio")) {
            if ($riga -match '^\* SEARCH\s+(\d[\d ]*)') { $Matches[1].Trim() -split '\s+' }
        })
    [pscustomobject]@{ Validita = $validita; Uid = $uid }
}

function Remove-Messaggi($Voce) {
    $apertura = (Invoke-Imap "SELECT $(ConvertTo-ImapString $Voce.Nome)") -join "`n"
    if ($apertura -match '\[READ-ONLY\]') { throw 'cartella in sola lettura: verificare che nella Webmail PEC sia attiva l''opzione che consente di cancellare dall''archivio.' }
    if ($apertura -notmatch "UIDVALIDITY $($Voce.Validita)\b") { throw 'la cartella è cambiata dopo l''analisi: rilanciare lo script.' }
    for ($i = 0; $i -lt $Voce.Uid.Count; $i += $DimensioneBlocco) {
        $fine = [Math]::Min($i + $DimensioneBlocco, $Voce.Uid.Count) - 1
        $insieme = $Voce.Uid[$i..$fine] -join ','
        $null = Invoke-Imap "UID STORE $insieme +FLAGS.SILENT (\Deleted)"
        $null = Invoke-Imap "UID EXPUNGE $insieme"
        Write-Progress -Activity "Cancellazione da $($Voce.Nome)" -Status "$($fine + 1) / $($Voce.Uid.Count)" -PercentComplete (100 * ($fine + 1) / $Voce.Uid.Count)
    }
    Write-Progress -Activity "Cancellazione da $($Voce.Nome)" -Completed
    $null = Invoke-Imap 'UNSELECT'
}

function Test-CartellaNelPeriodo([string]$Nome, [datetime]$Inizio, [datetime]$Fine) {
    $oggi = (Get-Date).Date
    if ($Nome -match '^INBOX\.(\d{4})\.(0[1-9]|1[0-2])(\.|$)') {
        $primo = New-Object datetime([int]$Matches[1], [int]$Matches[2], 1)
        $ultimo = $primo.AddMonths(1).AddDays(-1)
        return ($primo -ge $Inizio -and $ultimo -le $Fine -and $ultimo -lt $oggi)
    }
    if ($Nome -match '^INBOX\.(\d{4})$') {
        $anno = [int]$Matches[1]
        return ($anno -ge $Inizio.Year -and $anno -le $Fine.Year -and $anno -lt $oggi.Year)
    }
    $false
}

$errori = 0
try {
    Write-Log "Avvio in modalità $(if ($Esegui) { 'CANCELLAZIONE' } else { 'SIMULAZIONE' }). Log: $($script:LogFile)"

    # ------------------------------------------------------------ Controlli
    $oggi = (Get-Date).Date
    $fine = if ($Al) { ConvertTo-Data $Al } else { $oggi }
    if ($fine -gt $oggi) { throw ('La data finale {0:dd\/MM\/yyyy} è nel futuro.' -f $fine) }
    $inizio = if ($Dal) { ConvertTo-Data $Dal } else { $fine.AddMonths(-3) }
    if ($inizio -gt $fine) { throw 'La data iniziale è successiva a quella finale.' }

    if (-not $EnvFile) { $EnvFile = Join-Path $PSScriptRoot '.env' }
    $config = Read-EnvFile $EnvFile
    if ($config.HOST -ne $HostArchivio) {
        throw "Host non ammesso: '$($config.HOST)'. Lo script opera solo su $HostArchivio."
    }
    if (-not $config.USERNAME.EndsWith($SuffissoUtente, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Il nome utente deve terminare con $SuffissoUtente."
    }

    $prefisso = if ($TipoData -eq 'Invio') { 'SENT' } else { '' }
    $criterio = '{0}SINCE {1} {0}BEFORE {2}' -f $prefisso,
        $inizio.ToString('d-MMM-yyyy', $Invariante), $fine.AddDays(1).ToString('d-MMM-yyyy', $Invariante)

    # ------------------------------------------------------------ Analisi (sola lettura)
    Write-Log "Archivio: $($config.USERNAME) su $HostArchivio"
    Write-Log ('Periodo:  {0:dd\/MM\/yyyy} - {1:dd\/MM\/yyyy} (data di {2})' -f $inizio, $fine, $TipoData.ToLower())
    Connect-Archivio $config

    $piano = @(foreach ($cartella in @(Get-Cartelle)) {
            Write-Progress -Activity 'Analisi archivio' -Status $cartella.Nome
            $totale = 0
            $trovati = [pscustomobject]@{ Validita = ''; Uid = @() }
            if ($cartella.Selezionabile) {
                $totale = Get-NumeroMessaggi $cartella.Nome
                if ($totale -gt 0) { $trovati = Find-Messaggi $cartella.Nome $criterio }
            }
            [pscustomobject]@{
                Nome = $cartella.Nome; Selezionabile = $cartella.Selezionabile; Totale = $totale
                Validita = $trovati.Validita; Uid = @($trovati.Uid)
                NelPeriodo = (Test-CartellaNelPeriodo $cartella.Nome $inizio $fine); Elimina = $false
            }
        })
    Write-Progress -Activity 'Analisi archivio' -Completed
    Disconnect-Archivio

    # Dalle cartelle più profonde alla radice: si elimina solo ciò che resta vuoto e senza figlie.
    $ordinate = @($piano | Sort-Object { $_.Nome.Split('.').Count } -Descending)
    foreach ($voce in $ordinate) {
        $figlie = @($piano | Where-Object { -not $_.Elimina -and $_.Nome.StartsWith("$($voce.Nome).") })
        $voce.Elimina = $voce.NelPeriodo -and $voce.Totale -eq $voce.Uid.Count -and $figlie.Count -eq 0
    }

    $coinvolte = @($piano | Where-Object { $_.Uid.Count -gt 0 -or $_.Elimina } | Sort-Object Nome)
    $numMessaggi = [int]($piano | ForEach-Object { $_.Uid.Count } | Measure-Object -Sum).Sum
    $numCartelle = @($piano | Where-Object Elimina).Count

    if ($coinvolte.Count -gt 0) {
        $tabella = $coinvolte | Format-Table @{ n = 'Cartella'; e = { $_.Nome } },
            @{ n = 'Messaggi'; e = { $_.Totale } },
            @{ n = 'Da cancellare'; e = { $_.Uid.Count } },
            @{ n = 'Elimina cartella'; e = { if ($_.Elimina) { 'sì' } else { 'no' } } } -AutoSize | Out-String -Width 200
        Write-Log $tabella.Trim()
    }
    $residue = @($piano | Where-Object { $_.NelPeriodo -and $_.Totale -gt $_.Uid.Count })
    foreach ($voce in $residue) {
        Write-Log "Nota: $($voce.Nome) resta, contiene $($voce.Totale - $voce.Uid.Count) messaggi con data fuori periodo." 'AVVISO'
    }
    Write-Log "Totale: $numMessaggi messaggi e $numCartelle cartelle da cancellare."

    if ($coinvolte.Count -eq 0) { return }
    if (-not $Esegui) {
        Write-Log 'SIMULAZIONE: non è stato cancellato nulla. Aggiungere -Esegui per procedere.' 'OK'
        return
    }

    # ------------------------------------------------------------ Conferma
    Write-Log 'ATTENZIONE: la cancellazione è DEFINITIVA e non recuperabile.' 'AVVISO'
    if ((Read-Host 'Digitare CANCELLA per procedere') -cne 'CANCELLA') {
        Write-Log 'Operazione annullata: non è stato cancellato nulla.' 'AVVISO'
        return
    }

    Write-Log 'Conferma ricevuta: inizio cancellazione.'

    # ------------------------------------------------------------ Cancellazione
    Connect-Archivio $config
    $messaggiCancellati = 0
    $cartelleCancellate = 0
    foreach ($voce in @($coinvolte | Where-Object { $_.Uid.Count -gt 0 })) {
        try {
            Remove-Messaggi $voce
            $rimasti = Get-NumeroMessaggi $voce.Nome
            $messaggiCancellati += $voce.Uid.Count
            Write-Log "$($voce.Nome): cancellati $($voce.Uid.Count) messaggi, rimasti $rimasti."
        }
        catch {
            $errori++
            Write-Log "ERRORE su $($voce.Nome): $($_.Exception.Message)" 'ERRORE'
            if (-not $script:Client.Connected) { throw }
        }
    }

    foreach ($voce in @($ordinate | Where-Object Elimina)) {
        try {
            # Ricontrollo immediato: DELETE eliminerebbe anche eventuali messaggi presenti.
            if ($voce.Selezionabile -and (Get-NumeroMessaggi $voce.Nome) -gt 0) { throw 'non è vuota, la cartella viene mantenuta.' }
            if (@(Get-Cartelle | Where-Object { $_.Nome.StartsWith("$($voce.Nome).") }).Count -gt 0) { throw 'contiene sottocartelle, viene mantenuta.' }
            $nomeImap = ConvertTo-ImapString $voce.Nome
            $null = Invoke-Imap "DELETE $nomeImap"
            $cartelleCancellate++
            Write-Log "$($voce.Nome): cartella eliminata."
            try { $null = Invoke-Imap "UNSUBSCRIBE $nomeImap" } catch { Write-Verbose "UNSUBSCRIBE: $_" }
        }
        catch {
            $errori++
            Write-Log "ERRORE su $($voce.Nome): $($_.Exception.Message)" 'ERRORE'
            if (-not $script:Client.Connected) { throw }
        }
    }

    $livello = if ($errori) { 'AVVISO' } else { 'OK' }
    Write-Log "Completato: $messaggiCancellati messaggi e $cartelleCancellate cartelle cancellati, $errori errori." $livello
}
catch {
    $errori++
    Write-Log "Interrotto: $($_.Exception.Message)" 'ERRORE'
}
finally {
    Disconnect-Archivio
}
if ($errori) { exit 1 }
