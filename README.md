# Pulizia dell'archivio PEC di Aruba

Script PowerShell che cancella messaggi e cartelle dall'**archivio di sicurezza** di una casella PEC Aruba, in un intervallo di date.

Lavora solo sull'archivio (`imaps.archivio.pec.it`). Se nel file `.env` è indicato un altro host, compreso quello della casella PEC, lo script si ferma prima di collegarsi.

> **Attenzione:** la cancellazione è definitiva. Le PEC e le relative ricevute hanno valore legale e possono essere soggette a obblighi di conservazione: prima di procedere, verificare gli obblighi applicabili ed eseguire un backup.

## Requisiti

- Windows PowerShell 5.1 oppure PowerShell 7; non servono moduli aggiuntivi
- Archivio di sicurezza attivo sulla casella PEC
- Porta 993 in uscita aperta

## Impostazioni della Webmail PEC

Prima di usare lo script, aprire le impostazioni della Webmail PEC di Aruba e, in **Impostazioni servizi > Archivio**, attivare:

1. **Abilita accesso archivio tramite IMAP**: permette allo script di collegarsi all'archivio.
2. **Abilita copia, sposta ed elimina manuale dei messaggi**: permette di cancellare i messaggi dall'archivio.

![Pagina Archivio delle impostazioni della Webmail PEC, con entrambe le opzioni attive](Impostazioni_Aruba_Screenshot.png)

La sezione **Parametri configurazione** della stessa pagina mostra il server e il nome utente da riportare nel file `.env`.

Terminata la pulizia, si consiglia di disattivare di nuovo le opzioni che non servono, per proteggere l'archivio da cancellazioni accidentali.

## Configurazione

```powershell
Copy-Item .env.example .env
```

Compilare poi `.env`:

| Parametro | Valore |
|---|---|
| `USERNAME` | Nome utente mostrato in **Parametri configurazione**, ad esempio `nomecasella_pec.it@archivio.pec.it` |
| `HOST` | `imaps.archivio.pec.it` |
| `PASSWORD` | Password della casella PEC. Con la verifica in due passaggi attiva, usare la password per i programmi di posta |

Il file `.env` contiene la password in chiaro: è escluso da Git tramite `.gitignore` e non va condiviso.

## Uso

**1. Simulazione.** È il comportamento predefinito: mostra cosa verrebbe cancellato, senza modificare nulla.

```powershell
.\Remove-ArchivioPec.ps1 -Dal 01/01/2023 -Al 31/12/2024
```

**2. Cancellazione.** Dopo il riepilogo, lo script chiede di digitare `CANCELLA`.

```powershell
.\Remove-ArchivioPec.ps1 -Dal 01/01/2023 -Al 31/12/2024 -Esegui
```

Se Windows blocca l'esecuzione dello script:

```powershell
powershell -ExecutionPolicy Bypass -File .\Remove-ArchivioPec.ps1 -Dal 01/01/2023 -Al 31/12/2024
```

Senza `-Dal` e `-Al` il periodo è quello degli **ultimi tre mesi fino a oggi**, cioè i messaggi più recenti: controllare sempre il periodo nel riepilogo prima di confermare.

### Parametri

| Parametro | Descrizione |
|---|---|
| `-Dal` | Data iniziale inclusa, formato `gg/mm/aaaa` o `aaaa-mm-gg`. Se omessa: tre mesi prima della data finale |
| `-Al` | Data finale inclusa, stesso formato. Non può essere nel futuro. Se omessa: la data odierna |
| `-TipoData` | `Ricezione` (predefinito): data di registrazione sul server. `Invio`: data nell'intestazione del messaggio |
| `-Esegui` | Esegue la cancellazione. Se manca, lo script simula soltanto |
| `-EnvFile` | Percorso di un file `.env` diverso da quello nella cartella dello script |

## Che cosa viene cancellato

L'archivio è organizzato per anno, mese e tipo di messaggio, ad esempio `INBOX.2024.05.Ric_consegna`.

- **Messaggi:** quelli con data compresa nell'intervallo, in tutte le cartelle.
- **Cartelle dei mesi:** solo se il mese è interamente compreso nell'intervallo, è già concluso e la cartella è vuota dopo la cancellazione dei messaggi.
- **Cartelle degli anni:** solo per anni conclusi e quando non contengono più nulla.
- **`INBOX`:** la cartella principale non viene mai eliminata.

## Log

Ogni esecuzione, anche in simulazione, scrive gli stessi messaggi a video e in un file `archivio-pec_<aaaammgg>_<hhmmss>.log`, nella cartella dello script. Ogni riga riporta data, ora e livello (`INFO`, `OK`, `AVVISO`, `ERRORE`).

Il log contiene l'indirizzo della casella, mai la password, ed è escluso da Git.

## Avvertenze

Progetto indipendente, non affiliato ad Aruba. Il software è fornito senza garanzie: l'uso è sotto la propria responsabilità.
