# Installazione e Bonifica Microsoft 365

Questo pacchetto automatizza la **rimozione delle versioni legacy di Office** (MSI) e l'**installazione/bonifica di Microsoft 365 Apps (Click‑to‑Run)**, con verifica/installer di **Teams (new)** e avvio di **OneDrive**. Tutto da **console**, con colori, domande/risposte e log su disco.

---

## Contenuto del pacchetto

- **configuration-OfficeM365.xml** → file di configurazione ODT (canale/SKU, componenti, opzioni RemoveMSI, eventuale SourcePath).
- **setup.exe** → Office Deployment Tool (ODT). Se assente, lo script prova a scaricarlo da `https://aka.ms/ODT`.
- **eseguimi.cmd** → launcher che **autoeleva** via UAC e lancia `Install-M365.ps1` con ExecutionPolicy bypass.
- **install-m365.ps1** → script principale (Pre‑Scan, conferma, ODT configure, Teams, OneDrive, log, exit code).
- **M365.PreScan.psm1** → modulo con funzioni di pre‑analisi (riutilizzabile anche standalone).

> **Facoltativo** (non incluso in elenco): `teamsbootstrapper.exe` nella stessa cartella. Se presente, viene usato per installare **Microsoft Teams (new)**.

---

## Requisiti

- Windows 10 o 11, PowerShell 5.1+.
- Esecuzione **come Amministratore** (il CMD si autoelev a via UAC).
- Connettività Internet per scaricare ODT e pacchetti Office **oppure** un **repository locale** configurato in `configuration-OfficeM365.xml` (es. `SourcePath`).
- Policy di esecuzione: il launcher usa `-ExecutionPolicy Bypass` **solo per il processo**; non è richiesta modifica permanente della policy.

---

## Avvio rapido

1. Copia **tutti i file** nella **stessa cartella** (incluso `teamsbootstrapper.exe` se vuoi installare Teams).
2. **Doppio click** su `eseguimi.cmd` (oppure da prompt):
   ```cmd
   eseguimi.cmd
   ```
   - Se il processo non è elevato, il CMD chiede l’elevazione UAC e si rilancia.
3. Segui i **prompt** in console. Al termine, vedi l’esito e il percorso del log.

> Log: `%ProgramData%\M365_Onboarding\Logs\Install-M365_yyyyMMdd_HHmmss.log`

---

## Flusso operativo (Install-M365.ps1)

1. **Pre‑Scan** (console):
   - Office C2R: versione, canale, SKU noti (`O365BusinessRetail`, `O365ProPlusRetail`, varianti EEA NoTeams).
   - Office MSI legacy: rileva pacchetti *Office/Visio/Project* MSI (HKLM Uninstall x64/x86).
   - Teams (new): presenza come Appx/provisioned.
   - OneDrive: modalità (PerMachine/PerUser/None) e versione se disponibile.
   - Stampa **riepilogo a colori** e **azioni previste**.
2. **Conferma operatore** (S/N). Default = **S**.
3. **Gate conformità**: se già conforme (canale/sku/build ≥ baseline), esce **senza modifiche** con messaggio.
4. **Stop app**: chiude processi Office/Teams/OneDrive.
5. **ODT setup**: se `setup.exe` manca, prova il **download** (`aka.ms/ODT`) e l’estrazione in cartella.
6. **ODT /configure**: esegue `setup.exe /configure configuration-OfficeM365.xml`.
7. **Verifica**: legge chiave C2R (`VersionToReport`) per conferma installazione.
8. **Teams (new)**: se non presente e se disponibile `teamsbootstrapper.exe`, lo installa (`-p`).
9. **Post‑step**: tenta l’**avvio silente** di OneDrive se rilevato.
10. **Exit code** coerente e log finale.

---

## Exit code

- `0` → Successo senza errori bloccanti.
- `10` → Esecuzione non amministrativa.
- `11` → Riavvio in sospeso (PendingReboot).
- `12` → File di configurazione ODT mancante (`configuration-OfficeM365.xml`).
- `13` → ODT non disponibile/errore download.
- `14` → `setup.exe /configure` non ha completato correttamente.
- `15` → Post‑steps completati con avvisi (es. OneDrive non avviato) ma installazione Office ok.
- `1`  → Eccezione non gestita.

I codici sono riportati anche nell’header del log e nel CMD di lancio.

---

## Parametri avanzati

`Install-M365.ps1` espone:

- **`-TargetChannel`**: `Current` (default) / `MonthlyEnterprise` / `SemiAnnual`.
- **`-MinBuildCurrent`**: build minima (stringa, es. `16.0.17000.00000`). Se non specificata, non viene applicato il controllo baseline.

Esempi:
```powershell
# Esegui con canale Monthly Enterprise
powershell -NoProfile -ExecutionPolicy Bypass -File .\install-m365.ps1 -TargetChannel MonthlyEnterprise

# Imposta anche una baseline minima per bloccare reinstallazioni inutili
powershell -NoProfile -ExecutionPolicy Bypass -File .\install-m365.ps1 -TargetChannel Current -MinBuildCurrent '16.0.17000.00000'
```

> `eseguimi.cmd` lancia senza parametri. Puoi modificarlo per passare i tuoi valori a `Install-M365.ps1`.

---

## Configurazione ODT (configuration-OfficeM365.xml)

- Definisce **SKU/canale** (es. *O365ProPlusRetail*, Current/MonthlyEnterprise/SemiAnnual) e componenti (Apps incluse/escluse).
- **Rimozione MSI legacy**: assicurati di impostare l’opzione **RemoveMSI** appropriata (globale o selettiva) per disinstallare Office/Visio/Project MSI.
- **SourcePath**: se installi **offline**, indica un percorso locale con i file Office già scaricati; altrimenti ODT userà il CDN Microsoft.

> *Suggerimento*: mantieni un XML “standard” per il rollout e variazioni locali (SKU/lingue) in file separati.

---

## Scenari supportati

- PC con Office MSI legacy → rimozione tramite ODT e installazione 365 Apps (C2R).
- PC con 365 Apps già presenti ma **non conformi** a canale/baseline → riallineamento (ODT).
- Installazione/Verifica **Teams (new)** via bootstrapper, se disponibile.
- Avvio **OneDrive** (non abilita KFM/sync automaticamente).

---

## Troubleshooting

- **Pending reboot**: lo script esce con codice 11. Riavvia e riprova.
- **ODT mancante**: se non scaricabile (proxy/rete), copia manualmente `setup.exe` accanto allo script.
- **Installazione lenta**: verifica connettività verso CDN Microsoft o usa `SourcePath` locale.
- **Teams non installato**: assente `teamsbootstrapper.exe` o blocco Appx; riprova da console elevata o distribuisci via MEM/Intune.
- **App Office ancora aperte**: lo script prova a chiuderle; se fallisce, chiudi manualmente e rilancia.
- **Execution Policy**: il CMD usa bypass per il processo. In alternativa, da console:
  ```powershell
  Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
  .\install-m365.ps1
  ```
- **Antivirus/EDR**: potrebbe ritardare l’estrazione ODT o l’installazione Appx; escludi temporaneamente la cartella di lavoro se necessario.

---

## Note e limiti

- La rimozione **MSI** è demandata a **ODT** secondo quanto definito nell’XML. Verifica gli impatti su eventuali **Visio/Project** con licenze diverse.
- Lo script non gestisce il **rollback**. Esegui i classici controlli/pre‑backup in ambienti critici.
- L’installazione di Teams usa il **bootstrapper** Microsoft (nuovo Teams). Senza bootstrapper, la fase viene saltata.
- OneDrive viene **avviato** se presente; non forza configurazioni di sincronizzazione.

---

## Struttura consigliata della cartella

```
\M365-Installer\
├─ configuration-OfficeM365.xml
├─ install-m365.ps1
├─ eseguimi.cmd
├─ setup.exe                 (ODT)  [scaricato o copiato]
└─ teamsbootstrapper.exe     (opzionale, per Teams new)
```

---

## Manutenzione

- Tieni aggiornato `setup.exe` (ODT) e l’XML (canali/build supportate).
- Versiona `configuration-OfficeM365.xml` e conserva una copia dei log (`%ProgramData%\M365_Onboarding\Logs`).
- Valuta parametri predefiniti in `eseguimi.cmd` per standardizzare canale/baseline.

---

_Questo pacchetto è pensato per rollout controllati e ripetibili, con log chiari e passi minimi da eseguire lato utente._
