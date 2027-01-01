# 04_CASA - spese di casa

Gestisce le spese di casa: IMU, TARI, bolli auto, assicurazioni e tutte le altre. Per ora in Access; poi in SQLite e Rust, quando il gestore è collaudato (regole 6.2 e 6.7).

| File | Cosa è |
|---|---|
| `MDB\04_CASA_DATI.mdb` | il **proprietario**: tutte le tabelle, divise per micro |
| `MDB\04_CASA_GE.mdb` | il **gestore**: si apre questo. Collegamenti, 29 query, finestra unica con menu dei servizi e pagine (regola 5.2.13), 2 report, help `?`; nessun dato |
| `MDB\04_CASA_BENI_REGOLE.csv` | regole che assegnano area e bene allo storico (dati personali, fuori da git) |
| `ACCESS_SRC\01_CREA_DATI.ps1` | crea il proprietario e importa lo storico. `-Ricrea` lo rifà da capo: **si perde ciò che è stato scritto dopo** |
| `ACCESS_SRC\02_CREA_GE.ps1` | crea il gestore dai sorgenti (`P04_CASA_QUERY.sql`, moduli `.bas`); si può rifare quando si vuole |
| `ACCESS_SRC\03_COLLAUDO.ps1` | 70 prove su una copia; i dati veri non si toccano |
| `ACCESS_SRC\P04_CASA_HELP.json` | i testi dell'help: servizio, gruppo, voce, cambia i dati, testo, pagina (da 0; -1 = nessuna), controllo da colorare |
| `ACCESS_SRC\HELP_SINONIMI.csv` | i sinonimi dell'help (servizio;gruppo;voce;sinonimo), scritti dalla griglia *Sinonimi* |
| `ACCESS_SRC\HELP_Mdl01_SINONIMI.bas`, `HELP_SINONIMI.ps1` | ricerca a domanda e griglia dei sinonimi; file uguali nel vecchio lotto: si correggono qui e si copiano là |
| `ACCESS_SRC\04_REGISTRA_IMU.ps1` | scrive rate e movimenti IMU da `MDB\04_CASA_IMU_PAGAMENTI.csv` (dati personali, fuori da git); si può rilanciare, non raddoppia |

## Tabelle
| Tabella | Contenuto |
|---|---|
| `P04_SPES_TB01_MOVIMENTI` | registro unico di spese ed entrate. `AREA` = SPES, IMU, TARI, BOLL, ASSI; `ID_ORIGINE` = numero nel vecchio database |
| `P04_SPES_TB02_CATEGORIE`, `TB03_BENI`, `TB04_TIPI_OPER` | codici di spesa con gruppo; automobili e immobili; tipi di operazione |
| `P04_IMU_TB01_RATE`, `P04_TARI_TB01_RATE`, `P04_BOLL_TB01_BOLLI`, `P04_ASSI_TB01_POLIZZE` | rate e scadenze: anno, bene, rata, importo, pagata |

## Uso
- **Registra pagamento**: scrive il movimento e segna la rata pagata, tutto o niente. **Prepara anno**: copia le rate dell'anno prima, con le note.
- **`?`**: help collegato al gestore (regola 5.2.14). Una pagina, una casella o un pulsante nuovo vuole la sua voce in `P04_CASA_HELP.json`: se manca il collaudo fallisce.
- **Apri documenti** (pagine IMU, TARI, bolli, assicurazioni): apre lo zip della rata scelta, con F24, ricevuta e calcolo; non cambia i dati. Il percorso sta nella colonna *Zip documenti* del movimento: doppio clic per aprirlo, si può scrivere a mano. Gli zip IMU stanno in `C:\CASA\TRIBUTI_LOCALI`, nella cartella dell'anno (`IMU_<COMUNE>_<ANNO>_<IMMOBILE>.zip`).
- Niente si elimina: si toglie la spunta ad Attivo. La ricerca vale per tutti gli anni. `F11` mostra gli oggetti di Access.
- Gestore e proprietario stanno nella stessa cartella: se la cartella si sposta, il gestore si ricollega da solo.
- Una modifica a query, maschere o codice si fa in `ACCESS_SRC` e si rigenera il gestore, non dentro Access.