# 04_BANC - conti bancari

Raccoglie i movimenti dei conti dai file scaricati dalle banche: Poste (`PST`), Fineco (`FNC`), Intesa (`INT`). Per ora in Access; poi in SQLite e Rust (regole 6.2 e 6.7).

| File | Cosa è |
|---|---|
| `MDB\04_BANC_DATI.mdb` | il **proprietario**: tutte le tabelle, una di movimenti per ogni conto |
| `MDB\04_BANC_GE.mdb` | il **gestore**: si apre questo. Collegamenti, query, finestra unica con menu dei servizi e pagine (regola 5.2.13), 2 report; nessun dato |
| `04_<COD>\XLS\` | i file `.xls` e `.xlsx` scaricati dalla banca (dati personali, fuori da git) |
| `ACCESS_SRC\P04_BANC_CONTI.psd1` | i conti, il formato del file di ogni banca, i tipi di operazione |
| `ACCESS_SRC\01_CREA_DATI.ps1` | crea il proprietario se manca e importa i file. Si può rilanciare: aggiunge solo i movimenti che mancano |
| `ACCESS_SRC\02_CREA_GE.ps1` | crea il gestore dai sorgenti (`P04_BANC_QUERY.sql`, moduli `.bas`); si può rifare quando si vuole |
| `ACCESS_SRC\03_COLLAUDO.ps1` | 46 prove su una copia; i dati veri non si toccano |

## Tabelle
| Tabella | Contenuto |
|---|---|
| `P04_PST_TB01_MOVIMENTI`, `P04_FNC_TB01_MOVIMENTI`, `P04_INT_TB01_MOVIMENTI` | movimenti, una tabella per conto, con gli stessi campi |
| `P04_BANC_TB01_CONTI`, `TB02_INTESTATARI` | titolo e IBAN; intestatari e contitolari |
| `P04_BANC_TB03_TIPI` | tipi di operazione e testi con cui si riconoscono |
| `P04_BANC_TB04_ESTRATTI` | file importati: periodo, saldi, totali |

## Chiave univoca del movimento
`CHIAVE` = `<CONTO>_<data contabile>_<impronta>_<progressivo>`, per esempio `PST_20221206_3F9A1C2B4D_01`. È unica fra tutte le banche.
- **Impronta**: prime 10 cifre dello SHA-256 di data contabile, data valuta, uscita, entrata, descrizione e descrizione estesa. Dipende solo dai dati della banca: lo stesso movimento in due file ha la stessa chiave ed entra una volta sola.
- **Progressivo**: `02`, `03`... per operazioni del tutto identiche nello stesso giorno.
- `RIF_BANCA` è il codice dato dalla banca (TRN, numero di operazione, mandato). Non può fare da chiave: Fineco e Intesa non lo danno, e per Poste manca in molti movimenti o si ripete (bonifico e sua commissione).
- Limite: se la banca cambia il testo della descrizione tra due scarichi dello stesso periodo, il movimento risulta nuovo.

## Uso
- **File nuovo della banca**: si copia in `04_<COD>\XLS`, si chiude il gestore, si lancia `01_CREA_DATI.ps1`. Se il file non quadra con i saldi (Fineco, Intesa) o ha un formato diverso, non si scrive niente.
- Nel gestore si cambiano tipo, note, da verificare e attivo; i dati della banca sono bloccati. Niente si elimina: si toglie la spunta ad Attivo.
- L'IBAN vero si scrive nel gestore, pagina Conti e intestatari.
- Una modifica a query, maschere o codice si fa in `ACCESS_SRC` e si rigenera il gestore, non dentro Access.
