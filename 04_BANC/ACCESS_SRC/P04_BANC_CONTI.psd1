# P04_BANC_CONTI.psd1 - i conti delle banche: titolo, intestatari, come si legge il file scaricato. Lo usa 01_CREA_DATI.ps1.
# Un conto nuovo = una voce qui, la riga in 03_CODICI\CODICI.csv e la cartella 04_<COD>\XLS: il resto del codice non cambia.
#   Titolo       titolo provvisorio: l'IBAN vero si scrive nel gestore, mai qui (questo file va su GitHub)
#   Foglio       foglio di Excel; Testata = riga delle intestazioni (espressione regolare, celle separate da |)
#   Colonne      posizione (da 0) di data contabile, valuta, uscite, entrate, descrizione, descrizione estesa (-1 = non c'è)
#   Dal .. SaldoFin  espressioni regolari sulle righe fino alla testata; vuote se la banca non dà il valore
#   Riferimento  il codice dell'operazione dato dalla banca, se c'è nella descrizione (campo RIF_BANCA)
# Tipi: TIPO|Descrizione|modelli separati da |; vale il primo che corrisponde, per tutte le banche.
@{
  Conti = @{
    PST = @{
      Nome = 'Poste'; Titolo = 'XXXX_XXX *** IBAN POSTE'; Intestatari = @('ARC_LGN', 'RSS_VTR')
      Foglio = 'ListaMovimenti'; Testata = '^Data Contabile\|Data Valuta\|Addebiti \(euro\)\|Accrediti \(euro\)\|Descrizione operazioni'
      Colonne = @(0, 1, 2, 3, 4, -1)
      Dal = '(?m)^da: \(gg/mm/aaaa\): (\S+)'; Al = '(?m)^a: \(gg/mm/aaaa\): (\S+)'; SaldoIni = ''; SaldoFin = ''
      Riferimento = '\b(TRN \S+(?: \d+IT)?|OPERAZIONE \d+|MAN\.\S+)'
    }
    FNC = @{
      Nome = 'Fineco'; Titolo = 'XXXX_XXX *** IBAN FINECO'; Intestatari = @('RSS_VTR')
      Foglio = 'Lista Movimenti'; Testata = '^DataOperazione\|DataValuta\|Entrate\|Uscite\|Descrizione\|DescrizioneCompleta'
      Colonne = @(0, 1, 3, 2, 4, 5)
      Dal = 'Periodo: dal (\S+)'; Al = 'Periodo: dal \S+ al (\S+)'; SaldoIni = 'Saldo \S+ al \S+: ([\d.,]+)'; SaldoFin = '(?s)Saldo \S+ al .*?Saldo \S+ al \S+: ([\d.,]+)'
      Riferimento = ''
    }
    INT = @{
      Nome = 'Intesa'; Titolo = 'XXXX_XXX *** IBAN INTESA'; Intestatari = @('ARC_LGN')
      Foglio = 'Lista Movimenti'; Testata = '^Data\|Valuta\|Descrizione\|Addebiti\|(Accrediti)?\|Descrizione Estesa'
      Colonne = @(0, 1, 3, 4, 2, 5)
      Dal = 'Saldo contabile iniziale al: (\S+)'; Al = 'Saldo contabile finale al: (\S+)'; SaldoIni = 'Saldo contabile iniziale al: \S+ ([\d.,]+)'; SaldoFin = 'Saldo contabile finale al: \S+ ([\d.,]+)'
      Riferimento = ''
    }
  }
  Tipi = @(
    'COMMISSIONI|Commissioni della banca|COMMISS*'
    'STIPENDIO|Stipendio o pensione|STIPENDIO/PENSIONE*|ACCREDITO PER STIPENDIO*'
    'CASHBACK|Rimborsi ScontiPoste|ACCREDITO CASHBACK*'
    'POS|Pagamenti con carta|PAGAMENTO POS*'
    'INTERNET|Pagamenti con carta su internet|PAGAMENTO INTERNET*'
    'PEDAGGIO|Pedaggi autostradali|PEDAGGIO*'
    'PRELIEVO|Prelievi di contante|PRELIEVO*'
    'SDD|Addebiti diretti (utenze)|ADDEBITO DIRETTO*|ADDEBITO PREAUTORIZZATO*'
    'BONIFICO|Bonifici|BONIFICO*|VOSTRA DISPOS. DI BONIFICO*'
    'BOLLETTINO|Bollettini postali|PAGAMENTO ONLINE*'
    'POSTEPAY|Ricariche Postepay|RICARICA POSTEPAY*'
    'TELEFONO|Ricariche del telefono|RICARICA TRAMITE INTERNET:TIMCARD*'
    'BOLLO_AUTO|Bollo auto|PAGAMENTO BOLLO AUTO*'
    'BOLLO|Imposta di bollo|IMPOSTA DI BOLLO*'
    'CANONE|Canone del conto|ADDEBITO COSTO MENSILE*'
    'BONUS|Bonus sul canone del conto|BONUS COSTO MENSILE*'
    'COMPETENZE|Competenze e interessi|COMPETENZE*|INTERESSI*'
    'ALTRO|Non riconosciuto: da verificare|'
  )
}
