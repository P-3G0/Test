# Gestionale per il controllo e la riconciliazione delle codifiche

**Caso studio professionale — Christian Pegoraro**

## Contesto

In un contesto di laboratorio, la gestione delle codifiche associate ai tracciati elettronici dei risultati era svolta manualmente. Durante le verifiche emersero associazioni duplicate o incoerenti tra identificativi del committente e parametri interni.

Il progetto originale è nato per centralizzare le segnalazioni, automatizzare i controlli ripetitivi e ridurre il rischio di implementare associazioni errate. L'operatore rimaneva responsabile della valutazione dei casi ambigui e dell'approvazione delle modifiche.

## Contributo personale

Christian ha ideato il progetto dopo il passaggio di consegne, definito la logica di funzionamento, progettato il gestionale e scritto il codice. Ha utilizzato l'intelligenza artificiale come supporto per le parti di codice più complesse, la revisione e i commenti. Il progetto è stato accompagnato da documentazione operativa per agevolare il passaggio di consegne e la manutenzione.

## Funzionalità del progetto originale

- Acquisizione e strutturazione di segnalazioni provenienti da email e file di tracciato.
- Controllo delle associazioni tra codici esterni e parametri interni.
- Individuazione di duplicati, incongruenze e codici mancanti.
- Consultazione delle anagrafiche e gestione delle eccezioni con intervento dell'operatore.
- Registrazione degli interventi, delle richieste al committente e dei casi da rielaborare.
- Interfaccia operativa per filtrare e gestire le anomalie.
- Integrazione con database relazionali, servizi cloud e API esterne.
- Controlli prima delle scritture, transazioni e gestione degli errori.

## Tecnologie utilizzate

Excel, VBA, UserForm, SQL, database relazionale, ADODB, dizionari in memoria, array, HTTP/JSON, sincronizzazione cloud e documentazione operativa.

## Materiale di portfolio

| File | Contenuto |
|---|---|
| [Gestionale_codifiche_demo.xlsx](Gestionale_codifiche_demo.xlsx) | Dimostrazione Excel locale con dati sintetici e formule ricalcolabili. |
| [MANUALE_DEMO.md](MANUALE_DEMO.md) | Guida alla demo, schema funzionale originale generalizzato e casi di test. |

### Come provare la demo

1. Scaricare e aprire il file Excel.
2. Consultare il foglio **Dashboard** con i conteggi delle segnalazioni per esito.
3. Modificare i codici nei campi gialli del foglio **Segnalazioni**, oppure le associazioni nel foglio **Mappature**.
4. Verificare che gli esiti e la dashboard si aggiornino.
5. Usare le colonne dedicate all'operatore per simulare la decisione e il tracciamento di un intervento.

## Limiti e riservatezza

Il materiale pubblico è una **ricostruzione dimostrativa creata per il portfolio nel dicembre 2026**, non una distribuzione dell'applicativo aziendale originale. Nessun record reale, codice sorgente aziendale, credenziale, endpoint o configurazione di produzione è stato trasferito nel file.

La demo non contiene macro originali e non effettua connessioni, sincronizzazioni o scritture su database; illustra in locale la logica di riconciliazione. Le funzionalità dell'applicativo originale sono descritte a livello generale, sulla base del manuale e dell'analisi statica svolta sul file. L'efficacia operativa e i risparmi quantitativi non sono presentati come verificati.
