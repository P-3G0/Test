# Manuale operativo e nota tecnica

**Gestione delle codifiche e delle segnalazioni — edizione portfolio**  
**Autore del progetto originale:** Christian Pegoraro  
**Edizione dimostrativa:** dicembre 2026

## 1. Obiettivo

Il gestionale originale è stato concepito per semplificare il controllo delle codifiche dei parametri analitici su tracciati elettronici, rilevare incoerenze e organizzare il lavoro di verifica.

Questa edizione pubblica mostra la logica essenziale attraverso un workbook nuovo, indipendente dai sistemi aziendali. Gli identificativi, le descrizioni e i casi sono tutti inventati.

## 2. Struttura dimostrativa

| Foglio | Scopo |
|---|---|
| Dashboard | Riepilogo automatico per esito e quadratura delle segnalazioni. |
| Segnalazioni | Dati in ingresso, conteggi, classificazione, azione suggerita e campi per la decisione dell'operatore. |
| Mappature | Archivio dei codici esterni e interni con casi di duplicazione e associazioni multiple introdotti appositamente. |

I campi gialli sono modificabili. Nella demo sono predisposte 20 righe per ciascuna delle due tabelle. Per ampliare l'esempio oltre tale capacità occorre estendere coerentemente i riferimenti delle formule.

## 3. Regole di classificazione

La verifica è basata sulla coppia di codici esterno/interno e sul numero di occorrenze del codice esterno nell'archivio. I conteggi sono esposti nelle colonne F e G.

| Esito | Condizione | Azione suggerita |
|---|---|---|
| Dati incompleti | Manca almeno uno dei due codici. | Completare i campi. |
| Conflitto | La coppia esiste e lo stesso codice esterno compare anche con un altro codice interno. | Valutare le diverse associazioni. |
| Duplicato | La coppia figura più di una volta, senza altre associazioni per quel codice esterno. | Verificare le duplicazioni. |
| Corrispondenza | La coppia esiste una sola volta e non ha associazioni concorrenti. | Verificare e chiudere. |
| Discordanza | Il codice esterno esiste, ma non per quello interno indicato. | Verificare il parametro interno. |
| Da richiedere | Nessuna associazione per il codice esterno. | Valutare una richiesta di codifica. |

Le righe senza ID segnalazione non vengono classificate. Le associazioni da verificare non vengono modificate automaticamente.

## 4. Flusso di lavoro dell'applicativo originale (generalizzato)

```mermaid
flowchart TD
  I[Acquisizione segnalazioni] --> N[Normalizzazione dei dati]
  N --> C[Confronto con archivio di riferimento]
  C --> K{Esito del controllo}
  K -->|Corrispondenza| V[Verifica e chiusura]
  K -->|Ambiguità o duplicato| A[Analisi e scelta operatore]
  K -->|Codice non riconosciuto| R[Richiesta o ricerca di riferimento]
  A --> P[Validazione della modifica]
  R --> P
  P --> T[Registrazione e aggiornamento controllato]
  V --> L[Tracciamento]
  T --> L
```

Il progetto originale utilizzava moduli VBA specializzati per acquisizione, ricerca, controllo, interfaccia e aggiornamento dei dati. Le mappe in memoria supportavano il confronto su archivi di riferimento. Le scritture sul database erano previste tramite transazioni con conferma o rollback, secondo le condizioni implementate; la presenza del codice non equivale a una certificazione dell'integrità end-to-end.

Le integrazioni con posta, cloud e API consentivano la gestione dei flussi in un contesto multiutente. Nella demo le integrazioni sono volutamente escluse: tutti i dati e i calcoli rimangono nel foglio Excel.

## 5. Casi di prova

Il dataset iniziale contiene 12 segnalazioni sintetiche.

| Esempio | Codice esterno | Codice interno | Esito atteso |
|---|---|---|---|
| DEMO-001 | EXT-001 | INT-101 | Corrispondenza |
| DEMO-003 | EXT-003 | INT-103 | Duplicato |
| DEMO-004 | EXT-004 | INT-104 | Conflitto |
| DEMO-006 | EXT-005 | INT-999 | Discordanza |
| DEMO-007 | EXT-008 | INT-108 | Da richiedere |
| DEMO-009 | EXT-006 | (vuoto) | Dati incompleti |

**Risultati attesi del dataset iniziale:** 3 corrispondenze, 2 duplicati, 2 conflitti, 2 discordanze, 2 codici da richiedere e 1 caso incompleto. La dashboard deve indicare un totale di 12 segnalazioni e una quadratura OK.

Per verificare il ricalcolo, cambiare nel foglio Segnalazioni il codice interno del primo caso da INT-101 a INT-999: l'esito diventa Discordanza. Cancellandolo, diventa Dati incompleti. Ripristinare INT-101 per tornare alla situazione iniziale.

## 6. Manutenzione e sicurezza

Nel progetto originale il metodo operativo dichiarato prevedeva sviluppo su copie di test, collaudi con dati corretti ed errati, verifica delle anomalie e documentazione per i successori.

In questa versione pubblica non sono presenti accessi esterni, password, URL di servizio, dati di clienti, indirizzi di posta, stringhe di connessione, schema del database aziendale o sorgente VBA di produzione. Non va usata in un ambiente produttivo.
