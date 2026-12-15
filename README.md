# Conessione TravelSpirit - Infinity

Strumento VBA (Excel) per l'integrazione tra **TravelSpirit** e **Infinity (Zucchetti)**: genera e invia automaticamente le prefatture (ZSYS_DOCUMENTI) e gestisce l'onboarding di nuove aziende/persone/rapporti.

## Struttura del repository

- `src/` — i moduli VBA del progetto (estratti dal file Excel `Conessione_TP_-_Infinity.xlsm`)
- `docs/` — documentazione tecnica e di processo
- `docs/knowledge-base/` — base di conoscenza: domande/risposte con Zucchetti, stato di avanzamento, decisioni prese

## Moduli principali

| Modulo | Responsabilità |
|---|---|
| `Module1.bas` | Orchestrazione: Aggiorna/Analizza/Carica, generazione XML documenti |
| `Modulo2_InfinitySOAP.bas` | Client SOAP di basso livello (connect/initXml/putXml/closeXml/doProcess/checkDoProcess/getXml), Log unificato |
| `Modulo3_NuoveAziende.bas` | Onboarding di aziende/persone + rapporti nuovi |
| `Modulo4_AggiornaAziende.bas` | Aggiornamento massivo di COTITLEADD su aziende già esistenti in Infinity |
| `Modulo4_AggiornaNoteRapporti.bas` | Backfill del Contact id in AN__NOTE per rapporti storici |
| `Modulo5_LecturaAnagrafiche.bas` | Lettura (sola lettura) di aziende/persone/rapporti da Infinity |
| `Modulo6_LecturaDocumenti.bas` | Lettura (sola lettura) di documenti da Infinity |

Vedi `docs/knowledge-base/hallazgos-desarrollo.md` per il dettaglio sessione per sessione, e `docs/knowledge-base/zucchetti-qa.md` per tutte le domande/risposte scambiate con il supporto tecnico Zucchetti.
