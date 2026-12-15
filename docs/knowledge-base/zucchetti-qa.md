# Domande e risposte tecniche con Zucchetti (Infinity)

> Copiato integralmente da `para pedir a tecnicos de Zucchetti.md` del progetto, aggiornato al 14/12/2026.
> Tracciamento delle domande tecniche poste al supporto/tecnici Zucchetti riguardo l'interfaccia InfinitySyncro, nell'ambito del progetto di integrazione TravelSpirit → Infinity.

**Nota di contesto:** prima di scrivere ogni domanda di questo documento è stata rivista tutta la documentazione già fornita (PDF di integrazione, i 5 XSD, i tracciati e gli XML di esempio) per confermare che l'informazione effettivamente non sia disponibile. Le operazioni di Update e Delete SONO definite a livello di schema (complexType `ZCPAdd...`, `ZCPUpdate...`, `ZCPDelete...` per i 5 business object, a livello testata e righe), quindi non serve chiedere se esistono — serve invece chiarire alcuni dettagli implementativi non coperti.

---

## ✅ 11. Fusione COCOMPANYID riscontrata ANCHE con chiamate Add_ separate e sequenziali (14/12/2026) — RISOLTO

**Contesto:** dopo il fix del 07/12/2026 (one-call-per-row, invece di batch multi-riga in una singola chiamata SOAP), è stato eseguito un nuovo test (14/12/2026, mattina) per verificare se il problema di fusione/convergenza dei COCOMPANYID fosse risolto, usando chiamate completamente separate e sequenziali — ognuna confermata `"finished"` via `doProcess` prima di inviare la successiva.

**Risultato (osservato):** Due aziende di test, TP97001 e TP97002, hanno ricevuto lo stesso `COCOMPANYID` interno e lo stesso `ANCODICE` sul rapporto, nonostante le chiamate fossero separate e confermate "finished" l'una prima dell'altra. TP97001 risultava PERSO, non duplicato.

**✅ RISPOSTA DI ZUCCHETTI (Andrea Gaggelli, 14/12/2026 14:36) — causa reale: NON era una fusione/convergenza, era un TRONCAMENTO SILENZIOSO:**

Lato Infinity (tabella `ba_contact`), `COIVA` è `nchar(12)` e `COFISCALCODE` è `nchar(16)`. I controlli di lunghezza erano disabilitati sull'azione usata nei nostri test: inviando una partita IVA con prefisso nazione (es. `"IT01234567901"`, 13 caratteri), Infinity la troncava in silenzio a 12 caratteri. Le due aziende di test avevano partite IVA diverse solo nell'ultima cifra: una volta troncate a 12 caratteri diventavano IDENTICHE — da qui l'apparente "fusione".

Zucchetti ha inoltre:
- riattivato i controlli di lunghezza sull'azione (un valore troppo lungo ora dà errore esplicito invece di troncare);
- raccomandato di non includere mai il prefisso nazione dentro `COIVA`/`COFISCALCODE`, ma di usare il tag `OFNATION`.

**Fix applicato:** nuova funzione `EstraiNazioneDaCodice` in `Modulo3_NuoveAziende.bas` che stacca il prefisso nazione SOLO quando il resto è interamente numerico, e lo passa come `OFNATION`.

**Stato:** RISOLTO (14/12/2026).

---

## ✅ 12. `MVCODCON` di un rapporto appena creato rifiutato come "non presente in archivio/tabella CONTI" — RISOLTO

**Contesto:** con due nuovi clienti onboardati senza fusione (TP98001 Azienda, TP98002 Persona), il tentativo di caricare un documento di test (`MVCODCON=2618`/`2619`, codice interno) è stato rifiutato con:

```
305. Il valore 2618|||C del campo MVCODCON non è presente in archivio.
Messaggio: Il valore originale [2618|||C] non è presente nel registro di
federazione relativo al flusso dati [ZS001] ed alla tabella [CONTI]
```

Stesso errore anche 15+ minuti dopo.

**✅ RISPOSTA DI ZUCCHETTI (Andrea Gaggelli, 14/12/2026 14:36) — errore nostro di codifica:**

Il campo `MVCODCON` deve riportare il **codice ESTERNO** del cliente (es. `"TP98001"`), non il codice interno Infinity. È l'import su AHRW che risolve da solo il codice esterno al cliente interno tramite il registro di federazione.

**Decisione presa:** sempre il codice esterno, coerente con come `ANCODICE_K`/`COCOMPANYID_K` sono già costruiti ovunque nel progetto.

**Fix applicato:** `XmlAddDocumento` (`Module1.bas`) ora costruisce `MVCODCON` come `"TP" & ContactId`.

**Stato:** RISOLTO (14/12/2026). Lavoro di test ripreso.

---

## 1. Contenuto di `dinamicDataType.xsd`

**Cosa serve:** i 5 XSD includono `<xs:include schemaLocation=".../dinamicDataType.xsd"/>`, file che definisce i tipi base (`ZCPchar1`, `ZCPKchar10`, `ZCPdate`, ecc.), incluso `ZCPAction` (il tipo dell'attributo `action` nei wrapper `ZCPUpdateBO...`). Non ci è mai stato fornito.

**Perché serve:** senza i valori dell'enumerazione `ZCPAction`, non possiamo costruire correttamente un payload di Update.

**✅ Confermato come BLOCCANTE REALE in test il 15/12/2026:** primo invio reale di un `Update_ZSYS_DOCUMENTI` del progetto (10 documenti modificati), rifiutato da Infinity con:

```
cvc-complex-type.4: l'attributo 'action' deve apparire sull'elemento
"BO_ZSYS_DOCUMENTI_d". Riga: 21 Colonna: 28
```

Conferma pratica di quanto dedotto dallo XSD: `action` (`ZCPAction`) e' `use="required"` su `ZCPUpdateBOZSYS_DOCUMENTI_d`, NON su `ZCPAddBOZSYS_DOCUMENTI_d` - per questo nessun test precedente (solo `Add_`) aveva mai incontrato il problema. Blocca oggi TUTTO il flusso di modifica documenti.

**Domanda concreta da fare a Zucchetti:** quali sono i valori validi di `action` su `BO_ZSYS_DOCUMENTI_d` in un `Update_ZSYS_DOCUMENTI`?

**Stato:** da richiedere - ora BLOCCANTE per il flusso di modifica documenti.

---

## 2. Esempio funzionante di Update e Delete

**Cosa serve:** un esempio di XML/SOAP reale per un'operazione Update e una Delete (idealmente su ZSYS_DOCUMENTI).

**Perché serve:** la documentazione fornita mostra il flusso completo solo per Add_.

**Stato:** da richiedere.

---

## 3. Comportamento di Update/Delete sul registro di federazione

**Cosa serve:** confermare cosa succede al registro di federazione quando si effettua una Delete di un record già importato (orfano?), o un Update (si può cambiare il codice esterno `_K`?).

**Stato:** da richiedere.

---

## 4. Relazione tra testata e righe nella Delete di ZSYS_DOCUMENTI

**Cosa serve:** confermare se cancellando la testata (`Delete_ZSYS_DOCUMENTI` con `MVSERIAL_K`) vengono eliminate automaticamente anche le righe di dettaglio, o serve farlo esplicitamente.

**Stato:** da richiedere.

---

## 5. Collegare un codice esterno (`_K`) a un'azienda/cliente GIÀ ESISTENTE in Infinity

**Cosa serve:** sapere come associare il nostro codice esterno (es. `TP023047`) a aziende/clienti già esistenti in Infinity (create manualmente) senza creare un duplicato.

**PARZIALMENTE RISOLTO (12/11/2026):**
- `Add_ZSYS_AZIENDE` non usa il codice esterno per rilevare un'azienda già esistente — usa una funzione di **convergenza su COIVA/COFISCALCODE**. Se coincidono con un'azienda già esistente, l'Add_ diventa un Update di quella azienda.
- Raccomandazione Zucchetti: usare sempre `Add_` (mai `Update_`), includendo sempre `COIVA`/`COFISCALCODE`.

**Domanda ancora aperta:** se i dati non coincidono esattamente (errore di battitura, formato diverso), la convergenza fallisce silenziosamente e crea un duplicato — esiste un modo di verifica preventiva?

**Aggiornamento 01/12/2026:** il servizio in lettura `zsys_qelenco_clienti_webservices` risponde in pratica a questa domanda (si può interrogare COIVA/COFISCALCODE prima dell'Add_).

**Aggiornamento 14/12/2026:** la fusione del punto 11 era proprio una manifestazione di questo stesso meccanismo (COIVA troncata, non un bug separato).

**Stato:** parzialmente risolto — meccanismo capito e documentato; resta il caso limite residuo di dati leggermente discordanti non dovuti a troncamento.

---

## 6. Come convertire una prefattura (`ZSYS_DOCUMENTI`) in fattura di vendita definitiva

**Cosa serve:** `Add_ZSYS_DOCUMENTI` crea solo un predocumento/prefattura (causale `PREF7`). Serve sapere se la conversione in fattura definitiva è manuale o automatizzabile via web service, e come tracciarla.

**Nota (13/11/2026):** confermato con amministrazione che lo strumento genera solo prefatture; gli incassi (ZSYS_INCASSI) sono fuori ambito, gestiti separatamente da amministrazione.

**✅ CHIUSO il 14/12/2026 — risolto internamente, senza bisogno di Zucchetti:** amministrazione ha verificato che il passaggio prefattura → fattura definitiva è fattibile e semplice (operazione manuale lato amministrazione/AHRW, compatibile col flusso attuale).

**Stato:** CHIUSO (14/12/2026).

---

## 7. `Add_ZSYS_RAPPORTI` per una Persona fallisce con errore 450 "Forma giuridica: campo obbligatorio"

**Contesto (20/11/2026):** la creazione della Persona (`ZSYS_PERSONE`) funziona; il rapporto cliente, con lo stesso schema usato per le Aziende (incluso il tag `Descri`), falliva sempre con:

```
ErrorCode="450" ErrorTable="CONTI"
Error="... [Forma giuridica : campo obbligatorio.]"
```

**RISOLTO E CONFERMATO IN TEST il 24/11/2026:** risposta di Andrea Gaggelli — la causa reale era il tag `Descri` (ordine Nome/Cognome non coincidente con l'anagrafica). Fix: rimuovere `Descri`, aggiungere `CompanyId` con lo stesso valore di `ANCOMPANYID`. Applicato in `Modulo3_NuoveAziende.bas` e ritestato con successo end-to-end.

**Stato:** RISOLTO.

---

## 8. Campo per memorizzare il Contact id TravelSpirit su un'anagrafica di tipo Persona

**Contesto (20/11/2026):** per le Aziende si usa `COTITLEADD`; `ZSYS_PERSONE` non ha un campo equivalente.

**Aggiornamento 01/12/2026:** Zucchetti ha risposto che l'unico campo note disponibile è sul RAPPORTO (`AN__NOTE`, su `ZSYS_RAPPORTI`), non sull'anagrafica Persona. Prova di import funzionante con `AN__NOTE='TravelSpirit: 777099'`. **Chiarimento importante:** `AN__NOTE` viene SEMPRE SOVRASCRITTO, mai accodato.

**Stato:** risposta parziale ricevuta (usare `AN__NOTE` sul rapporto, con il limite della sovrascrittura) — adottato come meccanismo standard di matching, sia per Aziende sia per Persone (vedi `Module1.bas`/`Modulo3_NuoveAziende.bas`).

---

## 9. Credenziali per il nuovo servizio in lettura `zsys_qelenco_clienti_webservices`

**Contesto (01/12/2026):** Zucchetti ha esposto un nuovo servizio SOAP in sola lettura su aziende/persone/rapporti, con WSDL dedicato ed operazione `_TabularQuery` (righe strutturate `Records/item`).

**Primo tentativo:** fallito con SOAP Fault "Access denied" riusando le credenziali di InfinitySyncro — servizio richiede credenziali proprie.

**✅ RISOLTO (01/12/2026):** l'utente ha ottenuto le credenziali corrette e il test ha restituito 2598 righe.

**✅ Aggiornamento 02/12/2026 — ESTESO:** Zucchetti ha aggiunto 3 nuovi campi alla query: `ANCODIVA` (Codice IVA), `ANCODPAG` (Codice Pagamento), `MVCONTRO` (Conto Contabile Ricavo, calcolato come MAX sulle righe documento del cliente). Integrati in `Modulo5_LecturaAnagrafiche.bas`/`Module1.bas`: "Mappature" ora legge questi 3 valori direttamente da Infinity ad ogni "Aggiorna".

**Stato:** RISOLTO (incluso il punto 6 dell'estensione dei campi).

---

## 10. (Da completare con l'avanzamento del progetto)

Spazio per future domande tecniche a Zucchetti man mano che emergono durante la progettazione o l'implementazione.
