Attribute VB_Name = "Modulo1"
Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Aggiorna / Analizza / Carica
' Foglio1=Main, Foglio2=Base Nuovi, Foglio3=Base Modifiche,
' Foglio4=Base TP, Foglio5=Base Consolidata, Foglio6=Mappature.
' Si usano sempre i CodeName dei fogli (mai il nome della linguetta).
' =====================================================================
'
' FLUSSO ATTUALE (stato al 07/12/2026):
'   1) Aggiorna:
'      - aggiorna "Base TP" dalla query Power Query (export TravelSpirit)
'      - ripopola "Mappature" per intero dai dati Infinity (anagrafiche +
'        rapporti clienti, query zsys_qelenco_clienti_webservices)
'      - ripopola "Base Consolidata" per intero dai documenti Infinity
'        (query zsys_qelenco_documenti_webservices), risolvendo il
'        cliente di ogni documento tramite "Mappature"
'      - svuota "Base Nuovi" e "Base Modifiche"
'   2) Analizza: confronta "Base TP" con "Base Consolidata" (chiave
'      Document id + Contact id) -> popola "Base Nuovi"/"Base Modifiche",
'      e propone le aziende/persone non ancora mappate in
'      "Nuove aziende e persone"
'   3) Carica: genera l'XML ZSYS_DOCUMENTI dalle righe marcate e lo salva
'      nella cartella OneDrive "01 - XML". "Base Consolidata" NON si
'      scrive piu' da qui: si rilegge da Infinity al prossimo Aggiorna.
'
' Il Codice IVA e' un campo A LIVELLO DI DOCUMENTO (colonna aggiunta a
' mano in Base Nuovi/Modifiche/Consolidata), non piu' solo dell'azienda.
' 22/12/2026 (hallazgo #38): il matching aziende/persone e documenti si
' basa UNICAMENTE sul Contact VAT number (Base TP) confrontato con
' COIVA/COFISCALCODE (Mappature), normalizzato con NormalizzaPartitaIva -
' vedi TrovaMappatura/CaricaMappature. AN__NOTE (formato "TravelSpirit:
' <Contact id>") NON si legge piu' da nessuna parte per matching - resta
' solo come campo scritto da Modulo3_NuoveAziende.bas al momento
' dell'onboarding, senza alcun consumo funzionale. Per risolvere il
' Contact id di un documento gia' presente in Infinity (MVCODCON),
' "Base Consolidata" passa dal VAT del cliente (via Mappature) e lo
' cerca in Base TP (CaricaIndiceVatContactIdBaseTP) - vedi
' RicostruisciBaseConsolidataDaInfinity/CaricaMappaturaPerCodice. Se un
' documento non risolve (VAT vuoto in Mappature, o non trovato in Base
' TP), "Base Consolidata" lo scrive comunque, con un Contact id di
' fallback "?" & MVCODCON, cosi' resta visibile per indagare.
'
' "Base Consolidata" porta, oltre alle 9 colonne equivalenti a Base TP +
' Codice IVA (colonne 1-11, usate da Analizza/Carica), anche TUTTI i 25
' campi grezzi ricevuti da Infinity per ogni documento (colonne 12-36,
' stesso ordine di CampiTabularDocumenti in Modulo6_LecturaDocumenti.bas),
' solo a scopo di consultazione/controllo - Analizza e Carica continuano
' a usare solo le colonne 1-11.
'
' 14/12/2026: AggiornaMappatureDaInfinity resa Public (prima Private) -
' richiamata anche da Modulo3_NuoveAziende.bas (CaricaNuoveAziende) subito
' dopo aver creato con successo aziende/persone/rapporti, cosi' "Mappature"
' si aggiorna da sola senza che l'utente debba premere "Aggiorna" a mano.
'
' 14/12/2026 (2): MappaturaCompleta semplificata - blocca SOLO se manca il
' Codice Cliente (ANCODICE). Conto Contabile Ricavo e Codice Pagamento,
' se Infinity non li ha ancora valorizzati, vengono sostituiti con un
' default locale da ApplicaDefaultMappatura PRIMA di generare il
' documento in Carica (vedi quella funzione per il perche': il Conto
' Contabile Ricavo lato Infinity si calcola come MAX sui documenti GIA
' ESISTENTI del cliente, quindi per un cliente nuovo sarebbe sempre
' vuoto - bloccare su quello impedirebbe per sempre il primo documento di
' qualunque cliente nuovo).
'
' 14/12/2026 (3) - risposta Zucchetti (Andrea Gaggelli, 14:36): il
' bloccante "MVCODCON non presente in archivio/tabella CONTI" NON era un
' problema di sincronizzazione - era un errore nostro di codifica.
' Zucchetti ha confermato che in Add_/Update_ZSYS_DOCUMENTI il campo
' MVCODCON deve riportare il CODICE ESTERNO del cliente (quello che
' usiamo come COCOMPANYID_K/ANCODICE_K, es. "TP98001"), NON il codice
' interno Infinity (quello che leggiamo in "Mappature", es.
' "000000000002618", ne' senza gli zeri davanti). E' l'import su AHRW che,
' dato il codice esterno, risolve da solo a quale cliente interno
' corrisponde. XmlAddDocumento ora ricostruisce il codice esterno dal
' Contact id della riga (stesso prefisso "TP" usato da
' Modulo3_NuoveAziende.bas), invece di usare il Codice Cliente letto da
' "Mappature" (che resta comunque usato per decidere se il cliente e'
' mappato - vedi MappaturaCompleta).
'
' 14/12/2026 (4): NumeroSicuro corretta - interpretava SEMPRE il "."
' come separatore delle migliaia (convenzione europea) e lo eliminava,
' quindi un importo gia' in formato con il punto come decimale (es.
' "365.75", come arriva da "Base TP"/TravelSpirit) diventava "36575"
' (perdeva la virgola decimale, importo moltiplicato per 100) - bug
' confermato in test il 14/12/2026 (MVPREZZO="36575.00" invece di
' "365.75" per il cliente TP99104). Corretta per riconoscere da sola il
' formato (solo punto / solo virgola / entrambi, nel qual caso l'ultimo
' simbolo che compare e' il separatore decimale) invece di assumere
' sempre la convenzione europea.
'
' 14/12/2026 (5): aggiunta NormalizzaPartitaIva, usata da TrovaMappatura -
' il campo COIVA pubblicato da Infinity in "Mappature" arriva SENZA il
' prefisso di nazione (es. "2345678901"), mentre "Contact VAT number" in
' Base TP/TravelSpirit lo porta (es. "IT02345678901"). Senza normalizzare,
' TrovaMappatura non trovava mai una corrispondenza per VAT e trattava
' clienti aziendali GIA' mappati come "non mappati" - bug confermato in
' test il 14/12/2026 (5 documenti di Alpha Viaggi/Beta Turismo scartati
' da Carica come "cliente non mappato" nonostante le aziende e i rapporti
' fossero gia' stati creati con successo in Infinity).
'
' 14/12/2026 (5b): NormalizzaPartitaIva corretta per rimuovere anche gli
' zeri iniziali dal resto numerico, non solo il prefisso alfabetico -
' COIVA pubblicato da Infinity e' un valore NUMERICO (es. 2345678901,
' senza lo zero iniziale eventualmente presente nella Partita IVA reale),
' mentre il semplice taglio del prefisso "IT" da "IT02345678901" dava
' "02345678901" (con lo zero) - ancora nessuna corrispondenza. Bug
' confermato in un secondo test lo stesso giorno, con la funzione gia'
' corretta per il prefisso ma non ancora per lo zero iniziale.
'
' 14/12/2026 (6): XmlAddDocumento scriveva i campi della riga documento
' (ZSYS_DOCUMENTI_d) in un ordine diverso da quello richiesto dallo XSD
' ufficiale (ZSYS_DOCUMENTI.xsd), che e' una xs:sequence rigida: l'ordine
' corretto e' CPROWNUM_K, MVCODICE, MVDESART, MVNUMRIF_K, MVCODIVA,
' MVPREZZO, MVSCONT1, MVSCONT2, MVCONTRO (saltando gli elementi opzionali
' non valorizzati, es. MVUNIMIS/MVQTAMOV/MVDESSUP/MVINICOM/MVFINCOM).
' Scrivevamo invece MVNUMRIF_K prima di MVCODICE, e MVDESART dopo
' MVSCONT2 invece che subito dopo MVCODICE - Infinity rifiutava il file
' con errore di validazione XSD (cvc-complex-type.2.4.a, "contenuto non
' valido che inizia con l'elemento MVCODICE"), confermato in test il
' 14/12/2026. Corretto l'ordine di scrittura per rispettare la sequenza
' dello schema.
'
' 14/12/2026 (7): MVDESART (costruito come tripName & " - Booking " &
' bookingNr) puo' superare i 40 caratteri consentiti dallo schema
' (tipo "ZCPchar40"). Se succede, Infinity scarta l'INTERO file XML
' (non solo il documento incriminato), perche' valida lo XSD prima di
' processare qualunque riga - bug confermato in test il 14/12/2026 (un
' lotto di 15 documenti e' stato rifiutato per intero a causa di un solo
' "Trip name" lungo: "Tour Enogastronomico Toscana - Booking BK-90029",
' 47 caratteri, errore cvc-maxLength-valid). Aggiunta la funzione
' TroncaTesto, che accorcia il valore di MVDESART a 40 caratteri prima
' di scriverlo nell'XML, cosi' un Trip name/Booking Nr. lungo non blocca
' piu' l'intero lotto.
'
' 15/12/2026 (8): "Analizza" non riconosceva MAI un documento gia'
' esistente come "modificato" - li trattava sempre come "nuovo", anche
' quando Document id + Contact id coincidevano con uno gia' presente in
' "Base Consolidata". Causa: la chiave di "Base Consolidata" si costruisce
' in RicostruisciBaseConsolidataDaInfinity risolvendo il Contact id del
' documento tramite CaricaMappaturaPerCodice, che confronta il MVCODCON
' del documento (cosi' come lo restituisce Infinity, CON padding di zeri,
' es. "000000000002632") contro ANCODICE in "Mappature" (pubblicato da
' Infinity SENZA padding, es. "2632") - stesso valore numerico, stringhe
' diverse, il confronto esatto falliva SEMPRE. Risultato: ogni documento
' finiva con il Contact id di fallback "?<MVCODCON>", che non puo' mai
' coincidere con "Document id|Contact id" costruito da ChiaveDi su Base
' TP - bug confermato in test il 15/12/2026 (10 documenti modificati in
' Base TP, tutti riproposti come "nuovi" invece che in "Base Modifiche";
' confermato anche retroattivamente su tutte le "Aggiorna" dal 07/12/2026
' in poi, che riportavano sempre "0 con Contact id risolto" nel foglio
' "Log"). Aggiunta la funzione NormalizzaCodiceConto (toglie gli zeri
' iniziali, solo se il valore e' interamente numerico) e applicata sia in
' CaricaMappaturaPerCodice (chiave del dizionario) sia in
' RicostruisciBaseConsolidataDaInfinity (valore cercato), cosi' i due lati
' si confrontano nello stesso formato.
'
' 15/12/2026 (8b): anche dopo il fix (8), "Analizza" continuava a NON
' riconoscere i documenti modificati - il Contact id ora risolveva
' correttamente, ma il "Document id" che Infinity restituisce per
' MVNUMDOC arriva come testo con un decimale finale (es. "151210.0"),
' mentre "Document id" in Base TP e' un numero intero puro (151210,
' Trim$(CStr(...)) = "151210" senza decimale). La colonna "Chiave" di
' "Base Consolidata" e' testo puro (contiene "|", Excel non la riconosce
' come numero), quindi conservava il valore letterale con ".0" - mai
' uguale alla chiave "151210|151201" costruita da ChiaveDi su Base TP -
' bug confermato in test il 15/12/2026 (stessi 10 documenti del fix (8),
' ancora "nuovi" invece di "modificati" dopo aver applicato solo quel
' fix). Aggiunta la funzione NormalizzaIdDocumento (toglie un eventuale
' suffisso ".0" finale) e applicata al docId in
' RicostruisciBaseConsolidataDaInfinity, prima di usarlo sia nella
' colonna "Document id" sia nella "Chiave" di "Base Consolidata".
'
' 15/12/2026 (8c): "Document date" risultava SEMPRE "modificato" in
' Analizza, anche per documenti mai toccati (confermato in test il
' 15/12/2026, dopo i fix (8)/(8b): le altre 9 colonne confrontavano
' correttamente, solo "Document date" restava evidenziata su tutte le
' righe). Causa: in "Base Consolidata" la data arriva da Infinity come
' TESTO ISO-8601 con ora e fuso ("2026-12-15T00:00:00+01:00"), mentre in
' Base TP e' una vera Data di Excel - Trim$(CStr(...)) produce stringhe
' diverse per lo STESSO giorno (es. "2026-12-15T00:00:00+01:00" contro
' "15/12/2026"). Aggiunta la funzione NormalizzaDataConfronto (riduce
' entrambi i formati alla sola parte "yyyy-mm-dd") e usata SOLO per la
' colonna "Document date" nel confronto di Analizza (colonna 2 delle 9 di
' Base TP), lasciando le altre 8 colonne invariate.
'
' 15/12/2026 (8d): altri due falsi positivi nello stesso confronto di
' Analizza, stessa causa del (8c) - formati diversi per lo stesso dato,
' non un cambiamento reale - confermati in test il 15/12/2026:
'   - "Contact VAT number" (colonna 7): in "Base Consolidata" il VAT
'     viene da COIVA/COFISCALCODE di "Mappature", pubblicati da Infinity
'     SENZA il prefisso di nazione (es. "1512011234"), mentre in Base TP
'     il VAT lo porta (es. "IT01512011234") - stesso problema gia' noto
'     per TrovaMappatura (vedi NormalizzaPartitaIva sotto), qui riusata
'     anche nel confronto.
'   - "Contact name" (colonna 6): per le Persone, "Base Consolidata" usa
'     il COTITLE cosi' come lo salva Infinity (convenzione "Cognome
'     Nome", es. "Bianchi Luca"), mentre Base TP/TravelSpirit porta
'     "Nome Cognome" (es. "Luca Bianchi") - stesso nominativo, ordine
'     diverso. Aggiunta la funzione NormalizzaNomeConfronto (ordina
'     alfabeticamente le singole parole del nome, cosi' l'ordine non
'     conta nel confronto).
'
' 15/12/2026 (8e): "Total (excl. VAT)" (colonna 4) risultava SEMPRE
' "modificato" in Analizza, stessa causa degli altri falsi positivi -
' confermato in test il 15/12/2026 (importi IDENTICI, es. 245 e 245,
' segnalati comunque come cambiati). Causa: in Base TP l'importo e'
' TESTO (es. "345.00", col punto e i due decimali), mentre in "Base
' Consolidata" (MVPREZZO da Infinity) e' un vero Numero (es. 345 o
' 99.9, senza decimali fissi) - Trim$(CStr(...)) produce stringhe
' diverse per lo stesso importo. Fix: nel confronto si usa
' ImportoXml(NumeroSicuro(v)) su entrambi i lati (stessa coppia di
' funzioni gia' usata per generare l'XML), cosi' si confronta sempre lo
' stesso formato "0.00" indipendentemente dal tipo di partenza.
'
' 15/12/2026 (13): "Document date" in "Base Modifiche" mostrava DUE
' formati diversi nella stessa colonna (riga Originale con una vera
' Data leggibile, riga Modificata con il testo letterale "30-04-2026" -
' segnalato dall'utente: "la columna documen date tiene dos formatos
' diferentes"). Causa: "Base TP" ora porta "Document date" come TESTO
' in formato "dd-mm-yyyy" (es. "30-04-2026"), non piu' un numero seriale
' senza formato (vedi fix 12) - probabilmente cambiato un aggiornamento
' della query Power Query a monte. Il ciclo che copia le 9 colonne da
' Base TP a "Base Nuovi"/"Base Modifiche" (in Analizza) copiava il
' valore grezzo cosi' com'era, quindi la cella risultava TESTO (non una
' vera Data), e il formato numerico della colonna (gia' impostato come
' data) non aveva alcun effetto su un testo - da qui l'aspetto "diverso"
' rispetto alla riga Originale (quella, costruita da Base Consolidata,
' e' gia' una vera Data - vedi fix 17). Aggiunta la funzione
' DataVisualizzata (converte Data/numero seriale/testo ISO/testo
' "dd-mm-yyyy" in una vera Data di Excel, lasciando invariato qualunque
' altro formato non riconosciuto) e applicata SOLO alla colonna
' "Document date" (indice 2) quando si copiano le righe in "Base Nuovi"
' e "Base Modifiche" - le altre 8 colonne restano invariate. Riusata
' anche dentro NormalizzaDataConfronto (ramo testo), cosi' anche il
' confronto riconosce il nuovo formato "dd-mm-yyyy" invece di assumere
' sempre l'ordine ISO "yyyy-mm-dd".
'
' 15/12/2026 (14): stesso problema del fix (13), ma su "Total (excl.
' VAT)" e "Contact VAT number" - segnalato dall'utente subito dopo (13):
' "veo Total (excl. VAT) tiene dos formatos diferentes y mira Contact
' VAT number". Causa identica: il ciclo di copia in "Base Nuovi"/"Base
' Modifiche" scriveva il valore GREZZO di ciascun lato, senza nessuna
' normalizzazione per la VISUALIZZAZIONE (il confronto di Analizza,
' invece, normalizza gia' entrambi internamente per decidere SE sono
' uguali - vedi NumeroSicuro/NormalizzaPartitaIva sopra - ma quella
' normalizzazione non veniva mai scritta in cella). Risultato: "Total
' (excl. VAT)" mostrava un vero Numero nella riga Originale (da Base
' Consolidata, es. 1226) e un TESTO con la virgola nella riga Modificata
' (da Base TP, es. "1226,00"); "Contact VAT number" mostrava un Numero
' senza prefisso nazione nella riga Originale (da Mappature/Base
' Consolidata, es. 358755213) e un Testo con prefisso nella riga
' Modificata (da Base TP, es. "GB358755213"). Fix: applicata la stessa
' normalizzazione gia' usata per il confronto anche alla SCRITTURA in
' cella - "Total (excl. VAT)" (colonna 4) si scrive sempre come vero
' Numero (NumeroSicuro), "Contact VAT number" (colonna 7) si scrive
' sempre come Testo (Trim$(CStr(...))) su ENTRAMBI i lati, cosi' almeno
' il TIPO e' coerente; il prefisso nazione del VAT puo' ancora differire
' tra Originale/Modificata (dato legittimamente diverso, non un bug di
' formato) ma non appare piu' come "numero contro testo".
'
' 16/12/2026: "Base TP" passa da 9 a 11 colonne dati - si aggiungono
' "Contact country" (posizione 7) e "Sales type" (posizione 9), gia'
' risolte a monte dalla query Power Query dell'utente (logica
' sub_contact_id/customer_id di TravelSpirit: venta per agenzia -> dati
' dell'agenzia; venta diretta -> dati del passeggero - risolta FUORI da
' questo modulo, qui si riceve solo il risultato finale). N_DATA_COLS
' passa da 9 a 11 (tutti gli offset fissi derivati si ricalcolano da
' soli). La classificazione Azienda/Persona NON dipende piu' dal Contact
' VAT number vuoto/valorizzato: dipende ESCLUSIVAMENTE dalla nuova
' colonna "Sales type" ("agencia" -> Azienda, "directa" -> Persona) - vedi
' AggiornaNuoveAziende (con un fallback sulla vecchia regola del VAT solo
' se "Sales type" manca o non e' riconosciuto, segnalato in "Stato").
' L'indice della colonna "Contact VAT number" nel confronto/copia di
' Analizza si sposta da i=7 a i=8 (nuovo ordine: 1 Document id, 2 Document
' date, 3 Document currency, 4 Total, 5 Contact id, 6 Contact name,
' 7 Contact country, 8 Contact VAT number, 9 Sales type, 10 Trip name,
' 11 Booking Nr.). "Contact country"/"Sales type" non esistono lato
' Infinity, quindi il confronto di Analizza li salta quando ricostruisce
' "Base Consolidata" da Infinity (altrimenti ogni riga risulterebbe
' sempre "modificata" per quei 2 campi). "Contact country" si raccoglie
' anche per le righe nuove e si scrive in "Nuove aziende e persone"
' (colonna 18, nuova) per uso futuro.
'
' 16/12/2026 (pomeriggio) - RISOLTO il PENDENTE sopra: regola definita con
' l'utente per indirizzo/CAP/provincia di sede della nuova
' azienda/persona (OFADDRESS/OFCAP/OFPROV, costruiti in
' Modulo3_NuoveAziende.bas/CalcolaSedePrimaria, chiamata da
' XmlAddAzienda/XmlAddPersona), basata su "Contact country":
'   - 2 nuove colonne di Base TP: "Address" (HEADER_ADDRESS) e "CAP"
'     (HEADER_CAP), valorizzate dalla query Power Query dell'utente SOLO
'     per i clienti italiani (vedi sotto) - non fanno parte delle 11
'     colonne dati "ufficiali" (N_DATA_COLS), sono lette a parte da
'     AggiornaNuoveAziende con TrovaCol, come gia' per Contact country/
'     Sales type.
'   - AggiornaNuoveAziende le precompila in "Nuove aziende e persone":
'     "Address" nella colonna 8 (storicamente "Localita'", RIUSATA come
'     "Direccion" - testo libero, non piu' nome di una citta') e "CAP"
'     nella nuova colonna 19, entrambe editabili dall'utente prima di
'     "Caricare".
'   - Se "Contact country" = "IT": OFADDRESS = "Direccion" (puo' restare
'     vuoto, l'utente lo completa a mano); OFCAP = "CAP" (puo' restare
'     vuoto); OFPROV non si invia (nessun dato di provincia strutturato
'     ancora - PENDENTE per una fase futura).
'   - Se "Contact country" <> "IT" (estero): OFADDRESS = "Direccion" se
'     presente, altrimenti il letterale fisso "Street X"; OFCAP = SEMPRE
'     "00000" (si ignora il contenuto della colonna "CAP"); OFPROV =
'     SEMPRE "EE".
' Vedi la nota completa e le costanti in testa a Modulo3_NuoveAziende.bas.
'
' 16/12/2026 (sera) - REGOLA DI BUSINESS (amministrazione): i documenti
' ora si creano direttamente in stato "Confermato" invece di
' "Provvisorio" - vedi CFG_FLPROV_TEST sotto per il dettaglio completo.
'
' 16/12/2026 (notte) - BUG CRITICO RISOLTO: lettura "a blocco fisso" di
' Base TP. Analizza leggeva le colonne dati 1..N_DATA_COLS come se
' fossero sempre le prime 11 colonne CONSECUTIVE di Base TP, nell'ordine
' fisso Document id..Booking Nr. Confermato in test il 16/12/2026 (sera)
' che questo NON e' vero: nel workbook TEST reale, la query Power Query
' dell'utente ha le colonne "Address"/"CAP" fisicamente posizionate TRA
' "Contact VAT number" e "Sales type" (non in coda, come nelle colonne
' extra TrovaCol), spostando "Sales type"/"Trip name"/"Booking Nr." di 2
' posizioni fisiche a destra rispetto a quanto assunto dal codice. La
' lettura posizionale (arrTP(r, i) con i=1..11) leggeva percio' i dati
' di "Address"/"CAP"/"Sale type" al posto di "Sales type"/"Trip
' name"/"Booking Nr.", corrompendo "Base Nuovi"/"Base Modifiche" (es.
' codice paese finito sotto l'header "Contact VAT number", "Sales type"
' finito in una colonna senza intestazione). Analizza ora mappa ciascuna
' delle 11 colonne dati al suo NOME di intestazione (TrovaCol), non alla
' sua posizione fisica - vedi MappaColonneDatiTP/LeggiArr sotto: funziona
' indipendentemente da dove l'utente posiziona le colonne in Base TP,
' purche' l'intestazione abbia il nome esatto atteso.
' =====================================================================

Private Const KEY_HEADER_1 As String = "Document id"
Private Const KEY_HEADER_2 As String = "Contact id"
Private Const KEY_HEADER_CLIENTE As String = "Contact id"
Private Const HEADER_CONTACT_VAT As String = "Contact VAT number"

' 16/12/2026: nuove colonne di Base TP. HEADER_CONTACT_COUNTRY ancora non
' usata per nessuna logica (solo raccolta/salvataggio) - vedi PENDENTE in
' testa al modulo. HEADER_SALES_TYPE sostituisce il VAT vuoto/valorizzato
' come criterio di classificazione Azienda/Persona (vedi AggiornaNuoveAziende).
Private Const HEADER_CONTACT_COUNTRY As String = "Contact country"
Private Const HEADER_SALES_TYPE As String = "Sales type"

' 16/12/2026: nuove colonne di Base TP per l'indirizzo di sede dei nuovi
' clienti (vedi nota sopra e Modulo3_NuoveAziende.bas/CalcolaSedePrimaria).
' Valorizzate dalla query Power Query dell'utente solo per i clienti
' italiani; per l'estero AggiornaNuoveAziende le legge comunque (possono
' restare vuote), la regola per paese decide cosa inviare a Infinity.
Private Const HEADER_ADDRESS As String = "Address"
Private Const HEADER_CAP As String = "CAP"
Private Const SALES_TYPE_AGENCIA As String = "agencia"
Private Const SALES_TYPE_DIRECTA As String = "directa"
Private Const CODICE_PAESE_ITALIA_NA As String = "IT"   ' stesso valore di CODICE_PAESE_ITALIA in Modulo3_NuoveAziende.bas (costanti Private separate, stesso modulo logico)

' Prefisso del codice esterno TravelSpirit -> Infinity, usato per
' COCOMPANYID_K/ANCODICE_K/ANCOMPANYID in Modulo3_NuoveAziende.bas e, dal
' 14/12/2026, anche per MVCODCON nei documenti (vedi nota in testa al
' modulo e XmlAddDocumento) - tenere allineato ai due moduli se cambia.
Private Const PREFISSO_CODICE_ESTERNO As String = "TP"

' 18/12/2026 - Zucchetti ha modificato Add_/Update_ZSYS_DOCUMENTI per
' accettare il codice CLIENTE INTERNO di Infinity in MVCODCON (risposta
' Andrea Gaggelli, 18/12 09:06, in risposta alla nostra proposta del
' 16/12 17:08 - vedi hallazgo #29/#31 in docs/knowledge-base). Confermato
' con test su entrambi i casi (cliente con/senza alias nel registro di
' federazione): il codice esterno "TP<id>" ora da' invece errore 450
' "Intestatario inesistente o obsoleto". Formato richiesto: codice
' numerico di "Mappature" (ANCODICE, senza padding), riempito con zeri
' iniziali fino a LEN_CODICE_INTERNO_MVCODCON caratteri totali.
Private Const LEN_CODICE_INTERNO_MVCODCON As Long = 15

' Classificazione Azienda/Persona (AGGIORNATA 16/12/2026): si basa sulla
' colonna "Sales type" di Base TP ("agencia" -> Azienda, "directa" ->
' Persona), NON PIU' sul Contact VAT number vuoto/valorizzato (regola
' sostituita su richiesta esplicita dell'utente - vedi AggiornaNuoveAziende).
' Tabella comune ba_contact lato Infinity, distinta dal campo COFORGIU.
Private Const HEADER_TIPO_ANAGRAFICA As String = "Tipo"
Private Const TIPO_AZIENDA As String = "Azienda"
Private Const TIPO_PERSONA As String = "Persona"

Private Const NOME_FOGLIO_NUOVE_AZIENDE As String = "Nuove aziende e persone"
Private Const FORMA_GIURIDICA_DEFAULT As String = "ALT"           ' Azienda
Private Const FORMA_GIURIDICA_DEFAULT_PERSONA As String = "PER"   ' Persona

' --- Default per i campi "tecnici" di ZSYS_AZIENDE/ZSYS_PERSONE/
'     ZSYS_RAPPORTI, usati per precompilare le nuove righe di "Nuove
'     aziende e persone" (modificabili dall'utente prima di "Caricare"). ---
Private Const LOCALITA_DEFAULT_NA As String = "N/D"
Private Const TIPO_RAPPORTO_DEFAULT_NA As String = "C"         ' C=Cliente, F=Fornitore
Private Const MASTRO_CONTABILE_DEFAULT_NA As String = "0103020103"   ' "AGENZIE DI VIAGGIO"
Private Const CATEGORIA_CONTABILE_DEFAULT_NA As String = "DV"        ' "Pratiche 74ter DV"

' Colonne dati di Base TP (fisse): deve corrispondere al numero di
' colonne esposte dalla query Power Query di "Base TP".
' 16/12/2026: 9 -> 11 colonne - aggiunte "Contact country" (posizione 7)
' e "Sales type" (posizione 9), gia' risolte dalla query Power Query
' dell'utente (venta agenzia/diretta). Nuovo ordine: 1 Document id,
' 2 Document date, 3 Document currency, 4 Total (excl. VAT), 5 Contact
' id, 6 Contact name, 7 Contact country, 8 Contact VAT number,
' 9 Sales type, 10 Trip name, 11 Booking Nr.
Private Const N_DATA_COLS As Long = 11

' Colore di sfondo per la banda alternata in "Base Modifiche" (ogni
' blocco di 2 righe Originale+Modificata di uno stesso documento), vedi
' nota 15/12/2026 (10) in Analizza.
Private Const COLORE_BANDA_MODIFICHE As Long = 15921906   ' RGB(242,242,242) grigio chiaro

' Offset colonne di controllo nelle varie basi:
'   Base TP (Foglio4)         : colonna dati i -> colonna i
'   Base Nuovi (Foglio2)      : colonna dati i -> colonna i + 1  (Caricare?)
'   Base Modifiche (Foglio3)  : colonna dati i -> colonna i + 2  (Caricare modifica?/Versione)
'   Base Consolidata (Foglio5): colonna dati i -> colonna i + 1  (Chiave)
Private Const OFFSET_NUOVI As Long = 1
Private Const OFFSET_MODIFICHE As Long = 2
Private Const OFFSET_CONSOLIDATA As Long = 1

' Codice IVA a livello di DOCUMENTO: decima colonna dati, dopo le 9 che
' vengono da Base TP (aggiunta a mano nell'Excel, letta/scritta sempre
' per posizione fissa, mai per header - non viene da Base TP).
Private Const COL_CODICE_IVA_NUOVI As Long = N_DATA_COLS + OFFSET_NUOVI + 1
Private Const COL_CODICE_IVA_MODIFICHE As Long = N_DATA_COLS + OFFSET_MODIFICHE + 1
Private Const COL_CODICE_IVA_CONSOLIDATA As Long = N_DATA_COLS + OFFSET_CONSOLIDATA + 1

' "Base Consolidata" porta anche TUTTI i campi grezzi ricevuti da
' Infinity per ogni documento (stesso ordine/numero di
' CampiTabularDocumenti in Modulo6_LecturaDocumenti.bas), dopo le colonne
' 1-11 usate da Analizza/Carica - solo a scopo di consultazione.
Private Const N_CAMPI_DOCUMENTI_INFINITY As Long = 25
Private Const COL_PRIMO_CAMPO_INFINITY As Long = COL_CODICE_IVA_CONSOLIDATA + 1
Private Const COL_ULTIMO_CAMPO_INFINITY As Long = COL_CODICE_IVA_CONSOLIDATA + N_CAMPI_DOCUMENTI_INFINITY

' Default per precompilare Codice IVA/Conto/Codice Pagamento su una riga
' nuova di "Nuove aziende e persone" o sul Codice IVA di un documento di
' un cliente ancora non mappato.
Private Const CODICE_IVA_DEFAULT_AZIENDA_NON_MAPPATA As String = "74"
Private Const CONTO_RICAVO_DEFAULT_MAPPATURA As String = "20252"
Private Const CODICE_PAGAMENTO_DEFAULT_MAPPATURA As String = "BON"

' --- Parametri fissi di generazione XML ZSYS_DOCUMENTI ---
Private Const CFG_MVALFDOC As String = "DV"
Private Const CFG_MVCLADOC As String = "DI"
Private Const CFG_MVFLVEAC As String = "V"
Private Const CFG_MVTIPDOC As String = "PREF7"
Private Const CFG_MVTIPSOG As String = "CLI"
Private Const CFG_MVTIPCON As String = "C"
Private Const CFG_MVCODICE As String = "SERVIZI 74TER"   ' Codice articolo/servizio fisso
' 16/12/2026 (sera) - REGOLA DI BUSINESS richiesta esplicitamente
' dall'equipe di amministrazione: i documenti devono essere creati
' direttamente in stato "Confermato" (MVFLPROV="N"), non piu'
' "Provvisorio" (MVFLPROV="S", il default precedente). Vedi
' ZSYS_DOCUMENTI.xsd/tracciato: S=PROVVISORIO, N=CONFERMATO. Nota
' storica: il 13/11/2026 si era gia' provato MVFLPROV="N" per tentare di
' risolvere un problema di riconciliazione incassi (vedi "para pedir a
' administracion.md", punto 4 - CHIUSO) e non risolveva quel problema
' puntuale, motivo per cui si era lasciato "S" - questo non cambia che
' ora, su richiesta esplicita e diretta di amministrazione, lo stato
' desiderato per i documenti generati da questo strumento sia
' "Confermato" come comportamento normale (non come test).
Private Const CFG_FLPROV_TEST As String = "N"            ' "N"=Confermato (regola di business di amministrazione, 16/12/2026); "S"=Provvisorio era il valore precedente

' Lunghezza massima consentita dallo XSD per MVDESART (tipo "ZCPchar40").
Private Const MAX_LEN_MVDESART As Long = 40

' Sottocartella FISSA dentro la cartella OneDrive dell'utente, dove
' "Carica" salva gli XML generati. Ricostruita a runtime con
' Environ$("USERPROFILE") cosi' funziona su qualunque PC che sincronizzi
' la stessa libreria SharePoint.
Private Const CFG_SOTTOCARTELLA_OUTPUT As String = "OneDrive - S-Cape Partners\S-Cape Partners Italy-ITA_Administration - Documenti\01 - XML\"

' Se un cliente non e' mappato completamente (Codice Cliente/Conto/Codice
' Pagamento), il documento resta "saltato" in Carica finche' non si
' completa la mappatura in Infinity.
Private Const PLACEHOLDER_MAPPATURA As String = "DA_MAPPARE"

' Cache di TrovaCol: evita di riscandire le intestazioni ogni volta che si
' cerca lo stesso header sullo stesso foglio. Si azzera a inizio di ogni macro.
Private gTrovaColCache As Object

Private Sub ResetCacheColonne()
    Set gTrovaColCache = CreateObject("Scripting.Dictionary")
End Sub

Private Function TrovaCol(ws As Worksheet, headerName As String) As Long
    If gTrovaColCache Is Nothing Then Set gTrovaColCache = CreateObject("Scripting.Dictionary")
    Dim chiaveCache As String
    chiaveCache = ws.Name & "||" & headerName
    If gTrovaColCache.Exists(chiaveCache) Then
        TrovaCol = gTrovaColCache(chiaveCache)
        Exit Function
    End If

    Dim lastCol As Long, c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If Trim$(CStr(ws.Cells(1, c).Value)) = headerName Then
            gTrovaColCache.Add chiaveCache, c
            TrovaCol = c
            Exit Function
        End If
    Next c
    gTrovaColCache.Add chiaveCache, 0
    TrovaCol = 0
End Function

Private Function UltimaRiga(ws As Worksheet, Optional col As Long = 1) As Long
    UltimaRiga = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Private Sub ModoVeloce(attivo As Boolean)
    Application.ScreenUpdating = Not attivo
    If attivo Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    Else
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.Calculation = xlCalculationAutomatic
        Application.StatusBar = False
    End If
End Sub

' =======================================================================
' 1) AGGIORNA
' =======================================================================
Sub Aggiorna()
    ResetCacheColonne

    Dim ok As Boolean
    ok = False

    On Error Resume Next
    Dim lo As ListObject
    Set lo = Foglio4.ListObjects(1)
    If Not lo Is Nothing Then
        lo.QueryTable.BackgroundQuery = False
        ok = lo.QueryTable.Refresh(False)
    End If
    On Error GoTo 0

    If Not ok Then
        On Error Resume Next
        ThisWorkbook.RefreshAll
        DoEvents
        On Error GoTo 0
        MsgBox "Non sono riuscito a confermare l'aggiornamento tramite la connessione di 'Base TP'." & vbCrLf & _
               "Ho comunque lanciato un aggiornamento generale delle connessioni." & vbCrLf & _
               "Verifica manualmente il contenuto di 'Base TP' prima di continuare.", vbExclamation
    End If

    Dim righeMappatura As Long
    righeMappatura = AggiornaMappatureDaInfinity()

    Dim righeConsolidata As Long
    righeConsolidata = RicostruisciBaseConsolidataDaInfinity(righeMappatura)

    SvuotaTabella Foglio2
    SvuotaTabella Foglio3

    Dim nRigheTP As Long
    nRigheTP = UltimaRiga(Foglio4) - 1
    If nRigheTP < 0 Then nRigheTP = 0

    Foglio1.Range("B19").Value = Format(Now, "dd/mm/yyyy hh:mm")
    Foglio1.Range("E19").Value = "-"
    Foglio1.Range("H19").Value = "-"
    Foglio1.Range("K19").Value = "-"

    Dim msgMappatura As String
    If righeMappatura >= 0 Then
        msgMappatura = vbCrLf & "Aziende/persone (Mappature): " & righeMappatura & " righe."
    Else
        msgMappatura = vbCrLf & "ATTENZIONE: non sono riuscito ad aggiornare 'Mappature' da Infinity (dettaglio nel foglio 'Log', " & _
                       "Tipo = 'Log Aggiornamento Anagrafiche')."
    End If

    Dim msgConsolidata As String
    If righeConsolidata >= 0 Then
        msgConsolidata = vbCrLf & "Documenti (Base Consolidata): " & righeConsolidata & " righe."
    ElseIf righeConsolidata = -1 And righeMappatura < 0 Then
        msgConsolidata = vbCrLf & "ATTENZIONE: non sono riuscito a ricostruire 'Base Consolidata' (dipende da 'Mappature' sopra, che non si e' aggiornata)."
    Else
        msgConsolidata = vbCrLf & "ATTENZIONE: non sono riuscito a ricostruire 'Base Consolidata' (dettaglio nel foglio 'Log', Tipo = 'Log Lettura Documenti')."
    End If

    ' 15/12/2026: messaggio semplificato su richiesta dell'utente - solo
    ' i 3 totali (Base TP/TravelSpirit, Mappature/aziende-persone, Base
    ' Consolidata/documenti), senza i dettagli tecnici precedenti.
    MsgBox "Aggiornamento completato." & vbCrLf & _
           "TravelSpirit (Base TP): " & nRigheTP & " righe." & _
           msgMappatura & msgConsolidata, vbInformation

    ' 15/12/2026: flusso visivo "pokayoke" (Modulo7_FlussoVisivo.bas) -
    ' dopo "Aggiorna", il prossimo passo e' "Analizza".
    ImpostaPassoFlusso 2
End Sub

Private Sub SvuotaTabella(ws As Worksheet)
    Dim lastRow As Long, lastCol As Long
    lastRow = UltimaRiga(ws)
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow > 1 Then
        ' .ClearContents (non .Clear): preserva formati/validazione dati
        ' impostati a mano dall'utente (es. elenco a discesa Codice IVA).
        With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol))
            .ClearContents
            .Interior.ColorIndex = xlNone
        End With
    End If
End Sub

' =======================================================================
' 2) ANALIZZA
'    Confronta Base TP con Base Consolidata (chiave Document id+Contact
'    id); non trovato -> Base Nuovi; trovato con differenze -> Base
'    Modifiche (riga Originale + Modificata, celle cambiate in arancione).
'    Legge/scrive con array in memoria (non cella per cella) per
'    performance su migliaia di righe.
' =======================================================================
Sub Analizza()
    ResetCacheColonne

    Dim colKey1_TP As Long, colKey2_TP As Long
    colKey1_TP = TrovaCol(Foglio4, KEY_HEADER_1)
    colKey2_TP = TrovaCol(Foglio4, KEY_HEADER_2)
    If colKey1_TP = 0 Or colKey2_TP = 0 Then
        MsgBox "Non trovo le colonne chiave ('" & KEY_HEADER_1 & "' / '" & KEY_HEADER_2 & "') in Base TP." & vbCrLf & _
               "Controlla che l'intestazione non sia stata modificata.", vbCritical
        Exit Sub
    End If

    Dim colVat_TP As Long
    colVat_TP = TrovaCol(Foglio4, HEADER_CONTACT_VAT)

    Dim lastRowTP As Long
    lastRowTP = UltimaRiga(Foglio4)
    If lastRowTP < 2 Then
        MsgBox "Base TP e' vuota. Esegui prima 'Aggiorna'.", vbExclamation
        Exit Sub
    End If

    SvuotaTabella Foglio2
    SvuotaTabella Foglio3

    Dim wsNuoveAzClear As Worksheet
    On Error Resume Next
    Set wsNuoveAzClear = ThisWorkbook.Worksheets(NOME_FOGLIO_NUOVE_AZIENDE)
    On Error GoTo 0
    If Not wsNuoveAzClear Is Nothing Then SvuotaTabella wsNuoveAzClear

    On Error GoTo Pulizia
    ModoVeloce True
    Application.StatusBar = "Analisi in corso..."

    ' 16/12/2026 (notte): lettura dell'INTERA larghezza usata di Base TP
    ' (non solo le prime N_DATA_COLS colonne), e mappa per NOME di ognuna
    ' delle 11 colonne dati alla sua posizione FISICA reale (colMapDati) -
    ' vedi nota "BUG CRITICO RISOLTO" in testa al modulo. Cosi' l'ordine
    ' fisico delle colonne in Base TP non conta piu'.
    Dim lastColTP As Long
    lastColTP = Foglio4.Cells(1, Foglio4.Columns.Count).End(xlToLeft).Column
    If lastColTP < N_DATA_COLS Then lastColTP = N_DATA_COLS

    Dim arrTP As Variant
    arrTP = Foglio4.Range(Foglio4.Cells(2, 1), Foglio4.Cells(lastRowTP, lastColTP)).Value
    Dim nRigheTP As Long
    nRigheTP = UBound(arrTP, 1)

    Dim colMapDati As Variant
    colMapDati = MappaColonneDatiTP(Foglio4)

    ' 16/12/2026 (notte): avvisa SUBITO se qualche intestazione di Base TP
    ' non corrisponde esattamente al nome atteso (es. refuso "Adress"
    ' invece di "Address", o "Sale type" invece di "Sales type") - meglio
    ' un avviso chiaro che un "Base Nuovi"/"Base Modifiche" con celle
    ' vuote silenziose per quella colonna. Non blocca l'esecuzione: il
    ' resto del foglio si popola comunque, solo quella colonna specifica
    ' resta vuota finche' l'intestazione non viene corretta.
    Dim mancantiTP As String
    Dim iChk As Long
    For iChk = 1 To N_DATA_COLS
        If colMapDati(iChk) = 0 Then mancantiTP = mancantiTP & "- " & NomeColonnaDatiTP(iChk) & vbCrLf
    Next iChk
    If Len(mancantiTP) > 0 Then
        MsgBox "ATTENZIONE: in 'Base TP' non ho trovato queste intestazioni con il nome ESATTO atteso " & _
               "(maiuscole/minuscole incluse); le relative colonne resteranno vuote in 'Base Nuovi'/'Base Modifiche':" & vbCrLf & vbCrLf & _
               mancantiTP & vbCrLf & _
               "Controlla l'intestazione di 'Base TP' (nella query Power Query) e correggi il nome esatto.", vbExclamation
    End If

    Dim lastRowCo As Long
    lastRowCo = UltimaRiga(Foglio5)
    Dim arrCo As Variant
    Dim diz As Object
    Set diz = CreateObject("Scripting.Dictionary")
    Dim r As Long, chiave As String

    If lastRowCo >= 2 Then
        arrCo = Foglio5.Range(Foglio5.Cells(2, 1), Foglio5.Cells(lastRowCo, COL_CODICE_IVA_CONSOLIDATA)).Value
        For r = 1 To UBound(arrCo, 1)
            chiave = Trim$(CStr(arrCo(r, 1)))
            If Len(chiave) > 1 And Not diz.Exists(chiave) Then diz.Add chiave, r
        Next r
    End If

    Dim dizPerVat As Object, dizPerNota As Object
    CaricaMappature dizPerVat, dizPerNota

    Dim i As Long, rCo As Long
    Dim nNuovi As Long, nMod As Long
    Dim idxNuovi() As Long
    ReDim idxNuovi(1 To nRigheTP)
    Dim idxModTP() As Long, idxModCo() As Long
    ReDim idxModTP(1 To nRigheTP)
    ReDim idxModCo(1 To nRigheTP)
    Dim diffColsPerMod() As Object
    ReDim diffColsPerMod(1 To nRigheTP)

    For r = 1 To nRigheTP
        chiave = ChiaveDi(arrTP(r, colKey1_TP), arrTP(r, colKey2_TP))
        If Len(chiave) > 1 Then
            If Not diz.Exists(chiave) Then
                nNuovi = nNuovi + 1
                idxNuovi(nNuovi) = r
            Else
                rCo = diz(chiave)
                Dim diffCols As Object
                Set diffCols = CreateObject("Scripting.Dictionary")
                For i = 1 To N_DATA_COLS
                    Dim valCo As String, valTP As String
                    If i = 2 Then   ' "Document date": confronto normalizzato, vedi nota 15/12/2026 (8c)
                        valCo = NormalizzaDataConfronto(arrCo(rCo, i + 1))
                        valTP = NormalizzaDataConfronto(LeggiArr(arrTP, r, colMapDati(i)))
                    ElseIf i = 6 Then   ' "Contact name": confronto insensibile all'ordine Nome/Cognome, vedi nota 15/12/2026 (8d)
                        valCo = NormalizzaNomeConfronto(CStr(arrCo(rCo, i + 1)))
                        valTP = NormalizzaNomeConfronto(CStr(LeggiArr(arrTP, r, colMapDati(i))))
                    ElseIf i = 8 Then   ' "Contact VAT number" (indice spostato 7->8 il 16/12/2026, vedi nota in testa al modulo): confronto senza prefisso di nazione, vedi nota 15/12/2026 (8d)
                        valCo = LCase$(NormalizzaPartitaIva(CStr(arrCo(rCo, i + 1))))
                        valTP = LCase$(NormalizzaPartitaIva(CStr(LeggiArr(arrTP, r, colMapDati(i)))))
                    ElseIf i = 4 Then   ' "Total (excl. VAT)": confronto numerico, vedi nota 15/12/2026 (8e)
                        valCo = ImportoXml(NumeroSicuro(arrCo(rCo, i + 1)))
                        valTP = ImportoXml(NumeroSicuro(LeggiArr(arrTP, r, colMapDati(i))))
                    ElseIf i = 7 Or i = 9 Then
                        ' "Contact country" (7) / "Sales type" (9) - NUOVE il
                        ' 16/12/2026: "Base Consolidata" (ricostruita da
                        ' Infinity) non porta questi due dati (non esistono
                        ' lato Infinity, solo lato TravelSpirit), quindi si
                        ' salta il confronto per non segnalare ogni riga come
                        ' "modificata" per un campo che il lato Infinity non
                        ' puo' mai avere valorizzato.
                        valCo = "": valTP = ""
                    Else
                        valCo = Trim$(CStr(arrCo(rCo, i + 1)))
                        valTP = Trim$(CStr(LeggiArr(arrTP, r, colMapDati(i))))
                    End If
                    If valCo <> valTP Then
                        diffCols.Add i, True
                    End If
                Next i
                If diffCols.Count > 0 Then
                    nMod = nMod + 1
                    idxModTP(nMod) = r
                    idxModCo(nMod) = rCo
                    Set diffColsPerMod(nMod) = diffCols
                End If
            End If
        End If
    Next r

    If nNuovi > 0 Then
        Dim arrOutNuovi() As Variant
        ReDim arrOutNuovi(1 To nNuovi, 1 To COL_CODICE_IVA_NUOVI)
        For r = 1 To nNuovi
            arrOutNuovi(r, 1) = "Caricare"
            For i = 1 To N_DATA_COLS
                If i = 2 Then   ' "Document date": converte in vera Data, vedi nota 15/12/2026 (13)
                    arrOutNuovi(r, i + OFFSET_NUOVI) = DataVisualizzata(LeggiArr(arrTP, idxNuovi(r), colMapDati(i)))
                ElseIf i = 4 Then   ' "Total (excl. VAT)": vero Numero, vedi nota 15/12/2026 (14)
                    arrOutNuovi(r, i + OFFSET_NUOVI) = NumeroSicuro(LeggiArr(arrTP, idxNuovi(r), colMapDati(i)))
                ElseIf i = 8 Then   ' "Contact VAT number" (indice 7->8 il 16/12/2026): sempre Testo, vedi nota 15/12/2026 (14)
                    arrOutNuovi(r, i + OFFSET_NUOVI) = Trim$(CStr(LeggiArr(arrTP, idxNuovi(r), colMapDati(i))))
                Else
                    arrOutNuovi(r, i + OFFSET_NUOVI) = LeggiArr(arrTP, idxNuovi(r), colMapDati(i))
                End If
            Next i

            Dim vatRiga As String
            Dim infoRiga As Variant, trovataRiga As Boolean
            If colVat_TP > 0 Then vatRiga = Trim$(CStr(arrTP(idxNuovi(r), colVat_TP))) Else vatRiga = ""
            trovataRiga = TrovaMappatura(vatRiga, dizPerVat, infoRiga, dizPerNota, CStr(LeggiArr(arrTP, idxNuovi(r), colKey2_TP)))
            If trovataRiga Then
                arrOutNuovi(r, COL_CODICE_IVA_NUOVI) = infoRiga(1)
            Else
                arrOutNuovi(r, COL_CODICE_IVA_NUOVI) = CODICE_IVA_DEFAULT_AZIENDA_NON_MAPPATA
            End If
        Next r
        Foglio2.Range(Foglio2.Cells(2, 1), Foglio2.Cells(1 + nNuovi, COL_CODICE_IVA_NUOVI)).Value = arrOutNuovi
    End If

    If nMod > 0 Then
        Dim arrOutMod() As Variant
        ReDim arrOutMod(1 To nMod * 2, 1 To COL_CODICE_IVA_MODIFICHE)
        For r = 1 To nMod
            arrOutMod(r * 2 - 1, 1) = ""
            arrOutMod(r * 2 - 1, 2) = "Originale"
            arrOutMod(r * 2, 1) = "Si"
            arrOutMod(r * 2, 2) = "Modificata"
            For i = 1 To N_DATA_COLS
                If i = 2 Then   ' "Document date": converte in vera Data, vedi nota 15/12/2026 (13)
                    arrOutMod(r * 2 - 1, i + OFFSET_MODIFICHE) = DataVisualizzata(arrCo(idxModCo(r), i + 1))
                    arrOutMod(r * 2, i + OFFSET_MODIFICHE) = DataVisualizzata(LeggiArr(arrTP, idxModTP(r), colMapDati(i)))
                ElseIf i = 4 Then   ' "Total (excl. VAT)": vero Numero, vedi nota 15/12/2026 (14)
                    arrOutMod(r * 2 - 1, i + OFFSET_MODIFICHE) = NumeroSicuro(arrCo(idxModCo(r), i + 1))
                    arrOutMod(r * 2, i + OFFSET_MODIFICHE) = NumeroSicuro(LeggiArr(arrTP, idxModTP(r), colMapDati(i)))
                ElseIf i = 8 Then   ' "Contact VAT number" (indice 7->8 il 16/12/2026): sempre Testo, vedi nota 15/12/2026 (14)
                    arrOutMod(r * 2 - 1, i + OFFSET_MODIFICHE) = Trim$(CStr(arrCo(idxModCo(r), i + 1)))
                    arrOutMod(r * 2, i + OFFSET_MODIFICHE) = Trim$(CStr(LeggiArr(arrTP, idxModTP(r), colMapDati(i))))
                Else
                    arrOutMod(r * 2 - 1, i + OFFSET_MODIFICHE) = arrCo(idxModCo(r), i + 1)
                    arrOutMod(r * 2, i + OFFSET_MODIFICHE) = LeggiArr(arrTP, idxModTP(r), colMapDati(i))
                End If
            Next i

            Dim codIvaStorico As Variant
            codIvaStorico = arrCo(idxModCo(r), N_DATA_COLS + 2)
            arrOutMod(r * 2 - 1, COL_CODICE_IVA_MODIFICHE) = codIvaStorico
            arrOutMod(r * 2, COL_CODICE_IVA_MODIFICHE) = codIvaStorico
        Next r
        Foglio3.Range(Foglio3.Cells(2, 1), Foglio3.Cells(1 + nMod * 2, COL_CODICE_IVA_MODIFICHE)).Value = arrOutMod

        ' 15/12/2026 (10): colore di sfondo alternato per blocco di 2 righe
        ' (Originale+Modificata di uno stesso documento), cosi' si distingue
        ' a colpo d'occhio un documento dal successivo - vedi
        ' COLORE_BANDA_MODIFICHE. Il naranja dei campi cambiati si applica
        ' SOPRA (sulle sole celle in diffCols), quindi resta visibile anche
        ' sulle righe con la banda colorata.
        For r = 1 To nMod
            Dim rigaOriginale As Long, rigaModificata As Long
            rigaOriginale = r * 2
            rigaModificata = r * 2 + 1

            If r Mod 2 = 1 Then
                Foglio3.Range(Foglio3.Cells(rigaOriginale, 1), Foglio3.Cells(rigaModificata, COL_CODICE_IVA_MODIFICHE)).Interior.Color = COLORE_BANDA_MODIFICHE
            Else
                Foglio3.Range(Foglio3.Cells(rigaOriginale, 1), Foglio3.Cells(rigaModificata, COL_CODICE_IVA_MODIFICHE)).Interior.ColorIndex = xlNone
            End If

            Dim ci As Variant
            For Each ci In diffColsPerMod(r).Keys
                Foglio3.Cells(rigaModificata, CLng(ci) + OFFSET_MODIFICHE).Interior.Color = RGB(255, 196, 120)
            Next ci
        Next r
    End If

    Dim nNuoveAziende As Long
    nNuoveAziende = AggiornaNuoveAziende(arrTP, nRigheTP)

    ModoVeloce False

    Foglio1.Range("E19").Value = Format(Now, "dd/mm/yyyy hh:mm")
    Foglio1.Range("H19").Value = nNuovi & " nuovi / " & nMod & " modifiche"
    Foglio1.Range("K19").Value = "-"

    ' 15/12/2026: messaggio semplificato su richiesta dell'utente - solo
    ' i 3 totali, senza i dettagli/istruzioni precedenti.
    MsgBox "Analisi completata:" & vbCrLf & _
           "Nuovi: " & nNuovi & vbCrLf & _
           "Modificati: " & nMod & vbCrLf & _
           "Aziende/persone nuove: " & nNuoveAziende, vbInformation

    ' 15/12/2026: flusso visivo "pokayoke" (Modulo7_FlussoVisivo.bas) -
    ' dopo "Analizza" si va al passo 3 (Carica nuove aziende e persone)
    ' SOLO se ce ne sono di nuove, altrimenti si salta al passo 4
    ' (Genera XML); se invece nNuovi/nMod/aziende nuove sono TUTTI zero,
    ' si torna al Passo 1 (vedi nota 15/12/2026 (15) in Modulo7) -
    ' decisione presa dentro ImpostaPassoDopoAnalizza, a cui si passano i
    ' due conteggi gia' calcolati qui sopra.
    ImpostaPassoDopoAnalizza nNuovi, nMod

    Foglio2.Activate
    Exit Sub

Pulizia:
    ModoVeloce False
    MsgBox "Si e' verificato un errore durante l'analisi: " & Err.Description, vbCritical
End Sub

Private Function ChiaveDi(ByVal v1 As Variant, ByVal v2 As Variant) As String
    ChiaveDi = Trim$(CStr(v1)) & "|" & Trim$(CStr(v2))
End Function

' 16/12/2026 (notte) - vedi nota "BUG CRITICO RISOLTO" in testa al
' modulo. Ritorna un array 1-based di N_DATA_COLS posizioni, dove
' colMap(i) = colonna FISICA in Base TP (via TrovaCol, quindi per nome
' di intestazione, non per posizione) della i-esima colonna dati
' "ufficiale" (1 Document id ... 11 Booking Nr. - stesso ordine di
' NomeColonnaDatiTP sotto). colMap(i) = 0 se l'intestazione non si trova
' con il nome esatto atteso - vedi il controllo subito dopo la chiamata
' in Analizza, che avvisa l'utente invece di leggere dati sbagliati.
Private Function MappaColonneDatiTP(ws As Worksheet) As Variant
    Dim m(1 To N_DATA_COLS) As Long
    m(1) = TrovaCol(ws, KEY_HEADER_1)              ' "Document id"
    m(2) = TrovaCol(ws, "Document date")
    m(3) = TrovaCol(ws, "Document currency")
    m(4) = TrovaCol(ws, "Total (excl. VAT)")
    m(5) = TrovaCol(ws, KEY_HEADER_CLIENTE)         ' "Contact id"
    m(6) = TrovaCol(ws, "Contact name")
    m(7) = TrovaCol(ws, HEADER_CONTACT_COUNTRY)     ' "Contact country"
    m(8) = TrovaCol(ws, HEADER_CONTACT_VAT)         ' "Contact VAT number"
    m(9) = TrovaCol(ws, HEADER_SALES_TYPE)          ' "Sales type"
    m(10) = TrovaCol(ws, "Trip name")
    m(11) = TrovaCol(ws, "Booking Nr. (order_number)")
    MappaColonneDatiTP = m
End Function

' Nomi leggibili delle 11 colonne dati, nello stesso ordine/indice di
' MappaColonneDatiTP - solo per i messaggi di avviso all'utente.
Private Function NomeColonnaDatiTP(ByVal i As Long) As String
    Select Case i
        Case 1: NomeColonnaDatiTP = "Document id"
        Case 2: NomeColonnaDatiTP = "Document date"
        Case 3: NomeColonnaDatiTP = "Document currency"
        Case 4: NomeColonnaDatiTP = "Total (excl. VAT)"
        Case 5: NomeColonnaDatiTP = "Contact id"
        Case 6: NomeColonnaDatiTP = "Contact name"
        Case 7: NomeColonnaDatiTP = "Contact country"
        Case 8: NomeColonnaDatiTP = "Contact VAT number"
        Case 9: NomeColonnaDatiTP = "Sales type"
        Case 10: NomeColonnaDatiTP = "Trip name"
        Case 11: NomeColonnaDatiTP = "Booking Nr. (order_number)"
        Case Else: NomeColonnaDatiTP = "(colonna " & i & ")"
    End Select
End Function

' Legge arr(r, col) in sicurezza: ritorna "" se col=0 (intestazione non
' trovata in Base TP - vedi MappaColonneDatiTP) invece di sollevare un
' errore "Subscript out of range" per indice di colonna non valido.
Private Function LeggiArr(arr As Variant, ByVal r As Long, ByVal col As Long) As Variant
    If col = 0 Then
        LeggiArr = ""
    Else
        LeggiArr = arr(r, col)
    End If
End Function

' Riduce una data, che arrivi come vera Data di Excel o come testo
' ISO-8601 con ora/fuso (es. "2026-12-15T00:00:00+01:00", cosi' come la
' scrive "Base Consolidata" per i documenti letti da Infinity), alla sola
' parte "yyyy-mm-dd", cosi' il confronto in Analizza non dipende dal
' formato di origine - vedi nota 15/12/2026 (8c) in testa al modulo.
Private Function NormalizzaDataConfronto(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbDate
            NormalizzaDataConfronto = Format(v, "yyyy-mm-dd")
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency
            ' 15/12/2026 (12): in "Base TP" la colonna "Document date" e'
            ' un numero seriale di Excel (es. 46371), ma la CELLA non ha
            ' un formato Data applicato (es. "General") - VBA la legge
            ' quindi come Double/Long, non come Date, anche se il valore
            ' rappresenta davvero una data. CDate su un NUMERO (non su
            ' una stringa) non dipende dalla lingua del computer - solo
            ' la conversione testo->numero lo e' (vedi fix 11) - quindi e'
            ' sicuro usarla qui. Bug confermato in test il 15/12/2026:
            ' TUTTI i documenti venivano segnalati con "Document date"
            ' modificato, anche quando la data era identica, perche' il
            ' lato Base TP restava un numero grezzo ("46371") mentre il
            ' lato Base Consolidata (ora una vera Data, vedi fix 17) dava
            ' "2026-12-15" - stringhe mai uguali.
            On Error Resume Next
            NormalizzaDataConfronto = Format(CDate(v), "yyyy-mm-dd")
            On Error GoTo 0
        Case Else
            ' 15/12/2026 (13): prima si prova a riconoscere il valore come
            ' data vera (ISO o "dd-mm-yyyy") tramite DataVisualizzata - se
            ' ci riesce, si formatta "yyyy-mm-dd" come gli altri casi;
            ' altrimenti si ricade sul vecchio comportamento (primi 10
            ' caratteri), per non rompere un formato non previsto.
            Dim vConv As Variant
            vConv = DataVisualizzata(v)
            If VarType(vConv) = vbDate Then
                NormalizzaDataConfronto = Format(vConv, "yyyy-mm-dd")
            Else
                Dim s As String
                s = Trim$(CStr(v))
                If Len(s) >= 10 Then
                    NormalizzaDataConfronto = Left$(s, 10)
                Else
                    NormalizzaDataConfronto = s
                End If
            End If
    End Select
End Function

' Converte una "Document date" in qualunque rappresentazione la si trovi
' (vera Data di Excel, numero seriale senza formato, testo ISO
' "yyyy-mm-dd" con o senza ora/fuso, testo "dd-mm-yyyy") in una vera Data
' di Excel - vedi nota 15/12/2026 (13) in testa al modulo. Se il valore
' non corrisponde a nessuno di questi formati, lo ritorna INVARIATO
' (meglio mostrare il dato grezzo che perderlo o romperlo).
Private Function DataVisualizzata(ByVal v As Variant) As Variant
    Select Case VarType(v)
        Case vbDate
            DataVisualizzata = v
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency
            On Error GoTo FallbackNumero
            DataVisualizzata = CDate(v)
            Exit Function
FallbackNumero:
            DataVisualizzata = v
        Case Else
            Dim s As String
            s = Trim$(CStr(v))
            On Error GoTo FallbackTesto
            If s Like "####-##-##*" Then
                ' ISO "yyyy-mm-dd" (eventualmente con ora/fuso in coda)
                DataVisualizzata = DataDaISO(Left$(s, 10))
            ElseIf s Like "##-##-####" Then
                ' "dd-mm-yyyy" (nuovo formato di Base TP, vedi nota 13)
                Dim parti() As String
                parti = Split(s, "-")
                DataVisualizzata = DateSerial(CInt(parti(2)), CInt(parti(1)), CInt(parti(0)))
            Else
                DataVisualizzata = v
            End If
            Exit Function
FallbackTesto:
            DataVisualizzata = v
    End Select
End Function

' Ordina alfabeticamente le singole parole di un nominativo, cosi' il
' confronto in Analizza non dipende dall'ordine Nome/Cognome (es.
' "Luca Bianchi" e "Bianchi Luca" diventano entrambi "bianchi luca") -
' vedi nota 15/12/2026 (8d) in testa al modulo. Per una ragione sociale
' (azienda) con piu' parole il confronto resta comunque valido, solo
' meno sensibile a un riordino delle parole (caso raro).
Private Function NormalizzaNomeConfronto(ByVal s As String) As String
    Dim parole() As String
    parole = Split(Trim$(s), " ")
    Dim i As Long, j As Long, tmp As String
    For i = LBound(parole) To UBound(parole) - 1
        For j = i + 1 To UBound(parole)
            If LCase$(parole(j)) < LCase$(parole(i)) Then
                tmp = parole(i): parole(i) = parole(j): parole(j) = tmp
            End If
        Next j
    Next i
    NormalizzaNomeConfronto = LCase$(Join(parole, " "))
End Function

' Divisione "best effort" di un nome completo TravelSpirit in Nome/
' Cognome (prima parola = Nome, resto = Cognome), per precompilare
' ZSYS_PERSONE (COSURNAME/CONAME). Restano sempre editabili a mano.
' Se non c'e' nessuno spazio (un solo "nome" senza separazione, es. una
' ragione sociale caricata per errore come Persona), il Cognome resta
' VUOTO invece di duplicare lo stesso testo in Nome e Cognome (bug
' confermato in test il 07/12/2026: duplicava il valore e Infinity
' costruiva un COTITLE tipo "X X") - l'utente deve completare il Cognome
' a mano prima di "CaricaNuoveAziende" (ValidaCampiObbligatori lo blocca).
Private Sub DividiNomeCognome(ByVal nomeCompleto As String, ByRef nomeOut As String, ByRef cognomeOut As String)
    Dim s As String
    s = Trim$(nomeCompleto)
    If Len(s) = 0 Then
        nomeOut = "": cognomeOut = ""
        Exit Sub
    End If
    Dim posSpazio As Long
    posSpazio = InStr(s, " ")
    If posSpazio = 0 Then
        nomeOut = s
        cognomeOut = ""
    Else
        nomeOut = Left$(s, posSpazio - 1)
        cognomeOut = Trim$(Mid$(s, posSpazio + 1))
    End If
End Sub

' Individua le aziende/persone TravelSpirit (per "Contact id") non ancora
' mappate in Infinity e le aggiunge a "Nuove aziende e persone", con i
' campi minimi precompilati (editabili prima di "Caricare" -
' CaricaNuoveAziende in Modulo3 legge questi valori dalle colonne).
' Idempotente: non duplica righe gia' proposte o gia' mappate.
Private Function AggiornaNuoveAziende(arrTP As Variant, nRigheTP As Long) As Long
    Dim wsNuove As Worksheet
    On Error Resume Next
    Set wsNuove = ThisWorkbook.Worksheets(NOME_FOGLIO_NUOVE_AZIENDE)
    On Error GoTo 0
    If wsNuove Is Nothing Then
        AggiornaNuoveAziende = 0
        Exit Function
    End If

    Dim colContactId As Long, colContactName As Long, colVat As Long
    Dim colCountry As Long, colSalesType As Long, colAddress As Long, colCap As Long
    colContactId = TrovaCol(Foglio4, KEY_HEADER_CLIENTE)
    colContactName = TrovaCol(Foglio4, "Contact name")
    colVat = TrovaCol(Foglio4, HEADER_CONTACT_VAT)
    colCountry = TrovaCol(Foglio4, HEADER_CONTACT_COUNTRY)
    colSalesType = TrovaCol(Foglio4, HEADER_SALES_TYPE)
    colAddress = TrovaCol(Foglio4, HEADER_ADDRESS)   ' NUOVA 16/12/2026, vedi nota in testa al modulo
    colCap = TrovaCol(Foglio4, HEADER_CAP)            ' NUOVA 16/12/2026, vedi nota in testa al modulo
    If colContactId = 0 Then
        AggiornaNuoveAziende = 0
        Exit Function
    End If

    Dim dizPerVat As Object, dizPerNota As Object
    CaricaMappature dizPerVat, dizPerNota

    Dim dizPendenti As Object
    Set dizPendenti = CreateObject("Scripting.Dictionary")
    Dim lastRowNuove As Long
    lastRowNuove = UltimaRiga(wsNuove)
    If lastRowNuove >= 2 Then
        Dim rp As Long
        For rp = 2 To lastRowNuove
            Dim kPend As String
            kPend = LCase$(Trim$(CStr(wsNuove.Cells(rp, 2).Value)))
            If Len(kPend) > 0 And Not dizPendenti.Exists(kPend) Then dizPendenti.Add kPend, True
        Next rp
    End If

    Dim r As Long, contactId As String, vat As String, chiave As String
    Dim infoTrovata As Variant, giaMappata As Boolean
    Dim nuovi As Collection
    Set nuovi = New Collection
    For r = 1 To nRigheTP
        contactId = Trim$(CStr(arrTP(r, colContactId)))
        If Len(contactId) > 0 Then
            If colVat > 0 Then vat = Trim$(CStr(arrTP(r, colVat))) Else vat = ""
            giaMappata = TrovaMappatura(vat, dizPerVat, infoTrovata, dizPerNota, contactId)
            chiave = LCase$(contactId)
            If Not giaMappata And Not dizPendenti.Exists(chiave) Then
                dizPendenti.Add chiave, True
                Dim nomeAz As String, vatAz As String, paeseAz As String, salesTypeAz As String
                Dim addressAz As String, capAz As String
                If colContactName > 0 Then nomeAz = Trim$(CStr(arrTP(r, colContactName))) Else nomeAz = ""
                vatAz = vat
                If colCountry > 0 Then paeseAz = Trim$(CStr(arrTP(r, colCountry))) Else paeseAz = ""
                If colSalesType > 0 Then salesTypeAz = LCase$(Trim$(CStr(arrTP(r, colSalesType)))) Else salesTypeAz = ""
                If colAddress > 0 Then addressAz = Trim$(CStr(arrTP(r, colAddress))) Else addressAz = ""
                ' CAP letto per cella (.Text, non dall'array arrTP): un CAP
                ' tutto a zeri (es. "00000") o con zero iniziale perderebbe
                ' le cifre se letto come numero dall'array in memoria -
                ' stesso motivo di ValoreOFallback in Modulo3_NuoveAziende.bas.
                If colCap > 0 Then capAz = Trim$(Foglio4.Cells(r + 1, colCap).Text) Else capAz = ""
                nuovi.Add Array(contactId, nomeAz, vatAz, paeseAz, salesTypeAz, addressAz, capAz)
            End If
        End If
    Next r

    If nuovi.Count = 0 Then
        AggiornaNuoveAziende = 0
        Exit Function
    End If

    Dim rigaScrittura As Long, itm As Variant
    rigaScrittura = UltimaRiga(wsNuove) + 1
    If rigaScrittura < 2 Then rigaScrittura = 2
    ' Codice fiscale/Partita IVA/Mastro contabile/Categoria contabile
    ' forzati a formato testo: altrimenti Excel li tratta come numero e
    ' perde eventuali zeri iniziali (es. Mastro contabile "0103020103").
    '
    ' Layout "Nuove aziende e persone":
    '   1 Caricare | 2 Contact id | 3 Contact name | 4 Tipo |
    '   5 Forma giuridica | 6 Codice fiscale | 7 Partita IVA |
    '   8 Direccion (RIUSO 16/12/2026 della vecchia "Localita'" - testo
    '      libero indirizzo, da "Address" di Base TP, va in OFADDRESS non
    '      OFLOCAL, vedi Modulo3_NuoveAziende.bas) | 9 Tipo rapporto |
    '   10 Mastro contabile | 11 Categoria contabile | 12 Codice IVA |
    '   13 Conto Contabile Ricavo | 14 Codice Pagamento |
    '   15 Cognome (solo Persona) | 16 Nome (solo Persona) | 17 Stato |
    '   18 Contact country (NUOVA 16/12/2026 - decide la regola di
    '      OFADDRESS/OFCAP/OFPROV, vedi Modulo3_NuoveAziende.bas) |
    '   19 CAP (NUOVA 16/12/2026, da "CAP" di Base TP - va in OFCAP solo
    '      per "Contact country" = "IT", vedi stesso modulo)
    '
    ' 16/12/2026: classificazione Azienda/Persona ora basata su "Sales
    ' type" ("agencia" -> Azienda, "directa" -> Persona), non piu' sul VAT
    ' vuoto/valorizzato (vedi nota in testa al modulo). Se la colonna
    ' "Sales type" non esiste in Base TP (colSalesType = 0, workbook non
    ' ancora aggiornato) o il valore non e' "agencia"/"directa", si ricade
    ' sulla vecchia regola del VAT come rete di sicurezza, e si segnala in
    ' "Stato" che va rivista a mano.
    For Each itm In nuovi
        Dim contactIdN As String, nomeN As String, vatN As String, tipoN As String, formaN As String
        Dim paeseN As String, salesTypeN As String, statoN As String
        Dim nomePersona As String, cognomePersona As String
        Dim addressN As String, capN As String
        contactIdN = itm(0)
        nomeN = itm(1)
        vatN = itm(2)
        paeseN = itm(3)
        salesTypeN = itm(4)
        addressN = itm(5)
        capN = itm(6)
        statoN = ""

        If salesTypeN = SALES_TYPE_AGENCIA Then
            tipoN = TIPO_AZIENDA
            formaN = FORMA_GIURIDICA_DEFAULT
            nomePersona = "": cognomePersona = ""
        ElseIf salesTypeN = SALES_TYPE_DIRECTA Then
            tipoN = TIPO_PERSONA
            formaN = FORMA_GIURIDICA_DEFAULT_PERSONA
            DividiNomeCognome nomeN, nomePersona, cognomePersona
        Else
            ' Rete di sicurezza: "Sales type" mancante/non riconosciuto -
            ' ricade sulla vecchia regola (VAT vuoto -> Persona) e segnala
            ' in "Stato" che va confermata a mano prima di "Caricare".
            If Len(Trim$(vatN)) = 0 Then
                tipoN = TIPO_PERSONA
                formaN = FORMA_GIURIDICA_DEFAULT_PERSONA
                DividiNomeCognome nomeN, nomePersona, cognomePersona
            Else
                tipoN = TIPO_AZIENDA
                formaN = FORMA_GIURIDICA_DEFAULT
                nomePersona = "": cognomePersona = ""
            End If
            statoN = "ATTENZIONE: 'Sales type' mancante o non riconosciuto (""" & salesTypeN & """) - Tipo dedotto dal VAT, verificare a mano."
        End If

        ' 22/12/2026 (hallazgo #41): una Persona in compra DIRETTA
        ' straniera (paese <> IT) senza "Contact VAT number" valorizzato
        ' NON ha una vera Partita IVA/Codice Fiscale italiano - e' la
        ' norma per un privato estero. Confermato con l'utente che
        ' Infinity usa gia' da tempo, per questi stessi clienti, un
        ' "VAT" fittizio con lo stesso schema "<paese><identificativo>"
        ' (es. "CH1103", "AUS04326" - solo che li' l'identificativo e' un
        ' contatore interno di Infinity, non il Contact id di
        ' TravelSpirit) come codice placeholder univoco in COIVA/
        ' COFISCALCODE. Per coerenza con quella convenzione gia' in uso,
        ' si compila automaticamente lo stesso schema con il Contact id
        ' di TravelSpirit quando manca il VAT: "<paese><Contact id>" (es.
        ' "US14476"). Non sovrascrive mai un VAT reale gia' presente.
        If salesTypeN = SALES_TYPE_DIRECTA And UCase$(Trim$(paeseN)) <> CODICE_PAESE_ITALIA_NA And Len(Trim$(vatN)) = 0 Then
            vatN = UCase$(Trim$(paeseN)) & contactIdN
        End If

        wsNuove.Cells(rigaScrittura, 6).NumberFormat = "@"
        wsNuove.Cells(rigaScrittura, 7).NumberFormat = "@"
        wsNuove.Cells(rigaScrittura, 10).NumberFormat = "@"
        wsNuove.Cells(rigaScrittura, 11).NumberFormat = "@"

        wsNuove.Cells(rigaScrittura, 1).Value = "Caricare"
        wsNuove.Cells(rigaScrittura, 2).Value = contactIdN
        wsNuove.Cells(rigaScrittura, 3).Value = nomeN
        wsNuove.Cells(rigaScrittura, 4).Value = tipoN
        wsNuove.Cells(rigaScrittura, 5).Value = formaN
        wsNuove.Cells(rigaScrittura, 6).Value = "'" & vatN
        wsNuove.Cells(rigaScrittura, 7).Value = "'" & vatN
        ' 16/12/2026: colonna 8 ("Localita'") RIUSATA come "Direccion" -
        ' testo libero dell'indirizzo, precompilato da "Address" di Base
        ' TP (puo' restare vuoto, soprattutto per l'estero: la regola per
        ' paese in Modulo3_NuoveAziende.bas/CalcolaSedePrimaria decide
        ' cosa inviare a Infinity se e' vuoto). Niente piu' fallback
        ' "N/D" qui: quel fallback era per OFLOCAL (citta'), ora fisso nel
        ' modulo 3.
        wsNuove.Cells(rigaScrittura, 8).Value = addressN
        wsNuove.Cells(rigaScrittura, 9).Value = TIPO_RAPPORTO_DEFAULT_NA
        wsNuove.Cells(rigaScrittura, 10).Value = "'" & MASTRO_CONTABILE_DEFAULT_NA
        wsNuove.Cells(rigaScrittura, 11).Value = "'" & CATEGORIA_CONTABILE_DEFAULT_NA
        wsNuove.Cells(rigaScrittura, 12).Value = CODICE_IVA_DEFAULT_AZIENDA_NON_MAPPATA
        wsNuove.Cells(rigaScrittura, 13).Value = CONTO_RICAVO_DEFAULT_MAPPATURA
        wsNuove.Cells(rigaScrittura, 14).Value = CODICE_PAGAMENTO_DEFAULT_MAPPATURA
        wsNuove.Cells(rigaScrittura, 15).Value = cognomePersona
        wsNuove.Cells(rigaScrittura, 16).Value = nomePersona
        wsNuove.Cells(rigaScrittura, 17).Value = statoN
        wsNuove.Cells(rigaScrittura, 18).Value = paeseN
        wsNuove.Cells(rigaScrittura, 19).NumberFormat = "@"   ' CAP come testo, per non perdere zeri iniziali/CAP tutto a zero
        wsNuove.Cells(rigaScrittura, 19).Value = "'" & capN
        rigaScrittura = rigaScrittura + 1
    Next itm

    AggiornaNuoveAziende = nuovi.Count
End Function

' =======================================================================
' 3) CARICA
' =======================================================================

' "Mappature" (Foglio6) e' uno specchio vivo dei dati pubblicati da
' Infinity (query zsys_qelenco_clienti_webservices_TabularQuery - vedi
' Modulo5_LecturaAnagrafiche.bas), ripopolato per intero da ogni
' "Aggiorna" (vedi AggiornaMappatureDaInfinity sotto). 15 colonne:
'   1  COCOMPANYID   2 COTITLE   3 COTITLEADD (non usato per il matching)
'   4  COFORGIU      5 COIVA     6 COFISCALCODE
'   7  COSURNAME     8 CONAME    9 ANTIPCON
'   10 ANCODICE (codice interno Infinity del rapporto - usato SOLO per
'      verificare che il cliente sia mappato, vedi MappaturaCompleta;
'      dal 14/12/2026 NON si usa piu' per MVCODCON nei documenti, vedi
'      nota in testa al modulo e XmlAddDocumento)
'   11 ANDESCRI
'   12 AN__NOTE (nota "TravelSpirit: <Contact id>" - scritta da
'      Modulo3_NuoveAziende.bas al momento dell'onboarding; dal 22/12/2026
'      (hallazgo #38) NON si legge piu' da nessuna parte per matching, ne'
'      per aziende/persone ne' per documenti - vedi CaricaMappature/
'      CaricaMappaturaPerCodice/CaricaIndiceVatContactIdBaseTP, tutte
'      basate solo su COIVA/COFISCALCODE)
'   13 Codice IVA (ANCODIVA)  14 Codice Pagamento (ANCODPAG)
'   15 Conto Contabile Ricavo (MVCONTRO)
' Questi ultimi 3 sono pubblicati direttamente da Infinity: se un
' rapporto non ha un valore, la cella resta vuota (si corregge
' direttamente in Infinity, non qui).
' 22/12/2026 (hallazgo #38): UNICA via de matching = Contact VAT number
' (Base TP) contra COIVA/COFISCALCODE (Mappature). Se elimina el
' diccionario por Contact id/AN__NOTE (dizPerId) - decision del usuario:
' una sola forma de validar si una empresa/persona ya existe. AN__NOTE
' sigue escribiendose al dar de alta (Modulo3_NuoveAziende.bas), solo
' deja de LEERSE para matching en todo el proyecto.
Private Sub CaricaMappature(ByRef dizPerVat As Object, ByRef dizPerNota As Object)
    Set dizPerVat = CreateObject("Scripting.Dictionary")
    Set dizPerNota = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long
    lastRow = UltimaRiga(Foglio6)
    If lastRow < 2 Then Exit Sub
    Dim arr As Variant
    arr = Foglio6.Range(Foglio6.Cells(2, 1), Foglio6.Cells(lastRow, 15)).Value
    Dim r As Long
    Dim vatRiga As String
    Dim info As Variant
    For r = 1 To UBound(arr, 1)
        ' info = Array(codCliente=ANCODICE, codIva, conto, codPag)
        info = Array(Trim$(CStr(arr(r, 10))), Trim$(CStr(arr(r, 13))), Trim$(CStr(arr(r, 15))), Trim$(CStr(arr(r, 14))))

        ' VAT: COFISCALCODE, con fallback su COIVA se vuota.
        ' 23/12/2026 (hallazgo #44): invertito l'ordine di lettura.
        ' COFISCALCODE e' piu' affidabile perche' Infinity tronca COIVA
        ' ai soli caratteri numerici (es. convenzione hallazgo #41
        ' "<paese><Contact id>" tipo "GB57649" diventa "57649" in COIVA,
        ' ma resta intatto "GB57649" in COFISCALCODE).
        vatRiga = Trim$(CStr(arr(r, 6)))
        If Len(vatRiga) = 0 Then vatRiga = Trim$(CStr(arr(r, 5)))
        If Len(vatRiga) > 0 Then
            Dim kVat As String
            ' 22/12/2026 (hallazgo #42): la chiave DEVE passare per
            ' NormalizzaPartitaIva, esattamente come fa TrovaMappatura sul
            ' valore cercato - altrimenti un Codice Fiscale italiano reale
            ' (es. "PRBNGL59A43B662Q", che NormalizzaPartitaIva riduce a
            ' "59A43B662Q" togliendo il prefisso di lettere) non puo' MAI
            ' corrispondere alla chiave qui, che restava il valore intero
            ' non normalizzato. Stesso problema per il nuovo VAT fittizio
            ' "<paese><Contact id>" (es. "US14476" -> normalizzato "14476").
            kVat = LCase$(NormalizzaPartitaIva(vatRiga))
            If Len(kVat) > 0 And Not dizPerVat.Exists(kVat) Then dizPerVat.Add kVat, info
        End If

        ' 23/12/2026 (hallazgo #43): indice ausiliario per Contact id,
        ' estratto da AN__NOTE (colonna 12, formato "TravelSpirit: <Contact
        ' id>", scritto all'alta - vedi Modulo3_NuoveAziende.bas). Usato da
        ' TrovaMappatura SOLO come fallback quando "Contact VAT number" di
        ' Base TP e' vuoto: il VAT resta l'unico criterio quando e'
        ' valorizzato (regola del hallazgo #38 invariata in quel caso).
        Dim contactIdRiga As String
        contactIdRiga = EstraiContactIdDaNota(CStr(arr(r, 12)))
        If Len(contactIdRiga) > 0 Then
            Dim kId As String
            kId = LCase$(contactIdRiga)
            If Not dizPerNota.Exists(kId) Then dizPerNota.Add kId, info
        End If
    Next r
End Sub

' Estrae il Contact id TravelSpirit dal campo AN__NOTE di un rapporto,
' formato "TravelSpirit: <Contact id>" (vedi PREFISSO_NOTA in
' Modulo3_NuoveAziende.bas - tenere i due allineati se il formato cambia).
' Ritorna "" se la nota non corrisponde al formato (vuota, o valorizzata
' manualmente con un altro contenuto). Reintrodotta il 23/12/2026
' (hallazgo #43) come fallback LIMITATO di TrovaMappatura per quando
' "Contact VAT number" e' vuoto - NON sostituisce il VAT come criterio
' primario di matching (decisione del hallazgo #38, invariata).
Private Function EstraiContactIdDaNota(ByVal nota As String) As String
    Const PREFISSO As String = "TravelSpirit:"
    Dim s As String
    s = Trim$(nota)
    If Len(s) = 0 Then
        EstraiContactIdDaNota = ""
        Exit Function
    End If
    If LCase$(Left$(s, Len(PREFISSO))) = LCase$(PREFISSO) Then
        EstraiContactIdDaNota = Trim$(Mid$(s, Len(PREFISSO) + 1))
    Else
        EstraiContactIdDaNota = ""
    End If
End Function

' Richiamata da Aggiorna (e, dal 14/12/2026, anche da
' Modulo3_NuoveAziende.bas/CaricaNuoveAziende subito dopo un caricamento
' riuscito): interroga Infinity (OttieniTuttiContattiArray,
' Modulo5_LecturaAnagrafiche.bas - solo rapporti cliente, ANTIPCON="C") e
' ripopola per intero "Mappature" con le 15 colonne descritte sopra.
' Ritorna il numero di righe scritte (>= 0), oppure -1 se l'interrogazione
' e' fallita (rete, credenziali, SOAP Fault) - in quel caso "Mappature"
' NON viene toccata, e l'errore si registra nel foglio "Log" (tipo "Log
' Aggiornamento Anagrafiche"). Resa Public (prima Private) perche' ora
' richiamata anche da un altro modulo.
Public Function AggiornaMappatureDaInfinity() As Long
    Dim arrNuovo As Variant
    On Error GoTo ErroreInfinity
    Application.StatusBar = "Interrogazione anagrafiche/rapporti Infinity in corso..."
    arrNuovo = OttieniTuttiContattiArray()
    On Error GoTo 0
    Application.StatusBar = False

    Dim intestazioni As Variant
    intestazioni = Array("COCOMPANYID", "COTITLE", "COTITLEADD", "COFORGIU", "COIVA", "COFISCALCODE", _
                          "COSURNAME", "CONAME", "ANTIPCON", "ANCODICE", "ANDESCRI", "AN__NOTE", _
                          "Codice IVA", "Codice Pagamento", "Conto Contabile Ricavo")
    Dim lastColFog As Long
    lastColFog = UBound(intestazioni) + 1
    Foglio6.Range(Foglio6.Cells(1, 1), Foglio6.Cells(1, lastColFog)).Value = intestazioni
    Foglio6.Rows(1).Font.Bold = True

    Dim lastRowVecchio As Long
    lastRowVecchio = UltimaRiga(Foglio6)
    If lastRowVecchio > 1 Then
        Foglio6.Range(Foglio6.Cells(2, 1), Foglio6.Cells(lastRowVecchio, lastColFog)).ClearContents
    End If

    If IsEmpty(arrNuovo) Then
        RegistraLog "Log Aggiornamento Anagrafiche", "", "zsys_qelenco_clienti_webservices_TabularQuery", "-", "-", "-", "-", "-", "OK", "0 righe ricevute da Infinity (ANTIPCON=C)."
        AggiornaMappatureDaInfinity = 0
        Exit Function
    End If

    Dim nRighe As Long
    nRighe = UBound(arrNuovo, 1)

    ' 22/12/2026 (hallazgo #40): COIVA (colonna 5) e COFISCALCODE (colonna 6)
    ' DEVONO essere testo PRIMA di scrivere i valori, non dopo - altrimenti
    ' Excel, vedendo un valore "tutto cifre" (es. "02765880162"), lo
    ' converte in automatico in numero e perde lo zero iniziale
    ' (diventerebbe 2765880162). NormalizzaPartitaIva (usata dal matching
    ' VAT, TrovaMappatura) NON toglie lo zero iniziale quando il valore non
    ' ha un prefisso lettera (caso comune per una Partita IVA italiana
    ' senza "IT"), quindi il confronto con la Partita IVA di Base TP
    ' (sempre testo, zero incluso) falliva sempre in quel caso - un
    ' cliente/azienda GIA' ESISTENTE in Infinity (stesso VAT, zero
    ' incluso) veniva considerato "nuovo", con conseguente tentativo di
    ' doppia creazione in Infinity (bug confermato in test il 22/12/2026,
    ' caso "Serio Travel"/Contact id 59475, gia' presente in Infinity con
    ' COCOMPANYID 5108 e VAT "02765880162", mai riconosciuto dal matching
    ' perche' "Mappature" lo conservava come 2765880162, senza lo zero).
    Foglio6.Range(Foglio6.Cells(2, 5), Foglio6.Cells(1 + nRighe, 6)).NumberFormat = "@"

    Foglio6.Range(Foglio6.Cells(2, 1), Foglio6.Cells(1 + nRighe, lastColFog)).Value = arrNuovo
    Foglio6.Columns("A:O").AutoFit

    RegistraLog "Log Aggiornamento Anagrafiche", "", "zsys_qelenco_clienti_webservices_TabularQuery", "-", "-", "-", "-", "-", "OK", nRighe & " righe ricevute da Infinity (incluso Codice IVA/Codice Pagamento/Conto Contabile Ricavo) e scritte in 'Mappature'."
    AggiornaMappatureDaInfinity = nRighe
    Exit Function

ErroreInfinity:
    Application.StatusBar = False
    RegistraLog "Log Aggiornamento Anagrafiche", "", "zsys_qelenco_clienti_webservices_TabularQuery", "-", "-", "-", "-", "-", "ERRORE", Err.Description
    AggiornaMappatureDaInfinity = -1
End Function

' Dizionario chiave = ANCODICE (codice rapporto Infinity, = MVCODCON nei
' documenti) -> Array(contactName, contactVat), costruito da "Mappature".
' Usato da RicostruisciBaseConsolidataDaInfinity per risalire dal VAT del
' cliente (non piu' da AN__NOTE - hallazgo #38, 22/12/2026) al Contact id
' TravelSpirit di ogni documento, tramite CaricaIndiceVatContactIdBaseTP.
Private Sub CaricaMappaturaPerCodice(ByRef dizPerCodice As Object)
    Set dizPerCodice = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long
    lastRow = UltimaRiga(Foglio6)
    If lastRow < 2 Then Exit Sub
    Dim arr As Variant
    arr = Foglio6.Range(Foglio6.Cells(2, 1), Foglio6.Cells(lastRow, 15)).Value
    Dim r As Long
    For r = 1 To UBound(arr, 1)
        Dim codiceRiga As String
        codiceRiga = Trim$(CStr(arr(r, 10)))
        If Len(codiceRiga) > 0 Then
            Dim nomeRiga As String, titoloRiga As String
            titoloRiga = Trim$(CStr(arr(r, 2)))
            If Len(titoloRiga) > 0 Then
                nomeRiga = titoloRiga
            Else
                nomeRiga = Trim$(Trim$(CStr(arr(r, 8))) & " " & Trim$(CStr(arr(r, 7))))   ' Nome Cognome (Persona)
            End If

            Dim vatRiga As String
            ' 23/12/2026 (hallazgo #44): COFISCALCODE prima di COIVA (vedi
            ' nota in CaricaMappaturaPerCodice per il motivo).
            vatRiga = Trim$(CStr(arr(r, 6)))
            If Len(vatRiga) = 0 Then vatRiga = Trim$(CStr(arr(r, 5)))

            ' 23/12/2026 (hallazgo #43): Contact id estratto da AN__NOTE
            ' (colonna 12) della stessa riga - usato da
            ' RicostruisciBaseConsolidataDaInfinity SOLO quando vatRiga e'
            ' vuoto (nessuna Partita IVA/Codice Fiscale per questo
            ' rapporto): in quel caso il ponte VAT verso "Base TP" non e'
            ' possibile, e AN__NOTE resta l'unico dato che collega questo
            ' ANCODICE al Contact id TravelSpirit.
            Dim contactIdNotaRiga As String
            contactIdNotaRiga = EstraiContactIdDaNota(CStr(arr(r, 12)))

            Dim kCodice As String
            kCodice = LCase$(NormalizzaCodiceConto(codiceRiga))
            If Not dizPerCodice.Exists(kCodice) Then
                dizPerCodice.Add kCodice, Array(nomeRiga, vatRiga, contactIdNotaRiga)
            End If
        End If
    Next r
End Sub

' 22/12/2026 (hallazgo #38): diccionario inverso VAT normalizado ->
' Contact id, leido de "Base TP" (Foglio4). Reemplaza a AN__NOTE para
' resolver el Contact id de un documento ya cargado en Infinity dentro de
' RicostruisciBaseConsolidataDaInfinity: MVCODCON -> (Mappature) -> VAT ->
' (este diccionario) -> Contact id. Se arma sobre a Base TP ya refrescada
' en este punto del flujo de "Aggiorna" (ver Sub Aggiorna: Base TP ->
' Mappature -> Base Consolidata). Gana la primera fila de Base TP para
' cada VAT normalizado (mismo criterio "primero gana" que el resto del
' modulo). Normaliza TAMBIEN del lado de Base TP (la unica fuente que
' siempre trae el prefijo de pais).
Private Sub CaricaIndiceVatContactIdBaseTP(ByRef dizVatContactId As Object)
    Set dizVatContactId = CreateObject("Scripting.Dictionary")
    Dim colContactId As Long, colVat As Long
    colContactId = TrovaCol(Foglio4, KEY_HEADER_CLIENTE)
    colVat = TrovaCol(Foglio4, HEADER_CONTACT_VAT)
    If colContactId = 0 Or colVat = 0 Then Exit Sub

    Dim lastRow As Long
    lastRow = UltimaRiga(Foglio4)
    If lastRow < 2 Then Exit Sub

    Dim lastCol As Long
    lastCol = Foglio4.Cells(1, Foglio4.Columns.Count).End(xlToLeft).Column

    Dim arr As Variant
    arr = Foglio4.Range(Foglio4.Cells(2, 1), Foglio4.Cells(lastRow, lastCol)).Value

    Dim r As Long
    For r = 1 To UBound(arr, 1)
        Dim vatRiga As String
        vatRiga = Trim$(CStr(arr(r, colVat)))
        If Len(vatRiga) > 0 Then
            Dim kVat As String
            kVat = LCase$(NormalizzaPartitaIva(vatRiga))
            If Len(kVat) > 0 And Not dizVatContactId.Exists(kVat) Then
                dizVatContactId.Add kVat, Trim$(CStr(arr(r, colContactId)))
            End If
        End If
    Next r
End Sub

' Toglie gli zeri iniziali da un codice interamente numerico (es.
' "000000000002632" -> "2632"), lasciando invariato qualunque altro
' valore (non tutto cifre, es. un codice alfanumerico "TP98001"). Serve a
' confrontare il MVCODCON di un documento (che Infinity restituisce CON
' padding di zeri) con ANCODICE di "Mappature" (pubblicato SENZA padding)
' - vedi nota 15/12/2026 (8) in testa al modulo.
Private Function SoloCifre(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then
        SoloCifre = False
        Exit Function
    End If
    For i = 1 To Len(s)
        Dim ch As String
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then
            SoloCifre = False
            Exit Function
        End If
    Next i
    SoloCifre = True
End Function

Private Function NormalizzaCodiceConto(ByVal s As String) As String
    Dim t As String
    t = Trim$(s)
    If SoloCifre(t) Then
        Do While Len(t) > 1 And Left$(t, 1) = "0"
            t = Mid$(t, 2)
        Loop
    End If
    NormalizzaCodiceConto = t
End Function

' Toglie un eventuale suffisso ".0" finale da un Document id ricevuto da
' Infinity come testo (es. "151210.0" -> "151210"), per confrontarlo con
' "Document id" di Base TP (numero intero puro, senza decimale) - vedi
' nota 15/12/2026 (8b) in testa al modulo.
'
' 21/12/2026: tolti anche eventuali zeri iniziali (stessa logica di
' NormalizzaCodiceConto) - da quando il matching usa MVSERIAL_K
' (hallazgo 21/12/2026 su MVNUMDOC rinumerato alla conversione in
' fattura), e MVSERIAL_K e' un campo "Carattere(10)" lato Infinity (a
' differenza di MVNUMDOC, "Numerico"), per precauzione contro un
' eventuale padding di zeri non ancora confermato in test reale.
Private Function NormalizzaIdDocumento(ByVal s As String) As String
    Dim t As String
    t = Trim$(s)
    If Right$(t, 2) = ".0" Then
        t = Left$(t, Len(t) - 2)
    End If
    If SoloCifre(t) Then
        Do While Len(t) > 1 And Left$(t, 1) = "0"
            t = Mid$(t, 2)
        Loop
    End If
    NormalizzaIdDocumento = t
End Function

' Converte la "Document date" grezza ricevuta da Infinity (testo ISO-8601
' con ora/fuso, es. "2026-12-15T00:00:00+01:00") in una vera Data di
' Excel, cosi' "Base Consolidata"/"Base Modifiche" (riga Originale) la
' mostrano come una data leggibile invece del testo intero con ora e fuso
' - segnalato dall'utente il 15/12/2026 ("si vede strano, dovrebbe
' mostrare solo la data"). Usa DataDaISO (DateSerial, non CDate) per non
' dipendere dalle impostazioni regionali del computer - stesso principio
' del fix (11) sopra. Se il valore non e' nel formato atteso, lo lascia
' invariato (meglio mostrare il dato grezzo che un errore).
Private Function DataDocumentoConsolidata(ByVal v As Variant) As Variant
    On Error GoTo Fallback
    Dim s As String
    s = Trim$(CStr(v))
    If Len(s) >= 10 Then
        DataDocumentoConsolidata = DataDaISO(Left$(s, 10))
    Else
        DataDocumentoConsolidata = v
    End If
    Exit Function
Fallback:
    DataDocumentoConsolidata = v
End Function

' Divide MVDESART (scritto da XmlAddDocumento come tripName & " - Booking
' " & bookingNr) tornando a Trip name/Booking Nr separati. Usa l'ultima
' occorrenza del separatore, cosi' un Trip name che lo contenesse per
' caso non rompe il parsing. Se il separatore non si trova (MVDESART
' modificato a mano in Infinity, o troncato da TroncaTesto in fase di
' scrittura), tripNameOut = MVDESART intero.
Private Sub SpezzaDesart(ByVal desart As String, ByRef tripNameOut As String, ByRef bookingNrOut As String)
    Const SEP As String = " - Booking "
    Dim pos As Long
    pos = InStrRev(desart, SEP)
    If pos > 0 Then
        tripNameOut = Left$(desart, pos - 1)
        bookingNrOut = Mid$(desart, pos + Len(SEP))
    Else
        tripNameOut = desart
        bookingNrOut = ""
    End If
End Sub

' Scrive in Foglio5 l'intestazione completa: colonna 1 = "Chiave",
' colonne 2-10 = le 9 colonne dati di Base TP (stessi header), colonna
' 11 = "Codice IVA", colonne 12-36 = i 25 campi grezzi di Infinity
' (stesso ordine di CampiTabularDocumenti in Modulo6_LecturaDocumenti.bas),
' con un nome piu' leggibile tra parentesi. Richiamata a ogni
' ricostruzione, cosi' l'intestazione resta sempre coerente col layout.
Private Sub ScriviIntestazioneConsolidata()
    Foglio5.Cells(1, 1).Value = "Chiave"

    Dim headerTP As Variant
    headerTP = Array("Document id", "Document date", "Document currency", "Total (excl. VAT)", _
                      "Contact id", "Contact name", "Contact country", "Contact VAT number", "Sales type", _
                      "Trip name", "Booking Nr. (order_number)")
    Dim i As Long
    For i = 0 To UBound(headerTP)
        Foglio5.Cells(1, i + 1 + OFFSET_CONSOLIDATA).Value = headerTP(i)
    Next i

    Foglio5.Cells(1, COL_CODICE_IVA_CONSOLIDATA).Value = "Codice IVA"

    Dim nomiCampi As Variant, descrizioni As Variant
    nomiCampi = Array("MVSERIAL_K", "MVTIPDOC", "MVFLVEAC", "MVCLADOC", "MVNUMDOC", _
                       "MVDATDOC", "MVDATREG", "MVALFDOC", "MVTIPSOG", "MVTIPCON", _
                       "MVCODCON", "MVDATCIV", "MVCODVAL", "MVCODPAG", "MVFLPROV", _
                       "CPROWNUM_K", "MVNUMRIF_K", "MVCODICE", "MVDESART", "MVQTAMOV", _
                       "MVPREZZO", "MVSCONT1", "MVSCONT2", "MVCODIVA", "MVCONTRO")
    descrizioni = Array("Codice univoco documento (chiave)", "Causale documento", "Tipo movimento (V/A)", _
                         "Classe documento", "Numero documento", "Data documento", "Data registrazione", _
                         "Serie alfanumerica", "Tipo soggetto", "Tipo conto (C/F)", "Codice cliente Infinity", _
                         "Data competenza IVA", "Codice valuta", "Codice pagamento", "Provvisorio/Confermato", _
                         "Numero riga", "Riferimento interno", "Codice articolo/servizio", "Descrizione riga", _
                         "Quantita'", "Prezzo unitario", "Sconto 1 (%)", "Sconto 2 (%)", "Codice IVA riga", _
                         "Conto contabile ricavo")

    For i = 0 To UBound(nomiCampi)
        Foglio5.Cells(1, COL_PRIMO_CAMPO_INFINITY + i).Value = nomiCampi(i) & " (" & descrizioni(i) & ")"
    Next i

    Foglio5.Rows(1).Font.Bold = True
End Sub

' Ricostruisce per intero "Base Consolidata" (Foglio5) scaricando
' direttamente da Infinity tutti i documenti (OttieniTuttiDocumentiArray,
' nessun filtro - Modulo6_LecturaDocumenti.bas) e incrociandoli con
' "Mappature" (via CaricaMappaturaPerCodice) per risolvere il cliente di
' ogni documento. Nessun documento viene scartato: se il MVCODCON non
' risolve a un Contact id reale, si usa un fallback "?" & MVCODCON come
' Contact id (Contact name/VAT restano vuoti), cosi' la riga resta unica
' e visibile per indagare, invece di sparire senza traccia.
'
' Nota 14/12/2026: questa funzione legge ancora MVCODCON come arriva da
' Infinity (che prima del fix poteva contenere il codice interno, es.
' "000000000002618") solo per RISALIRE al cliente leggendo i documenti
' GIA' presenti in Infinity - non genera XML. Il fix del 14/12/2026 (vedi
' XmlAddDocumento) riguarda invece cosa scriviamo NOI in MVCODCON quando
' CREIAMO un documento nuovo (deve essere il codice esterno "TP..."). Se
' in futuro Infinity restituisse MVCODCON gia' come codice esterno per i
' documenti creati con il nuovo fix, il matching qui sotto (per ANCODICE
' = codice interno) andrebbe rivisto di conseguenza.
'
' Layout scritto (vedi N_DATA_COLS/OFFSET_CONSOLIDATA/
' COL_CODICE_IVA_CONSOLIDATA/COL_PRIMO_CAMPO_INFINITY/
' COL_ULTIMO_CAMPO_INFINITY): colonna 1 = Chiave ("Document id|Contact
' id"), colonne 2-10 = le 9 colonne dati nello stesso ordine di Base TP,
' colonna 11 = Codice IVA del documento, colonne 12-36 = TUTTI i 25
' campi grezzi ricevuti da Infinity per il documento (stesso ordine di
' CampiTabularDocumenti in Modulo6_LecturaDocumenti.bas) - solo a scopo
' di consultazione, Analizza/Carica continuano a leggere solo le colonne
' 1-11.
' Corrispondenza campi Infinity -> colonne 1-11 di "Base Consolidata":
'   Document id <- MVNUMDOC, solo righe con MVCLADOC="DI" (21/12/2026: vedi nota sopra) | Document date <- MVDATDOC
'   Document currency <- MVCODVAL | Total (excl. VAT) <- MVPREZZO
'   Contact id/name/VAT <- risolti da MVCODCON via "Mappature"
'   Trip name / Booking Nr. <- da MVDESART (vedi SpezzaDesart)
'   Codice IVA <- MVCODIVA
'
' Ritorna il numero di documenti scritti (>= 0), oppure -1 se "Mappature"
' non si e' aggiornata in questo stesso giro (nRigheMappatura < 0), o se
' l'interrogazione documenti a Infinity e' fallita (errore registrato nel
' foglio "Log", tipo "Log Lettura Documenti") - "Base Consolidata" resta
' quella della corsa precedente in entrambi i casi.
'
' 21/12/2026 - BUG CRITICO TROVATO (hallazgo utente) E FIX RIVISTO DOPO
' TEST REALE: il matching con Base TP usava MVNUMDOC come "Document id" -
' ma MVNUMDOC e' il numero della PREFATTURA, che secondo il tracciato
' Zucchetti viene RINUMERATO quando la prefattura si converte in fattura
' di vendita definitiva ("la fattura generata da AHRW avra' comunque la
' sua numerazione progressiva") - confermato anche visivamente
' dall'utente: stessa prefattura di test vista come "4/TER" da
' convertita, poi come "905/TS" (numero E serie diversi) una volta
' confermata in Infinity.
'
' Primo tentativo di fix (scartato): usare MVSERIAL_K (colonna 1) al
' posto di MVNUMDOC, assumendo che fosse la chiave esterna stabile che
' NOI impostiamo in ogni Add_ZSYS_DOCUMENTI. Un test integrale reale
' (21/12/2026, documento Document id "2112001") ha smentito questa
' assunzione: il campo che la query di lettura
' zsys_qelenco_documenti_webservices_TabularQuery chiama "MVSERIAL_K" in
' realta' restituisce il CORRELATIVO INTERNO di Infinity (coincide con
' "MVSERIAL" della conferma di scrittura, es. "0000013412"), non il
' valore che abbiamo impostato noi (2112001). Inoltre questo correlativo
' CAMBIA anch'esso alla conversione in fattura (riga prefattura
' MVSERIAL_K-letto=13412, riga fattura definitiva MVSERIAL_K-letto=13413)
' - quindi e' ANCHE PEGGIORE di MVNUMDOC per questo scopo: non ha nessuna
' relazione con il Document id di TravelSpirit, in nessun momento.
'
' Fix definitivo: si torna a MVNUMDOC (colonna 5), che e' davvero il
' valore che impostiamo noi ed e' stabile finche' il documento resta una
' prefattura - MA si restringe il confronto alle sole righe con
' MVCLADOC = "DI" (prefatture), escludendo le righe gia' convertite in
' fattura definitiva (MVCLADOC = "FA", MVNUMDOC rinumerato). La
' conversione in fattura NON sovrascrive/cancella la riga della
' prefattura in Infinity: ne crea una seconda, separata (confermato nel
' test) - quindi la riga "DI" con il nostro MVNUMDOC originale resta
' sempre disponibile per il matching, e non serve riconoscere la fattura
' convertita: una volta confermata da amministrazione, quel documento
' esce dal nostro flusso e non lo tocchiamo piu'.
Private Function RicostruisciBaseConsolidataDaInfinity(nRigheMappatura As Long) As Long
    If nRigheMappatura < 0 Then
        RicostruisciBaseConsolidataDaInfinity = -1
        Exit Function
    End If

    Dim arrDoc As Variant
    On Error GoTo ErroreInfinityDoc
    Application.StatusBar = "Interrogazione documenti Infinity in corso..."
    arrDoc = OttieniTuttiDocumentiArray()
    On Error GoTo 0
    Application.StatusBar = False

    Dim dizCodice As Object
    CaricaMappaturaPerCodice dizCodice

    ' 22/12/2026 (hallazgo #38): diccionario inverso VAT -> Contact id,
    ' leido de Base TP (ya refrescada en este punto del flujo de
    ' "Aggiorna") - reemplaza a AN__NOTE para resolver el Contact id de
    ' cada documento. Ver CaricaIndiceVatContactIdBaseTP.
    Dim dizVatContactId As Object
    CaricaIndiceVatContactIdBaseTP dizVatContactId

    SvuotaTabella Foglio5
    ScriviIntestazioneConsolidata

    If IsEmpty(arrDoc) Then
        RegistraLog "Log Lettura Documenti", "", "zsys_qelenco_documenti_webservices_TabularQuery", "-", "-", "-", "-", "-", "OK", "0 documenti ricevuti da Infinity."
        RicostruisciBaseConsolidataDaInfinity = 0
        Exit Function
    End If

    ' colonne fisse di arrDoc (stesso ordine di CampiTabularDocumenti in
    ' Modulo6_LecturaDocumenti.bas)
    ' 21/12/2026: si usa di nuovo COLDOC_MVNUMDOC (colonna 5) per il
    ' Document id, ma SOLO per le righe con MVCLADOC = "DI" (prefatture) -
    ' vedi nota sopra. Le righe gia' convertite in fattura (MVCLADOC =
    ' "FA") vengono escluse del tutto da "Base Consolidata".
    Const COLDOC_MVCLADOC As Long = 4
    Const COLDOC_MVNUMDOC As Long = 5
    Const COLDOC_MVDATDOC As Long = 6
    Const COLDOC_MVCODCON As Long = 11
    Const COLDOC_MVCODVAL As Long = 13
    Const COLDOC_MVDESART As Long = 19
    Const COLDOC_MVPREZZO As Long = 21
    Const COLDOC_MVCODIVA As Long = 24

    Dim righeOut As Collection
    Set righeOut = New Collection
    Dim rIn As Long
    Dim nRisolti As Long

    Dim nEsclusiFattura As Long
    For rIn = 1 To UBound(arrDoc, 1)
        ' 21/12/2026: salta le righe gia' convertite in fattura definitiva
        ' (MVCLADOC <> "DI") - vedi nota sopra: non servono al matching e
        ' il loro MVNUMDOC e' stato rinumerato da Infinity, quindi
        ' entrerebbe in conflitto con un Document id reale di Base TP.
        If Trim$(CStr(arrDoc(rIn, COLDOC_MVCLADOC))) <> CFG_MVCLADOC Then
            nEsclusiFattura = nEsclusiFattura + 1
            GoTo RigaDocSuccessiva
        End If

        ' 22/12/2026 (hallazgo #38): MVCODCON -> (Mappature) -> VAT ->
        ' (Base TP) -> Contact id. Antes se iba directo de MVCODCON a
        ' Contact id via AN__NOTE; ahora el VAT es el unico puente entre
        ' los dos lados, igual que en el matching de empresas/personas.
        Dim mvCodCon As String
        mvCodCon = Trim$(CStr(arrDoc(rIn, COLDOC_MVCODCON)))
        Dim trovato As Boolean
        trovato = False
        Dim contactId As String, contactName As String, contactVat As String
        contactId = "": contactName = "": contactVat = ""
        If Len(mvCodCon) > 0 Then
            Dim kCodice As String
            kCodice = LCase$(NormalizzaCodiceConto(mvCodCon))
            If dizCodice.Exists(kCodice) Then
                Dim infoCliente As Variant
                infoCliente = dizCodice(kCodice)
                contactName = CStr(infoCliente(0))
                contactVat = CStr(infoCliente(1))
                If Len(contactVat) > 0 Then
                    Dim kVatDoc As String
                    kVatDoc = LCase$(NormalizzaPartitaIva(contactVat))
                    If Len(kVatDoc) > 0 And dizVatContactId.Exists(kVatDoc) Then
                        contactId = CStr(dizVatContactId(kVatDoc))
                        trovato = True
                    End If
                Else
                    ' 23/12/2026 (hallazgo #43): "Contact VAT number" vuoto
                    ' per questo rapporto (tipico di una Persona in
                    ' compra diretta senza VAT/CF reale) - il ponte VAT
                    ' non e' possibile, si usa come fallback il Contact
                    ' id estratto da AN__NOTE nella stessa riga di
                    ' "Mappature" (vedi CaricaMappaturaPerCodice). Se
                    ' contactVat E' valorizzato ma non si trova in Base
                    ' TP, NON si ricade su AN__NOTE: resta "non risolto",
                    ' invariato rispetto al hallazgo #38.
                    Dim contactIdNota As String
                    contactIdNota = CStr(infoCliente(2))
                    If Len(contactIdNota) > 0 Then
                        contactId = contactIdNota
                        trovato = True
                    End If
                End If
            End If
        End If

        Dim contactIdChiave As String
        If trovato Then
            contactIdChiave = contactId
            nRisolti = nRisolti + 1
        Else
            contactIdChiave = "?" & mvCodCon   ' fallback: MVCODCON grezzo, marcato "?" - non e' un vero Contact id
        End If

        Dim rigaArr(1 To COL_ULTIMO_CAMPO_INFINITY) As Variant
        Dim docId As String
        docId = NormalizzaIdDocumento(Trim$(CStr(arrDoc(rIn, COLDOC_MVNUMDOC))))
        rigaArr(1) = docId & "|" & contactIdChiave
        rigaArr(2) = docId
        rigaArr(3) = DataDocumentoConsolidata(arrDoc(rIn, COLDOC_MVDATDOC))
        rigaArr(4) = arrDoc(rIn, COLDOC_MVCODVAL)
        rigaArr(5) = arrDoc(rIn, COLDOC_MVPREZZO)
        rigaArr(6) = contactIdChiave
        rigaArr(7) = contactName
        ' 16/12/2026: "Contact country" (8) e "Sales type" (10) non
        ' esistono lato Infinity - restano vuoti quando si ricostruisce
        ' "Base Consolidata" dai documenti gia' presenti in Infinity
        ' (vedi anche il confronto in Analizza, che salta questi 2 campi
        ' per lo stesso motivo). PENDENTE: da rivedere se in futuro si
        ' decide di derivare "Sales type" da qualche altro dato Infinity.
        rigaArr(8) = ""
        rigaArr(9) = contactVat
        rigaArr(10) = ""
        Dim tripName As String, bookingNr As String
        SpezzaDesart CStr(arrDoc(rIn, COLDOC_MVDESART)), tripName, bookingNr
        rigaArr(11) = tripName
        rigaArr(12) = bookingNr
        rigaArr(COL_CODICE_IVA_CONSOLIDATA) = arrDoc(rIn, COLDOC_MVCODIVA)

        ' Colonne 12-36: TUTTI i 25 campi grezzi ricevuti da Infinity per
        ' questo documento, nello stesso ordine di CampiTabularDocumenti.
        Dim cCampo As Long
        For cCampo = 1 To N_CAMPI_DOCUMENTI_INFINITY
            rigaArr(COL_CODICE_IVA_CONSOLIDATA + cCampo) = arrDoc(rIn, cCampo)
        Next cCampo

        righeOut.Add rigaArr
RigaDocSuccessiva:
    Next rIn

    If righeOut.Count > 0 Then
        Dim arrFinal() As Variant
        ReDim arrFinal(1 To righeOut.Count, 1 To COL_ULTIMO_CAMPO_INFINITY)
        Dim rr As Long, cc As Long, itemArr As Variant
        rr = 0
        For Each itemArr In righeOut
            rr = rr + 1
            For cc = 1 To COL_ULTIMO_CAMPO_INFINITY
                arrFinal(rr, cc) = itemArr(cc)
            Next cc
        Next itemArr
        Foglio5.Range(Foglio5.Cells(2, 1), Foglio5.Cells(1 + righeOut.Count, COL_ULTIMO_CAMPO_INFINITY)).Value = arrFinal
    End If

    RegistraLog "Log Lettura Documenti", "", "zsys_qelenco_documenti_webservices_TabularQuery", "-", "-", "-", "-", "-", "OK", UBound(arrDoc, 1) & " documenti ricevuti da Infinity, " & righeOut.Count & " scritti in 'Base Consolidata' (" & nRisolti & " con Contact id risolto, " & (righeOut.Count - nRisolti) & " con MVCODCON non mappato/VAT non risolto in Base TP - Contact id di fallback '?MVCODCON'; " & nEsclusiFattura & " esclusi perche' gia' convertiti in fattura definitiva, MVCLADOC<>'DI')."
    RicostruisciBaseConsolidataDaInfinity = righeOut.Count
    Exit Function

ErroreInfinityDoc:
    Application.StatusBar = False
    RegistraLog "Log Lettura Documenti", "", "zsys_qelenco_documenti_webservices_TabularQuery", "-", "-", "-", "-", "-", "ERRORE", Err.Description
    RicostruisciBaseConsolidataDaInfinity = -1
End Function

' Rimuove, se presente, il prefisso alfabetico di nazione (2 lettere, es.
' "IT") da una Partita IVA, SOLO se il resto e' interamente numerico -
' stesso criterio di EstraiNazioneDaCodice in Modulo3_NuoveAziende.bas.
' Necessario perche' il campo COIVA pubblicato da Infinity in "Mappature"
' arriva SENZA il prefisso di nazione (es. "2345678901"), mentre "Contact
' VAT number" in Base TP/TravelSpirit lo porta (es. "IT02345678901") - bug
' confermato in test il 14/12/2026: 5 documenti di clienti aziendali gia'
' mappati (Alpha Viaggi/Beta Turismo) venivano scartati da Carica come
' "cliente non mappato" perche' TrovaMappatura cercava "it02345678901" in
' un dizionario indicizzato per "2345678901" (nessuna corrispondenza).
'
' 14/12/2026 (5b): rimossi anche gli zeri iniziali dal resto numerico -
' COIVA pubblicato da Infinity e' un valore NUMERICO (es. 2345678901,
' senza lo zero iniziale eventualmente presente nella Partita IVA reale),
' mentre il semplice taglio del prefisso "IT" da "IT02345678901" dava
' "02345678901" (con lo zero) - ancora nessuna corrispondenza. Bug
' confermato in un secondo test lo stesso giorno, con la funzione gia'
' corretta per il prefisso ma non ancora per lo zero iniziale.
' 21/12/2026: aggiunto caso speciale Austria - vedi nota dentro la
' funzione. Stessa logica/stesso bug presenti anche in
' EstraiNazioneDaCodice (Modulo3_NuoveAziende.bas): tenere allineate le
' due funzioni se il formato cambia.
' 22/12/2026: reescrita de forma GENERICA, reemplazando los parches
' puntuales por pais (caso general numerico + caso especial Austria
' "AT"+"U") que se iban acumulando uno por uno. Regla general:
'   1. Se descartan TODAS las letras iniciales de la cadena (no solo las
'      2 del prefijo de pais - cubre tambien letras fijas del formato
'      nacional pegadas al prefijo, como la "U" austriaca en "ATU########").
'   2. Del resto (desde el primer caracter no-letra hasta el final):
'      - si es ENTERAMENTE numerico, se le quitan los ceros a la
'        izquierda (Infinity guarda COIVA como NUMERO en ese caso, y
'        pierde los ceros - mismo criterio que NormalizzaCodiceConto,
'        hallazgo #10).
'      - si tiene alguna letra en el medio (ej. sufijo holandes
'        "008766393B01"), se deja intacto, CEROS INCLUIDOS: Infinity
'        guarda ese valor como TEXTO en ese caso, y conserva los ceros
'        tal cual se cargo - confirmado contra Mappature real (SNP
'        Natuurreizen bv, COIVA="008766393B01").
' BUG historico que motivo esto (21/12/2026): el caso especial de arriba
' solo cubria Austria; un VAT holandes ("NL008766393B01") no coincidia
' con ningun caso y quedaba sin normalizar, haciendo que un cliente ya
' mapeado apareciera como "nuevo" en "Nuove aziende e persone" (mismo
' sintoma que el caso Leonardo/ASI Reisen del hallazgo #35, pais
' distinto). Ver hallazgo #37 en hallazgos-desarrollo.md.
' Gemela: EstraiNazioneDaCodice (Modulo3_NuoveAziende.bas) - mismo
' criterio de "saltar todas las letras iniciales", sin el paso de
' ceros (no aplica en ese contexto). Mantener alineadas si cambia el
' formato.
Private Function NormalizzaPartitaIva(ByVal vat As String) As String
    Dim s As String
    s = Trim$(vat)
    If Len(s) >= 3 Then
        Dim prefisso As String
        prefisso = UCase$(Left$(s, 2))
        If prefisso Like "[A-Z][A-Z]" Then
            Dim i As Long
            i = 1
            Do While i <= Len(s) And Mid$(s, i, 1) Like "[A-Za-z]"
                i = i + 1
            Loop
            If i > 1 And i <= Len(s) Then
                Dim resto As String
                resto = Mid$(s, i)
                If resto Like String$(Len(resto), "#") Then
                    Do While Len(resto) > 1 And Left$(resto, 1) = "0"
                        resto = Mid$(resto, 2)
                    Loop
                End If
                NormalizzaPartitaIva = resto
                Exit Function
            End If
        End If
    End If
    NormalizzaPartitaIva = s
End Function

' 22/12/2026 (hallazgo #38): reescrita - UNICA forma de matching es
' Contact VAT number (del documento/fila de Base TP) contra COIVA/
' COFISCALCODE (Mappature), normalizado con NormalizzaPartitaIva. Se
' elimina el fallback por Contact id/AN__NOTE: si no hay VAT en la fila,
' o el VAT normalizado no se encuentra en "Mappature", se considera
' SIEMPRE cliente/documento nuevo - sin excepcion ni reintento por
' Contact id. Decision del usuario: desde que "Contact VAT number" en
' Base TP dejo de ser un placeholder vacio (hallazgo #36), esta es la
' unica fuente de verdad para decidir si una empresa/persona ya existe.
Private Function TrovaMappatura(vat As String, dizPerVat As Object, ByRef infoOut As Variant, Optional dizPerNota As Object, Optional contactId As String = "") As Boolean
    Dim vatTrim As String
    vatTrim = NormalizzaPartitaIva(vat)
    If Len(vatTrim) > 0 Then
        Dim kVat As String
        kVat = LCase$(vatTrim)
        If dizPerVat.Exists(kVat) Then
            infoOut = dizPerVat(kVat)
            TrovaMappatura = True
            Exit Function
        End If
    End If

    ' 23/12/2026 (hallazgo #43): fallback SOLO quando "Contact VAT number"
    ' di Base TP e' vuoto (vatTrim = ""). Se il VAT e' valorizzato ma non
    ' trovato in Mappature, NON si tenta AN__NOTE: resta "non mappato",
    ' esattamente come deciso nel hallazgo #38.
    If Len(vatTrim) = 0 And Not dizPerNota Is Nothing And Len(Trim$(contactId)) > 0 Then
        Dim kId As String
        kId = LCase$(Trim$(contactId))
        If dizPerNota.Exists(kId) Then
            infoOut = dizPerNota(kId)
            TrovaMappatura = True
            Exit Function
        End If
    End If

    TrovaMappatura = False
End Function

' Ritorna True se la mappatura ha il codice obbligatorio per generare il
' documento (Codice Cliente). Il Codice IVA (a livello di documento, non
' di mappatura) si valida a parte in Carica.
Private Function MappaturaCompleta(info As Variant) As Boolean
    ' Solo il Codice Cliente (ANCODICE, indice 0) e davvero bloccante: senza di
    ' quello non sappiamo a chi intestare il documento. Conto Contabile Ricavo
    ' (indice 2) e Codice Pagamento (indice 3), se Infinity non li ha ancora
    ' valorizzati, vengono sostituiti con un default ragionevole da
    ' ApplicaDefaultMappatura (vedi sotto) PRIMA di arrivare qui - vedi nota
    ' 14/12/2026: il Conto Contabile Ricavo (MVCONTRO) lato Infinity si calcola
    ' come MAX sui documenti GIA ESISTENTI del cliente, quindi per un cliente
    ' appena creato (0 documenti) sarebbe sempre vuoto - bloccare su quello
    ' impedirebbe per sempre il primo documento di qualunque cliente nuovo.
    If Len(Trim$(CStr(info(0)))) = 0 Or Trim$(CStr(info(0))) = PLACEHOLDER_MAPPATURA Then
        MappaturaCompleta = False
    Else
        MappaturaCompleta = True
    End If
End Function

' Applica un default locale (NON scritto in 'Mappature', solo usato per
' generare il documento corrente) a Conto Contabile Ricavo/Codice Pagamento
' quando Infinity non li ha ancora valorizzati per questo rapporto (tipico di
' un cliente appena onboardato, prima del suo primo documento). Il Codice
' Cliente (indice 0) non si tocca mai qui.
Private Function ApplicaDefaultMappatura(info As Variant) As Variant
    Dim infoOut(0 To 3) As Variant
    infoOut(0) = info(0)
    infoOut(1) = info(1)
    If Len(Trim$(CStr(info(2)))) = 0 Then
        infoOut(2) = CONTO_RICAVO_DEFAULT_MAPPATURA
    Else
        infoOut(2) = info(2)
    End If
    If Len(Trim$(CStr(info(3)))) = 0 Then
        infoOut(3) = CODICE_PAGAMENTO_DEFAULT_MAPPATURA
    Else
        infoOut(3) = info(3)
    End If
    ApplicaDefaultMappatura = infoOut
End Function

Sub Carica()
    ResetCacheColonne
    Dim colDocId As Long, colContactName As Long
    colDocId = TrovaCol(Foglio4, KEY_HEADER_1)
    colContactName = TrovaCol(Foglio4, KEY_HEADER_2)

    Dim cartella As String
    cartella = Environ$("USERPROFILE") & Application.PathSeparator & CFG_SOTTOCARTELLA_OUTPUT
    If Right$(cartella, 1) <> Application.PathSeparator Then cartella = cartella & Application.PathSeparator

    If Len(Dir$(cartella, vbDirectory)) = 0 Then
        MsgBox "La cartella configurata per gli XML non esiste su questo computer:" & vbCrLf & vbCrLf & _
               cartella & vbCrLf & vbCrLf & _
               "Probabile causa: OneDrive non e' sincronizzato (o sincronizzato con un altro utente/percorso) su questa macchina." & vbCrLf & _
               "Verifica la sincronizzazione di OneDrive, poi riprova. Operazione annullata, nessun file e' stato generato.", vbCritical
        Exit Sub
    End If

    On Error GoTo PuliziaCarica
    ModoVeloce True

    Dim xmlDoc As String
    xmlDoc = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_DOCUMENTI applicationId=""ZS001"">" & vbCrLf

    ' Gli incassi (ZSYS_INCASSI) NON si generano da qui: amministrazione
    ' li gestisce con un flusso di lavoro separato.

    Dim dizPerVat As Object, dizPerNota As Object
    CaricaMappature dizPerVat, dizPerNota

    Dim nDocumenti As Long
    Dim nSaltatiNuovi As Long, nSaltatiMod As Long

    ' =============== 1) BASE NUOVI: righe marcate "Caricare" ===============
    Dim colCaricare As Long
    colCaricare = 1
    Dim lastRowNuovi As Long: lastRowNuovi = UltimaRiga(Foglio2)
    Dim r As Long
    Dim righeDaCancellareNuovi As Object: Set righeDaCancellareNuovi = CreateObject("Scripting.Dictionary")

    If lastRowNuovi >= 2 Then
        For r = 2 To lastRowNuovi
            If LCase$(Trim$(CStr(Foglio2.Cells(r, colCaricare).Value))) = "caricare" Then
                Dim contactIdNuovo As String, vatNuovo As String
                Dim infoNuovo As Variant, trovatoNuovo As Boolean
                contactIdNuovo = CStr(ValoreHeader(Foglio2, r, OFFSET_NUOVI, KEY_HEADER_CLIENTE))
                vatNuovo = CStr(ValoreHeader(Foglio2, r, OFFSET_NUOVI, HEADER_CONTACT_VAT))
                trovatoNuovo = TrovaMappatura(vatNuovo, dizPerVat, infoNuovo, dizPerNota, contactIdNuovo)
                If trovatoNuovo Then infoNuovo = ApplicaDefaultMappatura(infoNuovo)

                Dim codIvaDocNuovo As String
                codIvaDocNuovo = Trim$(CStr(Foglio2.Cells(r, COL_CODICE_IVA_NUOVI).Value))

                If Not trovatoNuovo Then
                    nSaltatiNuovi = nSaltatiNuovi + 1
                ElseIf Not MappaturaCompleta(infoNuovo) Then
                    nSaltatiNuovi = nSaltatiNuovi + 1
                ElseIf Len(codIvaDocNuovo) = 0 Then
                    nSaltatiNuovi = nSaltatiNuovi + 1
                Else
                    xmlDoc = xmlDoc & XmlAddDocumento(Foglio2, r, OFFSET_NUOVI, "Add_", infoNuovo, codIvaDocNuovo, contactIdNuovo)
                    nDocumenti = nDocumenti + 1
                    righeDaCancellareNuovi.Add r, True
                End If
            End If
        Next r
    End If

    ' =============== 2) BASE MODIFICHE: righe "Modificata" marcate "Si" ===============
    Dim colCaricaMod As Long, colVersione As Long
    colCaricaMod = 1: colVersione = 2
    Dim lastRowMod As Long: lastRowMod = UltimaRiga(Foglio3)
    Dim righeDaCancellareMod As Object: Set righeDaCancellareMod = CreateObject("Scripting.Dictionary")

    If lastRowMod >= 2 Then
        For r = 2 To lastRowMod
            If Trim$(CStr(Foglio3.Cells(r, colVersione).Value)) = "Modificata" Then
                If LCase$(Trim$(CStr(Foglio3.Cells(r, colCaricaMod).Value))) = "si" Then
                    Dim contactIdMod As String, vatMod As String
                    Dim infoMod As Variant, trovatoMod As Boolean
                    contactIdMod = CStr(ValoreHeader(Foglio3, r, OFFSET_MODIFICHE, KEY_HEADER_CLIENTE))
                    vatMod = CStr(ValoreHeader(Foglio3, r, OFFSET_MODIFICHE, HEADER_CONTACT_VAT))
                    trovatoMod = TrovaMappatura(vatMod, dizPerVat, infoMod, dizPerNota, contactIdMod)
                    If trovatoMod Then infoMod = ApplicaDefaultMappatura(infoMod)

                    Dim codIvaDocMod As String
                    codIvaDocMod = Trim$(CStr(Foglio3.Cells(r, COL_CODICE_IVA_MODIFICHE).Value))

                    If Not trovatoMod Then
                        nSaltatiMod = nSaltatiMod + 1
                    ElseIf Not MappaturaCompleta(infoMod) Then
                        nSaltatiMod = nSaltatiMod + 1
                    ElseIf Len(codIvaDocMod) = 0 Then
                        nSaltatiMod = nSaltatiMod + 1
                    Else
                        ' 16/12/2026 - Zucchetti (Andrea Gaggelli, mail 16/12 09:23) ha
                        ' confermato che per aggiornare un documento gia' importato NON si
                        ' usa Update_ZSYS_DOCUMENTI (che richiede l'attributo "action" su
                        ' BO_ZSYS_DOCUMENTI_d, non ancora implementato - avrebbe dato errore
                        ' XSD cvc-complex-type.4): basta reinviare Add_ZSYS_DOCUMENTI con lo
                        ' STESSO MVSERIAL_K (Document id) del documento da aggiornare.
                        xmlDoc = xmlDoc & XmlAddDocumento(Foglio3, r, OFFSET_MODIFICHE, "Add_", infoMod, codIvaDocMod, contactIdMod)
                        nDocumenti = nDocumenti + 1
                        righeDaCancellareMod.Add r, True
                        If r - 1 >= 2 Then righeDaCancellareMod.Add r - 1, True
                    End If
                End If
            End If
        Next r
    End If

    If nDocumenti = 0 Then
        ModoVeloce False
        If nSaltatiNuovi + nSaltatiMod > 0 Then
            MsgBox "Nessun documento caricato: le " & (nSaltatiNuovi + nSaltatiMod) & _
                   " righe marcate non hanno (ancora) una mappatura cliente completa, o manca il Codice IVA del documento.", vbExclamation
        Else
            MsgBox "Nessuna riga marcata 'Caricare' / 'Si'. Niente da caricare.", vbExclamation
        End If
        Exit Sub
    End If

    xmlDoc = xmlDoc & "</ZSYS_DOCUMENTI>"

    Dim ts As String
    ts = Format(Now, "yyyymmdd_hhmmss")
    ScriviFile cartella & "ZSYS_DOCUMENTI_" & ts & ".xml", xmlDoc

    CancellaRigheSegnate Foglio2, righeDaCancellareNuovi
    CancellaRigheSegnate Foglio3, righeDaCancellareMod

    Foglio1.Range("H19").Value = "0 nuovi / 0 modifiche"

    ModoVeloce False

    Dim msgSaltati As String
    If nSaltatiNuovi + nSaltatiMod > 0 Then
        msgSaltati = vbCrLf & vbCrLf & "ATTENZIONE: " & (nSaltatiNuovi + nSaltatiMod) & _
            " righe NON sono state caricate (clienti senza mappatura completa, o Codice IVA del documento vuoto) " & _
            "e sono rimaste in Base Nuovi/Modifiche in attesa."
    End If

    MsgBox "Caricamento completato:" & vbCrLf & _
           "Documenti generati: " & nDocumenti & " (XML in " & cartella & ")" & vbCrLf & _
           "'Base Consolidata' si aggiorna da Infinity: esegui 'Aggiorna' per vederli riflessi li'." & _
           msgSaltati, vbInformation

    ' 15/12/2026: flusso visivo "pokayoke" (Modulo7_FlussoVisivo.bas) -
    ' dopo "Carica" (generazione XML), il prossimo passo e' "Invia a
    ' Infinity".
    ImpostaPassoFlusso 5
    Exit Sub

PuliziaCarica:
    ModoVeloce False
    MsgBox "Si e' verificato un errore durante il caricamento: " & Err.Description, vbCritical
End Sub

' 21/12/2026 - BUG CRITICO TROVATO E RISOLTO (stessa famiglia del
' hallazgo #27, ma qui mai corretto finora): ValoreHeader calcolava la
' colonna da leggere in Base Nuovi/Modifiche come
' "TrovaCol(Foglio4, headerName) + offset" - cioe' usava la posizione
' FISICA dell'header in Base TP. Ma "Analizza" scrive Base Nuovi/
' Modifiche sempre nell'ORDINE UFFICIALE fisso (1 Document id ... 9
' Sales type, 10 Trip name, 11 Booking Nr. - vedi NomeColonnaDatiTP),
' NON nell'ordine fisico di Base TP. Nel workbook reale, "Address"/"CAP"
' sono fisicamente inserite tra "Contact VAT number" e "Sales type" -
' quindi TrovaCol(Foglio4,"Trip name") restituiva 12 (posizione fisica)
' invece di 10 (indice ufficiale), e ValoreHeader finiva per leggere
' colonne sbagliate (confermato: leggeva il Codice IVA documento al
' posto di "Trip name", producendo il valore "74 - Booking" segnalato
' dall'utente - "74" era il Codice IVA, non un Trip name). Fix: nuova
' funzione IndiceUfficialeDatiTP (inversa di NomeColonnaDatiTP) sostituisce
' del tutto TrovaCol(Foglio4, ...) - non dipende piu' in alcun modo
' dall'ordine fisico delle colonne in Base TP.
Private Function IndiceUfficialeDatiTP(ByVal headerName As String) As Long
    Dim i As Long
    For i = 1 To N_DATA_COLS
        If NomeColonnaDatiTP(i) = headerName Then
            IndiceUfficialeDatiTP = i
            Exit Function
        End If
    Next i
    IndiceUfficialeDatiTP = 0
End Function

' Legge il valore di una colonna dati (per nome header "ufficiale", vedi
' NomeColonnaDatiTP) da una riga di Base Nuovi/Modifiche. Solo per le 11
' colonne che vengono da Base TP - il Codice IVA documento-livello si
' legge per posizione fissa (COL_CODICE_IVA_*), non ha un header.
Private Function ValoreHeader(ws As Worksheet, r As Long, offset As Long, headerName As String) As Variant
    Dim idxUfficiale As Long
    idxUfficiale = IndiceUfficialeDatiTP(headerName)
    If idxUfficiale = 0 Then
        ValoreHeader = ""
    Else
        ValoreHeader = ws.Cells(r, idxUfficiale + offset).Value
    End If
End Function

' Formatta un numero per l'XML SOAP, indipendentemente da quale sia il
' separatore decimale usato nel dato di origine (punto o virgola) e senza
' assumere a priori una convenzione.
'
' 14/12/2026: PRIMA questa funzione eliminava SEMPRE il "." (assumendo
' che fosse un separatore delle migliaia in stile europeo, es.
' "1.234,56") e poi convertiva la "," in ".". Questo rompeva qualunque
' importo che arrivasse gia' con il punto come separatore DECIMALE (es.
' "365.75", formato con cui TravelSpirit esporta i dati in "Base TP"):
' il punto veniva eliminato e "365.75" diventava "36575" (importo
' moltiplicato per 100) - bug confermato in test il 14/12/2026
' (MVPREZZO="36575.00" invece di "365.75" per il documento del cliente
' TP99104).
'
' Corretta per riconoscere da sola il formato, guardando quali separatori
' compaiono nella stringa:
'   - SOLO punto (es. "365.75", "1250.00")      -> gia' nel formato
'     giusto (punto decimale), non si tocca nulla.
'   - SOLO virgola (es. "365,75")                -> virgola e' il
'     separatore decimale (convenzione europea), si converte in punto.
'   - ENTRAMBI presenti (es. "1.234,56" oppure "1,234.56") -> l'ULTIMO
'     simbolo che compare nella stringa e' il separatore decimale,
'     l'altro e' il separatore delle migliaia e va eliminato.
Private Function NumeroSicuro(v As Variant) As Double
    Dim s As String
    s = Trim$(CStr(v))

    Dim posPunto As Long, posVirgola As Long
    posPunto = InStrRev(s, ".")
    posVirgola = InStrRev(s, ",")

    If posPunto > 0 And posVirgola > 0 Then
        If posPunto > posVirgola Then
            ' il punto e' l'ultimo simbolo -> e' il decimale, la virgola
            ' e' il separatore delle migliaia da eliminare
            s = Replace(s, ",", "")
        Else
            ' la virgola e' l'ultimo simbolo -> e' il decimale, il punto
            ' e' il separatore delle migliaia da eliminare
            s = Replace(s, ".", "")
            s = Replace(s, ",", ".")
        End If
    ElseIf posVirgola > 0 Then
        ' solo virgola: e' il separatore decimale (convenzione europea)
        s = Replace(s, ",", ".")
    End If
    ' solo punto, o nessun separatore: gia' nel formato giusto (punto
    ' decimale, o numero intero) - non si tocca nulla.

    ' 15/12/2026 (11): CDbl e' sensibile alla configurazione regionale di
    ' Windows (il carattere che CDbl considera decimale dipende dal
    ' Pannello di controllo - Impostazioni internazionali). Su una
    ' macchina con impostazioni europee/italiane (virgola decimale, punto
    ' delle migliaia), CDbl("180.00") interpreta il punto come separatore
    ' delle migliaia e restituisce 18000 invece di 180 - stesso sintomo
    ' gia' descritto nel bug del 14/12/2026 (4) ("365.75" diventava
    ' "36575.00"): quel fix aveva corretto la logica di quale simbolo
    ' trattare come decimale nella stringa, ma la conversione finale con
    ' CDbl restava comunque dipendente dalla lingua del computer. Val(),
    ' al contrario di CDbl(), interpreta SEMPRE il punto come separatore
    ' decimale, indipendentemente dalle impostazioni regionali - esattamente
    ' il formato che la stringa "s" ha gia' a questo punto della funzione.
    ' Bug confermato in test il 15/12/2026 (Total (excl. VAT) di "180.00"
    ' convertito scorrettamente, causando un falso positivo permanente nel
    ' confronto di Analizza - vedi nota (8e) sopra).
    On Error Resume Next
    NumeroSicuro = Val(s)
    On Error GoTo 0
End Function

Private Function FormatDataISO(v As Variant) As String
    On Error GoTo Fallback
    If Len(Trim$(CStr(v))) = 0 Then
        FormatDataISO = ""
    Else
        FormatDataISO = Format(CDate(v), "yyyy-mm-dd")
    End If
    Exit Function
Fallback:
    FormatDataISO = CStr(v)
End Function

' Parsing di una data in formato ISO "yyyy-mm-dd" con DateSerial (non
' CDate su stringa, che dipende dalle impostazioni regionali di Windows).
Private Function DataDaISO(ByVal iso As String) As Date
    Dim parti() As String
    parti = Split(iso, "-")
    DataDaISO = DateSerial(CInt(parti(0)), CInt(parti(1)), CInt(parti(2)))
End Function

' Formatta un importo per l'XML SOAP con PUNTO come separatore decimale
' SEMPRE, indipendentemente dalle impostazioni regionali di Windows
' (altrimenti su macchine con impostazioni italiane Format userebbe la
' virgola, e Infinity - che si aspetta il punto - leggerebbe 0).
Private Function ImportoXml(ByVal v As Double) As String
    Dim s As String
    s = Format(v, "0.00")
    s = Replace(s, ",", ".")
    ImportoXml = s
End Function

Private Function XmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    XmlEsc = s
End Function

' Accorcia un testo a un numero massimo di caratteri, usata per rispettare
' i limiti di lunghezza dello XSD (es. MVDESART, ZCPchar40) - aggiunta il
' 14/12/2026 (7), vedi nota in testa al modulo.
Private Function TroncaTesto(ByVal testo As String, ByVal maxLen As Long) As String
    If Len(testo) > maxLen Then
        TroncaTesto = Left$(testo, maxLen)
    Else
        TroncaTesto = testo
    End If
End Function

' Riempie con zeri iniziali il codice cliente INTERNO di Infinity (ANCODICE,
' letto da "Mappature" senza padding, es. "221") fino a
' LEN_CODICE_INTERNO_MVCODCON caratteri (es. "000000000000221"), formato
' richiesto da Zucchetti per MVCODCON dal 18/12/2026 (vedi nota in testa
' al modulo e in XmlAddDocumento). Se il valore e' piu' lungo del
' limite (caso anomalo, non dovrebbe succedere) viene restituito cosi'
' com'e', senza troncarlo, per non corrompere silenziosamente un codice
' cliente valido.
Private Function PadCodiceInterno(ByVal codice As String) As String
    Dim t As String
    t = Trim$(codice)
    If Len(t) < LEN_CODICE_INTERNO_MVCODCON Then
        PadCodiceInterno = String$(LEN_CODICE_INTERNO_MVCODCON - Len(t), "0") & t
    Else
        PadCodiceInterno = t
    End If
End Function

' Costruisce il blocco Add_ZSYS_DOCUMENTI / Update_ZSYS_DOCUMENTI per una
' riga di Base Nuovi o Base Modifiche.
' 'info' = Array(codCliente_interno[non piu' usato per MVCODCON, vedi
'          sotto - resta solo per Conto/Codice Pagamento], codIva_mapatura
'          [non usato], conto, codPag)
' 'codIva' = Codice IVA A LIVELLO DI DOCUMENTO (colonna COL_CODICE_IVA_*),
'            quello che va nel XML.
' 'contactIdRiga' = Contact id TravelSpirit della riga (Base Nuovi/
'            Modifiche) - non piu' usato per MVCODCON dal 18/12/2026 (vedi
'            sotto), mantenuto nella firma solo per non toccare le 2 call
'            site in Analizza/Carica.
'
' 14/12/2026 - risposta Zucchetti (Andrea Gaggelli, 14:36): MVCODCON
' doveva riportare il codice ESTERNO del cliente (es. "TP98001"), non il
' codice interno Infinity letto da "Mappature" - l'errore 305 "non
' presente in archivio... tabella CONTI" veniva da un uso scorretto del
' codice interno non formattato. QUESTA REGOLA E' STATA SOSTITUITA IL
' 18/12/2026 (vedi nota sotto): non vale piu'.
'
' 18/12/2026 - Zucchetti ha modificato Add_/Update_ZSYS_DOCUMENTI: ora
' MVCODCON deve riportare il codice INTERNO di Infinity (quello letto da
' "Mappature", info(0) = ANCODICE), riempito con zeri iniziali fino a
' LEN_CODICE_INTERNO_MVCODCON (15) caratteri. Questo risolve alla radice
' l'errore 305 per i ~300 clienti "storici" mai passati da "Carica nuove
' aziende e persone" (il workaround manuale cliente-per-cliente, vedi
' hallazgo #29, non e' piu' necessario). Il codice ESTERNO ("TP" &
' contactId) ora da' errore 450 "Intestatario inesistente o obsoleto" -
' NON va piu' usato in MVCODCON.
'
' 14/12/2026 (6): ordine dei campi dentro ZSYS_DOCUMENTI_d corretto per
' rispettare la xs:sequence di ZSYS_DOCUMENTI.xsd (vedi nota in testa al
' modulo) - CPROWNUM_K, MVCODICE, MVDESART, MVNUMRIF_K, MVCODIVA,
' MVPREZZO, MVSCONT1, MVSCONT2, MVCONTRO, saltando gli elementi opzionali
' non valorizzati.
'
' 14/12/2026 (7): MVDESART troncato a MAX_LEN_MVDESART (40) caratteri
' prima di scriverlo - vedi nota in testa al modulo.
Private Function XmlAddDocumento(ws As Worksheet, r As Long, offset As Long, azione As String, info As Variant, codIva As String, contactIdRiga As String) As String
    Dim docId As String, docDate As String, valuta As String, importoTot As String
    Dim nomeAzienda As String, tripName As String, bookingNr As String
    docId = CStr(ValoreHeader(ws, r, offset, "Document id"))
    docDate = FormatDataISO(ValoreHeader(ws, r, offset, "Document date"))
    valuta = CStr(ValoreHeader(ws, r, offset, "Document currency"))
    importoTot = ImportoXml(NumeroSicuro(ValoreHeader(ws, r, offset, "Total (excl. VAT)")))
    nomeAzienda = CStr(ValoreHeader(ws, r, offset, "Contact name"))
    tripName = CStr(ValoreHeader(ws, r, offset, "Trip name"))
    bookingNr = CStr(ValoreHeader(ws, r, offset, "Booking Nr. (order_number)"))

    Dim conto As String, codPag As String
    conto = info(2): codPag = info(3)

    ' MVCODCON = codice INTERNO di Infinity letto da "Mappature" (info(0),
    ' ANCODICE), riempito con zeri iniziali a LEN_CODICE_INTERNO_MVCODCON
    ' caratteri - vedi nota 18/12/2026 sopra. Sostituisce il vecchio
    ' codice ESTERNO ("TP" & Contact id, fix 14/12/2026).
    Dim codCliente As String
    codCliente = PadCodiceInterno(CStr(info(0)))

    ' Competenza IVA (MVDATCIV) = Data di registrazione + 1 mese, solo se
    ' il Causale e' PREF7 (DateAdd gestisce correttamente i mesi corti:
    ' 31/01 -> 28/02 o 29/02, mai 03/03).
    Dim dataCompetenzaIva As String
    If CFG_MVTIPDOC = "PREF7" And Len(docDate) > 0 Then
        dataCompetenzaIva = Format(DateAdd("m", 1, DataDaISO(docDate)), "yyyy-mm-dd")
    Else
        dataCompetenzaIva = docDate
    End If

    ' 21/12/2026 - ridefiniti MVDESART/MVDESSUP su richiesta dell'utente,
    ' confrontando con un documento reale gia' importato in Infinity (non
    ' da questo strumento): MVDESART porta solo "Booking " & numero TP
    ' (colonna M di "Base TP", "Booking Nr. (order_number)"), MVDESSUP
    ' porta il nome/codice prodotto (colonna L di "Base TP", "Trip name" -
    ' nome storico della colonna, il contenuto reale e' il prodotto, es.
    ' "MLSW010 Malta & Gozo Coastal Trail 8d"). Prima di questo fix
    ' MVDESART era tripName & " - Booking " & bookingNr e MVDESSUP non
    ' veniva mai scritto.
    ' MVDESART troncato a MAX_LEN_MVDESART caratteri (vedi nota
    ' 14/12/2026 (7) in testa al modulo): un numero TP lungo non deve
    ' piu' invalidare l'intero file XML.
    Dim desart As String, dessup As String
    desart = TroncaTesto("Booking " & XmlEsc(bookingNr), MAX_LEN_MVDESART)
    dessup = XmlEsc(tripName)

    Dim s As String
    s = s & "  <!-- cliente: " & XmlEsc(nomeAzienda) & " -->" & vbCrLf
    s = s & "  <" & azione & "ZSYS_DOCUMENTI" & vbCrLf
    s = s & "      MVALFDOC=""" & CFG_MVALFDOC & """" & vbCrLf
    s = s & "      MVCLADOC=""" & CFG_MVCLADOC & """" & vbCrLf
    s = s & "      MVCODCON=""" & XmlEsc(codCliente) & """" & vbCrLf
    s = s & "      MVCODPAG=""" & XmlEsc(codPag) & """" & vbCrLf
    s = s & "      MVCODVAL=""" & XmlEsc(valuta) & """" & vbCrLf
    s = s & "      MVDATCIV=""" & dataCompetenzaIva & """" & vbCrLf
    s = s & "      MVDATDOC=""" & docDate & """" & vbCrLf
    s = s & "      MVDATREG=""" & docDate & """" & vbCrLf
    s = s & "      MVFLVEAC=""" & CFG_MVFLVEAC & """" & vbCrLf
    s = s & "      MVNUMDOC=""" & XmlEsc(docId) & """" & vbCrLf
    s = s & "      MVSERIAL_K=""" & XmlEsc(docId) & """" & vbCrLf
    s = s & "      MVTIPCON=""" & CFG_MVTIPCON & """" & vbCrLf
    s = s & "      MVTIPDOC=""" & CFG_MVTIPDOC & """" & vbCrLf
    s = s & "      MVTIPSOG=""" & CFG_MVTIPSOG & """" & vbCrLf
    s = s & "      MVFLPROV=""" & CFG_FLPROV_TEST & """" & vbCrLf
    s = s & "  >" & vbCrLf
    s = s & "      <BO_ZSYS_DOCUMENTI_d>" & vbCrLf
    s = s & "          <ZSYS_DOCUMENTI_d>" & vbCrLf
    s = s & "              <CPROWNUM_K>1</CPROWNUM_K>" & vbCrLf
    s = s & "              <MVCODICE>" & CFG_MVCODICE & "</MVCODICE>" & vbCrLf
    s = s & "              <MVDESART>" & desart & "</MVDESART>" & vbCrLf
    If Len(dessup) > 0 Then
        s = s & "              <MVDESSUP>" & dessup & "</MVDESSUP>" & vbCrLf
    End If
    s = s & "              <MVNUMRIF_K>-20</MVNUMRIF_K>" & vbCrLf
    s = s & "              <MVCODIVA>" & XmlEsc(codIva) & "</MVCODIVA>" & vbCrLf
    s = s & "              <MVPREZZO>" & importoTot & "</MVPREZZO>" & vbCrLf
    s = s & "              <MVSCONT1>0.00</MVSCONT1>" & vbCrLf
    s = s & "              <MVSCONT2>0.00</MVSCONT2>" & vbCrLf
    s = s & "              <MVCONTRO>" & XmlEsc(conto) & "</MVCONTRO>" & vbCrLf
    s = s & "          </ZSYS_DOCUMENTI_d>" & vbCrLf
    s = s & "      </BO_ZSYS_DOCUMENTI_d>" & vbCrLf
    s = s & "  </" & azione & "ZSYS_DOCUMENTI>" & vbCrLf

    XmlAddDocumento = s
End Function

Private Sub ScriviFile(percorso As String, contenuto As String)
    Dim f As Integer
    f = FreeFile
    Open percorso For Output As #f
    Print #f, contenuto
    Close #f
End Sub

' Cancella (svuota righe) dalla piu' in basso alla piu' in alto, cosi' non
' si sfasano gli indici man mano che si procede.
Private Sub CancellaRigheSegnate(ws As Worksheet, righe As Object)
    If righe.Count = 0 Then Exit Sub
    Dim arr() As Variant
    arr = righe.Keys
    Dim i As Long, j As Long, tmp As Variant
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) > arr(i) Then
                tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            End If
        Next j
    Next i
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = LBound(arr) To UBound(arr)
        ws.Rows(CLng(arr(i))).Delete
    Next i
End Sub
