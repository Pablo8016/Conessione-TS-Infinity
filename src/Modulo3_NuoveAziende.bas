Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Onboarding nuove aziende/persone
' (ZSYS_AZIENDE o ZSYS_PERSONE, + ZSYS_RAPPORTI)
' =====================================================================
' Gestisce il foglio "Nuove aziende e persone" (alimentato da Analizza,
' in Module1.bas, con i clienti TravelSpirit il cui "Contact id" non ha
' ancora corrispondenza in "Mappature").
'
' Aziende e Persone condividono la stessa tabella/chiave primaria
' (COCOMPANYID_K) lato Infinity: il campo COFORGIU (forma giuridica) le
' distingue. Regola di classificazione (AGGIORNATA 16/12/2026): la
' colonna "Tipo" di questo foglio arriva gia' decisa da Module1.bas/
' AggiornaNuoveAziende, in base alla colonna "Sales type" di Base TP
' ("agencia" -> Azienda/ZSYS_AZIENDE, "directa" -> Persona/ZSYS_PERSONE),
' NON PIU' in base a "Contact VAT number" vuoto/valorizzato come prima -
' questo modulo si limita a leggere "Tipo" cosi' com'e', non la calcola.
' Il modulo si dirama per "Tipo" quando costruisce le chiamate
' anagrafiche: righe "Azienda" -> Add_ZSYS_AZIENDE, righe "Persona" ->
' Add_ZSYS_PERSONE. ZSYS_RAPPORTI (il "rapporto cliente") resta UNICO per
' entrambi i tipi.
'
' 16/12/2026: "Nuove aziende e persone" ha una nuova colonna 18 "Contact
' country" (vedi COL_CONTACT_COUNTRY sotto), popolata da Module1.bas con
' il codice ISO a 2 lettere ricevuto da Base TP.
'
' 16/12/2026 (pomeriggio) - RISOLTO il PENDENTE sopra: regola definita
' con l'utente per indirizzo/CAP/provincia di sede (OFADDRESS/OFCAP/
' OFPROV dentro BO_ZSYS_AZIENDE_00005/BO_ZSYS_PERSONE_00005), basata su
' "Contact country":
'   - La colonna H di questo foglio, storicamente "Localita'" (mappata a
'     OFLOCAL), e' RIUSATA come "Direccion": testo libero dell'indirizzo
'     completo, precompilato da Module1.bas dalla nuova colonna "Address"
'     di Base TP (quando il Power Query dell'utente la valorizza), ed
'     editabile dall'utente prima di "Caricare". NON e' piu' il nome di
'     una citta': il suo contenuto va interamente in OFADDRESS, non in
'     OFLOCAL (vedi XmlAddAzienda/XmlAddPersona). OFLOCAL, non avendo un
'     dato di citta' reale, resta fisso a "N/D" (LOCALITA_FALLBACK).
'   - Nuova colonna 19 "CAP" (vedi COL_CAP sotto), precompilata da
'     Module1.bas dalla nuova colonna "CAP" di Base TP, editabile.
'   - Se "Contact country" (colonna 18) = "IT": OFADDRESS = contenuto di
'     "Direccion" (puo' restare vuoto: in tal caso l'utente deve
'     completarlo a mano prima di "Caricare", non c'e' un default
'     automatico per i clienti italiani); OFCAP = contenuto di "CAP"
'     (puo' restare vuoto); OFPROV NON si invia (non abbiamo ancora un
'     dato di provincia strutturato - PENDENTE per una fase futura).
'   - Se "Contact country" <> "IT" (estero): OFADDRESS = contenuto di
'     "Direccion" se presente, altrimenti il letterale fisso "Street X";
'     OFCAP = SEMPRE "00000" (si ignora il contenuto della colonna "CAP",
'     che per l'estero non viene valorizzata); OFPROV = SEMPRE "EE".
' Vedi MappaNazioneIso3/EstraiNazioneDaCodice per OFNATION, invariato.
'
' Chiave di abbinamento TravelSpirit <-> Infinity: il "Contact id" di
' TravelSpirit viene scritto in COTITLEADD (solo Aziende) e, per
' entrambi i tipi, dentro COCOMPANYID_K (prefisso "TP") e in AN__NOTE sul
' rapporto (formato "TravelSpirit: <Contact id>" - e' questo il campo che
' Module1.bas usa per ritrovare il cliente in "Mappature", per Aziende e
' Persone indifferentemente). Il rapporto porta anche CompanyId con lo
' stesso codice di ANCOMPANYID, cosi' Infinity recupera in modo univoco
' tutti i dati dell'anagrafica collegata (necessario perche' il tag
' "Descri" non bastava a distinguere gli omonimi, specie per le Persone).
'
' IMPORTANTE: il "Contact id" da scrivere in questo foglio e' il codice
' GREZZO di TravelSpirit (es. "99001"), SENZA il prefisso "TP" - e'
' questo modulo che lo aggiunge da solo (PREFISSO_CODICE) per costruire
' COCOMPANYID_K/ANCODICE_K/ecc. Se nella cella "Contact id" si scrive gia'
' "TP99001", il codice generato diventa "TPTP99001" (prefisso duplicato) -
' errore di dati confermato in test il 14/12/2026 (vedi "Log Nuove
' Aziende": COCOMPANYID_K="TPTP99003"/"TPTP99004").
'
' "Mappature" (Foglio6 in Module1.bas) e' uno specchio vivo dei dati
' Infinity: questo modulo non la legge mai direttamente, ma dal
' 14/12/2026 la fa aggiornare chiamando AggiornaMappatureDaInfinity
' (Module1.bas, resa Public) subito dopo un caricamento riuscito - vedi
' punto 2f sotto. Flusso:
'   1) L'utente rivede "Nuove aziende e persone": i campi tecnici (Tipo,
'      Forma giuridica, Codice fiscale, Partita IVA, Localita', Tipo
'      rapporto, Mastro/Categoria contabile, e per le Persone anche
'      Cognome/Nome) arrivano precompilati da Module1.bas, editabili.
'      I campi fiscali (Codice IVA, Conto Contabile Ricavo, Codice
'      Pagamento) hanno un default ma vanno rivisti per clienti UE/
'      extra-UE o pagamenti diversi.
'   2) CaricaNuoveAziende:
'        a) valida PRIMA di tutto (ValidaCampiObbligatori): se manca un
'           solo valore tra Codice IVA/Conto/Codice Pagamento su una riga
'           marcata "Caricare" (qualsiasi Tipo), o Cognome/Nome su una
'           riga "Persona", il processo si ferma senza contattare Infinity;
'        b) crea le aziende (ZSYS_AZIENDE) e le persone (ZSYS_PERSONE) con
'           UNA CHIAMATA SOAP SEPARATA PER OGNI RIGA (non piu' un unico
'           batch con tutte le righe insieme - vedi nota importante sotto);
'        c) per le righe la cui anagrafica e' andata a buon fine: crea il
'           relativo rapporto (ZSYS_RAPPORTI, incluso ANCODPAG - Codice
'           Pagamento, aggiunto il 14/12/2026 - vedi nota sotto), anche
'           qui con UNA chiamata SOAP per riga;
'        d) riga andata a buon fine su entrambi i passaggi -> rimossa dal
'           foglio;
'        e) riga fallita in un passaggio qualsiasi -> resta nel foglio con
'           l'errore in colonna "Stato", per correggere e ritentare;
'        f) (14/12/2026) se almeno una riga e' andata a buon fine in
'           entrambi i passaggi, chiama automaticamente
'           AggiornaMappatureDaInfinity (Module1.bas) per ripopolare
'           "Mappature" da Infinity, senza che l'utente debba premere
'           "Aggiorna" a mano - vedi messaggio finale.
'   3) L'utente esegue "Carica" + "InviaInfinity" per i documenti: a
'      questo punto "Mappature" e' gia' aggiornata dal passo 2f.
'
' *** PERCHE' UNA CHIAMATA SOAP PER RIGA (e non un unico batch con piu'
'     Add_ nello stesso XML) ***
' Bug confermato in test il 07/12/2026 (TEST_0712_01/TEST_0712_02):
' inviando 2 Add_ZSYS_AZIENDE nello STESSO batch/chiamata SOAP, Infinity
' ha risposto "finished" per entrambe (nessun "error" nel log di
' importazione: dal punto di vista del nostro codice erano due successi),
' ma ha assegnato ad entrambe lo STESSO COCOMPANYID interno
' (es. "000000000005546" per TP95001 e TP95002) - le ha fuse in un solo
' record fisico. Lo stesso e' successo nel batch ZSYS_RAPPORTI: entrambi
' i rapporti hanno ricevuto lo stesso ANCODICE (es. "000000000002613"),
' quindi il secondo AN__NOTE scritto ha sovrascritto il primo, e la prima
' azienda/rapporto e' sparita senza lasciare nessun errore in nessun log.
' Separando le chiamate (un Add_ per chiamata SOAP, una chiamata completa
' init->put->close->doProcess->checkDoProcess->getXml per OGNI riga),
' Infinity assegna un codice univoco a ciascuna, al costo di piu' tempo
' per caricare molte righe insieme. Se Zucchetti conferma e risolve il
' problema lato server, si potra' tornare a batch multi-riga.
' *** CONFERMATO 14/12/2026 (nuovo test, TP97001/TP97002): la fusione si
'     ripresenta ANCHE separando le chiamate una per una e aspettando
'     stato "finished" prima di inviare la successiva - la seconda
'     chiamata (partita ~2 secondi dopo che la prima aveva gia' ricevuto
'     "finished") ha comunque ricevuto lo stesso COCOMPANYID della prima,
'     che e' risultata persa/fusa. Segnalato a Zucchetti lo stesso giorno
'     (vedi "para pedir a tecnicos de Zucchetti.md"). ***
' *** RISOLTO 14/12/2026 (pomeriggio) - risposta Zucchetti (Andrea
'     Gaggelli, 14:36): NON era una fusione/convergenza, era un
'     TRONCAMENTO SILENZIOSO. COIVA e' nchar(12) e COFISCALCODE e'
'     nchar(16) lato Infinity (tabella ba_contact). I controlli di
'     lunghezza erano disabilitati sull'azione: passando una partita IVA
'     con prefisso nazione ("IT01234567901", 13 caratteri), Infinity la
'     troncava in silenzio a 12 caratteri ("IT0123456790"). Due aziende
'     di test con partite IVA diverse ("...901"/"...902"), troncate a 12
'     caratteri, diventavano IDENTICHE ("IT0123456790") - da qui
'     l'apparente fusione: non erano due record fusi, erano due COIVA
'     troncate che collidevano sullo stesso valore. Zucchetti ha anche
'     riattivato i controlli di lunghezza (ora un valore troppo lungo da'
'     errore esplicito invece di troncare) e raccomandato di non passare
'     mai il prefisso nazione (es. "IT") dentro COIVA/COFISCALCODE, ma di
'     usare il tag OFNATION per quello. Fix applicato qui (vedi
'     EstraiNazioneDaCodice, richiamata da XmlAddAzienda/XmlAddPersona):
'     un prefisso di 2 lettere seguito SOLO da cifre viene staccato da
'     COIVA/COFISCALCODE e passato come OFNATION. ***
' *** CORRETTO 14/12/2026 (test ore 16:21, TP99001/TP99002 - ERRORE
'     "Tipo non corrispondente" su ZSYS_AZIENDE): il primo tentativo di
'     fix inviava OFNATION come ATTRIBUTO di Add_ZSYS_AZIENDE/
'     Add_ZSYS_PERSONE, con il codice ISO Alpha-2 ("IT"). Il tracciato
'     ufficiale (ZSYS_AZIENDE_TRACCIATO.txt, tag n.190, confermato anche
'     dall'XML di esempio di Zucchetti) specifica invece che OFNATION va
'     dentro <ZSYS_AZIENDE_00005>/<ZSYS_PERSONE_00005> come ELEMENTO
'     FIGLIO (non attributo), codificato ISO Alpha-3 (es. "ITA", non
'     "IT") - l'azione rifiutava l'XML con "Tipo non corrispondente"
'     prima ancora di ottenere un processId. Corretto spostando OFNATION
'     come tag figlio e aggiungendo MappaNazioneIso3 per la conversione
'     Alpha-2 -> Alpha-3 (se il prefisso non e' in tabella, OFNATION non
'     si invia affatto, invece di rischiare un valore sbagliato). ***
' =====================================================================

Private Const PREFISSO_CODICE As String = "TP"   ' prefisso per COCOMPANYID_K / ANCODICE_K / ANCOMPANYID (uguale per Aziende e Persone - stessa tabella/stesso namespace)
' NB: Excel non ammette "/" nei nomi di foglio - si usa la "e".
Private Const NOME_FOGLIO_NUOVE_AZIENDE As String = "Nuove aziende e persone"
Private Const TIPO_AZIENDA As String = "Azienda"
Private Const TIPO_PERSONA As String = "Persona"
Private Const TIPO_LOG_NUOVE_AZIENDE As String = "Log Nuove Aziende"

' Fallback usati SOLO se la cella corrispondente e' vuota (l'utente l'ha
' cancellata senza scrivere nulla): normalmente Module1.bas (AggiornaNuoveAziende)
' precompila gia' questi valori per ogni riga nuova, quindi questi fallback
' sono una rete di sicurezza, non il percorso normale.
Private Const LOCALITA_FALLBACK As String = "N/D"   ' usato SOLO per OFLOCAL (non abbiamo un dato di citta' reale - vedi nota 16/12/2026 in testa al modulo)
Private Const STREET_FALLBACK_ESTERO As String = "Street X"   ' OFADDRESS per clienti non-IT quando "Direccion" e' vuota (vedi nota 16/12/2026)
Private Const CAP_FISSO_ESTERO As String = "00000"             ' OFCAP per clienti non-IT, SEMPRE, qualunque sia il contenuto della colonna "CAP" (vedi nota 16/12/2026)
Private Const PROV_FISSA_ESTERO As String = "EE"               ' OFPROV per clienti non-IT, SEMPRE (vedi nota 16/12/2026)
Private Const CODICE_PAESE_ITALIA As String = "IT"
Private Const TIPO_RAPPORTO_FALLBACK As String = "C"
Private Const MASTRO_CONTABILE_FALLBACK As String = "0103020103"
Private Const CATEGORIA_CONTABILE_FALLBACK As String = "DV"
Private Const CODICE_PAGAMENTO_FALLBACK As String = "BON"   ' fallback se la colonna 'Codice Pagamento' e vuota (ha gia un default lato Module1.bas)

' Prefisso della nota TravelSpirit scritta in AN__NOTE sul rapporto
' (ZSYS_RAPPORTI), solo a scopo informativo/storico sulla scheda cliente
' in Infinity. Dal 22/12/2026 (hallazgo #38) Module1.bas NON legge piu'
' questo campo per nessun matching (ne' aziende/persone ne' documenti) -
' il valore scritto qui non ha piu' alcun consumo funzionale altrove.
Private Const PREFISSO_NOTA As String = "TravelSpirit: "

' Colonne del foglio "Nuove aziende e persone" (fisse, create insieme al
' foglio):
'   A = Caricare (si/no, stesso pattern di Base Nuovi/Modifiche)
'   B = Contact id
'   C = Contact name
'   D = Tipo (Azienda/Persona) - editabile
'   E = Forma giuridica (COFORGIU) - default "ALT" (Azienda) / "PER" (Persona)
'   F = Codice fiscale (COFISCALCODE) - default = Partita IVA
'   G = Partita IVA (COIVA)
'   H = Direccion (indirizzo completo, testo libero) - va in OFADDRESS,
'       NON in OFLOCAL (RIUSO 16/12/2026 della vecchia colonna "Localita'";
'       OFLOCAL resta fisso a "N/D", vedi nota in testa al modulo)
'   I = Tipo rapporto (ANTIPCON_K) - default "C" (Cliente; "F" = Fornitore)
'   J = Mastro contabile (ANCONSUP) - default "0103020103"
'   K = Categoria contabile (ANCATCON) - default "DV"
'   L = Codice IVA - OBBLIGATORIO, default "74"
'   M = Conto Contabile Ricavo - OBBLIGATORIO, default "20252"
'   N = Codice Pagamento - OBBLIGATORIO, default "BON"
'   O = Cognome (COSURNAME) - solo Persona, OBBLIGATORIO se Tipo=Persona
'   P = Nome (CONAME) - solo Persona, OBBLIGATORIO se Tipo=Persona
'   Q = Stato (esito ultimo tentativo di caricamento)
'   R = Contact country (NUOVA 16/12/2026, codice ISO 2 lettere) - decide
'       la regola di OFADDRESS/OFCAP/OFPROV in XmlAddAzienda/XmlAddPersona
'       (vedi nota in testa al modulo)
'   S = CAP (NUOVA 16/12/2026) - va in OFCAP solo per "Contact country"
'       = "IT"; per l'estero si invia sempre "00000" ignorando questa
'       colonna (vedi nota in testa al modulo)
Private Const COL_CARICARE As Long = 1
Private Const COL_CONTACT_ID As Long = 2
Private Const COL_CONTACT_NAME As Long = 3
Private Const COL_TIPO As Long = 4
Private Const COL_FORMA_GIURIDICA As Long = 5
Private Const COL_CODICE_FISCALE As Long = 6
Private Const COL_PARTITA_IVA As Long = 7
Private Const COL_LOCALITA As Long = 8
Private Const COL_TIPO_RAPPORTO As Long = 9
Private Const COL_MASTRO_CONTABILE As Long = 10
Private Const COL_CATEGORIA_CONTABILE As Long = 11
Private Const COL_CODICE_IVA As Long = 12
Private Const COL_CONTO_RICAVO As Long = 13
Private Const COL_CODICE_PAGAMENTO As Long = 14
Private Const COL_COGNOME As Long = 15
Private Const COL_NOME As Long = 16
Private Const COL_STATO As Long = 17
Private Const COL_CONTACT_COUNTRY As Long = 18   ' NUOVA 16/12/2026, vedi nota in testa al modulo
Private Const COL_CAP As Long = 19                ' NUOVA 16/12/2026, vedi nota in testa al modulo

' =======================================================================
' MACRO: crea in Infinity le aziende/persone marcate "Caricare" in
' "Nuove aziende e persone"
' =======================================================================
Public Sub CaricaNuoveAziende()
    Dim wsNuove As Worksheet
    On Error Resume Next
    Set wsNuove = ThisWorkbook.Worksheets(NOME_FOGLIO_NUOVE_AZIENDE)
    On Error GoTo 0
    If wsNuove Is Nothing Then
        MsgBox "Non trovo il foglio '" & NOME_FOGLIO_NUOVE_AZIENDE & "'.", vbCritical
        Exit Sub
    End If

    Dim lastRow As Long
    lastRow = wsNuove.Cells(wsNuove.Rows.Count, COL_CONTACT_ID).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Il foglio '" & NOME_FOGLIO_NUOVE_AZIENDE & "' non ha righe da caricare.", vbExclamation
        Exit Sub
    End If

    ' --- raccoglie le righe marcate "Caricare", separate per Tipo ---
    Dim righeAziende As Collection, righePersone As Collection
    Set righeAziende = New Collection
    Set righePersone = New Collection
    Dim r As Long
    For r = 2 To lastRow
        If LCase$(Trim$(CStr(wsNuove.Cells(r, COL_CARICARE).Value))) = "caricare" Then
            Dim contactId As String, tipo As String
            contactId = Trim$(CStr(wsNuove.Cells(r, COL_CONTACT_ID).Value))
            tipo = Trim$(CStr(wsNuove.Cells(r, COL_TIPO).Value))
            If Len(contactId) > 0 Then
                If LCase$(tipo) = LCase$(TIPO_PERSONA) Then
                    righePersone.Add r
                Else
                    righeAziende.Add r   ' default: Azienda (anche se il Tipo fosse vuoto/sconosciuto)
                End If
            End If
        End If
    Next r

    If righeAziende.Count = 0 And righePersone.Count = 0 Then
        MsgBox "Nessuna riga marcata 'Caricare' in '" & NOME_FOGLIO_NUOVE_AZIENDE & "'.", vbExclamation
        Exit Sub
    End If

    ' --- VALIDAZIONE OBBLIGATORIA, PRIMA di contattare Infinity: se manca
    '     anche un solo campo obbligatorio su una sola riga marcata
    '     "Caricare" (qualsiasi Tipo), l'intero processo si ferma qui,
    '     senza inviare nulla (ne' ZSYS_AZIENDE/ZSYS_PERSONE ne'
    '     ZSYS_RAPPORTI, per nessuna riga del batch). ---
    Dim erroriValidazione As String
    erroriValidazione = ValidaCampiObbligatori(wsNuove, righeAziende, righePersone)
    If Len(erroriValidazione) > 0 Then
        MsgBox "Non posso procedere: mancano campi obbligatori." & vbCrLf & vbCrLf & _
               erroriValidazione & vbCrLf & _
               "Completa questi campi nel foglio '" & NOME_FOGLIO_NUOVE_AZIENDE & "' e rilancia. " & _
               "Nessuna richiesta e' stata inviata a Infinity.", vbCritical, "Campi obbligatori mancanti"
        Exit Sub
    End If

    ' 22/12/2026 (hallazgo #41): il messaggio di conferma distingue
    ' quante righe (per Aziende e Persone separatamente) sono italiane e
    ' quante straniere, e avvisa che per le Persone straniere senza VAT
    ' reale si usa il codice placeholder "<paese><Contact id>" (vedi
    ' regola in Module1.bas/AggiornaNuoveAziende).
    Dim azIT As Long, azEstero As Long, perIT As Long, perEstero As Long
    ContaPerPaese wsNuove, righeAziende, azIT, azEstero
    ContaPerPaese wsNuove, righePersone, perIT, perEstero

    Dim msgConferma As String
    msgConferma = "Verranno create in Infinity:" & vbCrLf & _
                  "- Aziende: " & azIT & " italiane, " & azEstero & " estere" & vbCrLf & _
                  "- Persone: " & perIT & " italiane, " & perEstero & " estere"
    If perEstero > 0 Then
        msgConferma = msgConferma & vbCrLf & vbCrLf & _
                      "Nota: per le Persone estere senza Partita IVA/Codice Fiscale reale, " & _
                      "il codice VAT usato e' ""<paese><Contact id>"" (es. ""US14476"")."
    End If
    msgConferma = msgConferma & vbCrLf & vbCrLf & "Procedere?"

    If MsgBox(msgConferma, vbQuestion + vbYesNo, "Conferma caricamento nuove aziende/persone") <> vbYes Then
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Dim contextId As String
    On Error GoTo ErroreConnect
    Application.StatusBar = "Connessione al server Infinity..."
    contextId = InfConnect()
    On Error GoTo 0

    ' --- 1) ZSYS_AZIENDE / ZSYS_PERSONE: UNA chiamata SOAP per riga (vedi
    '     nota "PERCHE' UNA CHIAMATA SOAP PER RIGA" in testa al modulo). ---
    Dim righeOkAnagrafica As Collection
    Set righeOkAnagrafica = New Collection

    Dim idxAz As Variant
    For Each idxAz In righeAziende
        Dim rAz As Long
        rAz = CLng(idxAz)
        Application.StatusBar = "Invio ZSYS_AZIENDE riga " & rAz & " a Infinity..."

        Dim xmlAz As String
        xmlAz = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_AZIENDE applicationId=""ZS001"">" & vbCrLf
        xmlAz = xmlAz & XmlAddAzienda(wsNuove, rAz)
        xmlAz = xmlAz & "</ZSYS_AZIENDE>"

        Dim esitoAz As String
        esitoAz = InviaBatch(contextId, "ZSYS_AZIENDE", xmlAz)
        If InStr(1, esitoAz, "ERRORE", vbTextCompare) = 0 Then
            righeOkAnagrafica.Add rAz
        Else
            wsNuove.Cells(rAz, COL_STATO).Value = "ERRORE (ZSYS_AZIENDE): " & esitoAz
        End If
    Next idxAz

    Dim idxPe As Variant
    For Each idxPe In righePersone
        Dim rPe As Long
        rPe = CLng(idxPe)
        Application.StatusBar = "Invio ZSYS_PERSONE riga " & rPe & " a Infinity..."

        Dim xmlPe As String
        xmlPe = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_PERSONE applicationId=""ZS001"">" & vbCrLf
        xmlPe = xmlPe & XmlAddPersona(wsNuove, rPe)
        xmlPe = xmlPe & "</ZSYS_PERSONE>"

        Dim esitoPe As String
        esitoPe = InviaBatch(contextId, "ZSYS_PERSONE", xmlPe)
        If InStr(1, esitoPe, "ERRORE", vbTextCompare) = 0 Then
            righeOkAnagrafica.Add rPe
        Else
            wsNuove.Cells(rPe, COL_STATO).Value = "ERRORE (ZSYS_PERSONE): " & esitoPe
        End If
    Next idxPe

    Dim nOk As Long, nFalliti As Long
    nFalliti = (righeAziende.Count + righePersone.Count) - righeOkAnagrafica.Count

    ' --- 2) ZSYS_RAPPORTI: idem, UNA chiamata SOAP per riga, solo per le
    '     righe la cui anagrafica (azienda o persona) e' andata a buon
    '     fine sopra. ---
    Dim righeDaRimuovere As Object
    Set righeDaRimuovere = CreateObject("Scripting.Dictionary")
    Dim idx2 As Variant

    For Each idx2 In righeOkAnagrafica
        Dim r2 As Long
        r2 = CLng(idx2)
        Application.StatusBar = "Invio ZSYS_RAPPORTI riga " & r2 & " a Infinity..."

        Dim xmlRap As String
        xmlRap = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_RAPPORTI applicationId=""ZS001"">" & vbCrLf
        xmlRap = xmlRap & XmlAddRapporto(wsNuove, r2)
        xmlRap = xmlRap & "</ZSYS_RAPPORTI>"

        Dim esitoRap As String
        esitoRap = InviaBatch(contextId, "ZSYS_RAPPORTI", xmlRap)
        If InStr(1, esitoRap, "ERRORE", vbTextCompare) = 0 Then
            ' La riga si rimuove comunque da "Nuove aziende e persone";
            ' "Mappature" si ripopola subito dopo (vedi punto 2f sotto).
            righeDaRimuovere.Add r2, True
            nOk = nOk + 1
        Else
            Dim tipoRiga As String
            tipoRiga = IIf(LCase$(Trim$(CStr(wsNuove.Cells(r2, COL_TIPO).Value))) = LCase$(TIPO_PERSONA), "Persona", "Azienda")
            wsNuove.Cells(r2, COL_STATO).Value = tipoRiga & " OK, ERRORE (ZSYS_RAPPORTI): " & esitoRap
            nFalliti = nFalliti + 1
        End If
    Next idx2

    If righeDaRimuovere.Count > 0 Then CancellaRigheNuoveAziende wsNuove, righeDaRimuovere

    ' Aggiorna automaticamente SOLO "Mappature" (non "Base TP"/"Base
    ' Consolidata", che restano quelle dell'ultimo "Aggiorna" manuale) se
    ' almeno un'azienda/persona e' stata creata con successo, cosi' il
    ' prossimo "Carica" trova gia' la mappatura completa senza che
    ' l'utente debba ricordarsi di premere "Aggiorna" a mano.
    ' AggiornaMappatureDaInfinity e' in Module1.bas (resa Public per
    ' essere richiamabile da qui - vedi nota 14/12/2026).
    Dim msgMappatura As String
    If nOk > 0 Then
        Application.StatusBar = "Aggiornamento 'Mappature' da Infinity in corso..."
        Dim righeMappatura As Long
        righeMappatura = AggiornaMappatureDaInfinity()
        Application.StatusBar = False
        If righeMappatura >= 0 Then
            msgMappatura = vbCrLf & "Mappature aggiornata: i nuovi clienti sono gia' pronti per 'Genera XML'."
        Else
            msgMappatura = vbCrLf & "ATTENZIONE: non sono riuscito ad aggiornare le Mappature. Esegui 'Aggiorna' prima di 'Genera XML'."
        End If
    End If

Fine:
    Application.StatusBar = False
    Application.ScreenUpdating = True

    ' 15/12/2026: messaggio semplificato su richiesta dell'utente - solo
    ' l'esito essenziale, senza dettagli SOAP/Log.
    Dim msgRiepilogo As String
    msgRiepilogo = "Caricamento completato:" & vbCrLf & _
                   "Create: " & nOk & vbCrLf & _
                   "Fallite: " & nFalliti & msgMappatura
    ' 15/12/2026: flusso visivo "pokayoke" (Modulo7_FlussoVisivo.bas) -
    ' dopo "Carica nuove aziende e persone", il prossimo passo e'
    ' "Genera XML" (macro "Carica" di Module1.bas).
    ImpostaPassoFlusso 4

    ' 15/12/2026: tolta la navigazione automatica al foglio "Log" (su
    ' richiesta dell'utente) - si resta nel foglio da cui si e' lanciata
    ' la macro (pannello di controllo).
    MsgBox msgRiepilogo, vbInformation
    Exit Sub

ErroreConnect:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Non sono riuscito a connettermi al server Infinity (metodo connect):" & vbCrLf & Err.Description, vbCritical
End Sub

' ---------------------------------------------------------------------
' Esegue l'intera sequenza SOAP (initXml -> putXml -> closeXml -> doProcess
' -> poll checkDoProcess -> getXmlLength/getXml) per UN'azione/bo, con il
' contenuto XML gia' pronto (una sola riga/Add_ per chiamata - vedi nota
' "PERCHE' UNA CHIAMATA SOAP PER RIGA" in testa al modulo). Registra tutto
' nel foglio "Log" unificato (Modulo2_InfinitySOAP.bas, tipo "Log Nuove
' Aziende") e ritorna:
'   - il log di importazione decodificato (se tutto ok), oppure
'   - una stringa che inizia con "ERRORE" (se e' stata sollevata un'eccezione
'     o il log di importazione segnala un errore).
' ---------------------------------------------------------------------
Private Function InviaBatch(contextId As String, azione As String, contenutoXml As String) As String
    Dim esitoInit As String, esitoPut As String, esitoClose As String
    Dim processId As String, statoProc As String, logDecod As String

    On Error GoTo ErroreBatch
    Application.StatusBar = "Invio " & azione & " a Infinity..."

    esitoInit = InfInitXml(contextId, azione)
    esitoPut = InfPutXml(contextId, azione, contenutoXml)
    esitoClose = InfCloseXml(contextId, azione)
    processId = InfDoProcess(contextId, azione)

    Dim tentativi As Long
    statoProc = ""
    For tentativi = 1 To 15
        statoProc = InfCheckDoProcess(contextId, processId)
        If LCase$(statoProc) = "finished" Or LCase$(statoProc) = "error" Then Exit For
        Application.Wait Now + TimeSerial(0, 0, 2)
    Next tentativi

    Dim lunghezzaLog As Long
    lunghezzaLog = InfGetXmlLength(contextId, processId, azione)
    If lunghezzaLog > 0 Then
        logDecod = InfGetXml(contextId, processId, azione, 0, lunghezzaLog)
    Else
        logDecod = "(log di importazione vuoto)"
    End If

    RegistraLog TIPO_LOG_NUOVE_AZIENDE, "", azione, contextId, processId, esitoInit, esitoPut, esitoClose, statoProc, logDecod

    If LCase$(statoProc) = "error" Then
        InviaBatch = "ERRORE: stato processo = 'error'. Log: " & logDecod
    ElseIf InStr(1, logDecod, "error", vbTextCompare) > 0 Then
        ' precauzione: alcuni log di importazione segnalano errori riga per riga
        ' pur con stato processo complessivo "finished" - li trattiamo come fallimento
        ' per non far rimuovere dal foglio un'azienda/persona che Infinity non ha creato.
        InviaBatch = "ERRORE: il log di importazione contiene 'error'. Dettaglio: " & logDecod
    Else
        InviaBatch = logDecod
    End If
    Exit Function

ErroreBatch:
    RegistraLog TIPO_LOG_NUOVE_AZIENDE, "", azione, contextId, "-", "-", "-", "-", "-", "ERRORE: " & Err.Description
    InviaBatch = "ERRORE: " & Err.Description
End Function

' ---------------------------------------------------------------------
' Controlla, per TUTTE le righe marcate "Caricare" (prima di contattare
' Infinity), che Codice IVA/Conto Contabile Ricavo/Codice Pagamento siano
' tutti e 3 compilati (hanno un default - vedi Module1.bas - ma l'utente
' potrebbe averli svuotati a mano), per ENTRAMBI i tipi. Per le righe
' "Persona" controlla anche che Cognome e Nome siano compilati
' (obbligatori per ZSYS_PERSONE). Ritorna una stringa vuota se tutto ok,
' altrimenti un elenco leggibile "riga X: manca <campo>" per ogni
' problema trovato (processa TUTTE le righe prima di ritornare, cosi'
' l'utente vede in un colpo solo tutto quello che manca).
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
' 22/12/2026 (hallazgo #41): conta quante righe di una collezione (indici
' di riga di "Nuove aziende e persone") sono italiane ("Contact country"
' = "IT") e quante estere, per il messaggio di conferma di
' CaricaNuoveAziende.
' ---------------------------------------------------------------------
Private Sub ContaPerPaese(ws As Worksheet, righe As Collection, ByRef nIT As Long, ByRef nEstero As Long)
    nIT = 0: nEstero = 0
    Dim idx As Variant, r As Long, paese As String
    For Each idx In righe
        r = CLng(idx)
        paese = UCase$(Trim$(CStr(ws.Cells(r, COL_CONTACT_COUNTRY).Value)))
        If paese = CODICE_PAESE_ITALIA Then
            nIT = nIT + 1
        Else
            nEstero = nEstero + 1
        End If
    Next idx
End Sub

Private Function ValidaCampiObbligatori(ws As Worksheet, righeAziende As Collection, righePersone As Collection) As String
    Dim msg As String
    Dim idx As Variant, r As Long
    Dim contactId As String

    For Each idx In righeAziende
        r = CLng(idx)
        contactId = Trim$(CStr(ws.Cells(r, COL_CONTACT_ID).Value))
        msg = msg & ValidaCampiComuni(ws, r, contactId)
    Next idx

    For Each idx In righePersone
        r = CLng(idx)
        contactId = Trim$(CStr(ws.Cells(r, COL_CONTACT_ID).Value))
        msg = msg & ValidaCampiComuni(ws, r, contactId)
        If Len(Trim$(CStr(ws.Cells(r, COL_COGNOME).Value))) = 0 Then
            msg = msg & "- Riga " & r & " (Contact id " & contactId & ", Persona): manca 'Cognome'." & vbCrLf
        End If
        If Len(Trim$(CStr(ws.Cells(r, COL_NOME).Value))) = 0 Then
            msg = msg & "- Riga " & r & " (Contact id " & contactId & ", Persona): manca 'Nome'." & vbCrLf
        End If
    Next idx

    ValidaCampiObbligatori = msg
End Function

Private Function ValidaCampiComuni(ws As Worksheet, r As Long, contactId As String) As String
    Dim msg As String
    If Len(Trim$(ws.Cells(r, COL_CODICE_IVA).Text)) = 0 Then
        msg = msg & "- Riga " & r & " (Contact id " & contactId & "): manca 'Codice IVA'." & vbCrLf
    End If
    If Len(Trim$(ws.Cells(r, COL_CONTO_RICAVO).Text)) = 0 Then
        msg = msg & "- Riga " & r & " (Contact id " & contactId & "): manca 'Conto Contabile Ricavo'." & vbCrLf
    End If
    If Len(Trim$(ws.Cells(r, COL_CODICE_PAGAMENTO).Text)) = 0 Then
        msg = msg & "- Riga " & r & " (Contact id " & contactId & "): manca 'Codice Pagamento'." & vbCrLf
    End If
    ' 22/12/2026 (hallazgo #38, requisito di processo): un'azienda/persona
    ' non puo' essere creata in Infinity senza NESSUN identificativo
    ' fiscale. Se Codice fiscale e Partita IVA sono ENTRAMBI vuoti, si
    ' blocca qui (come gli altri campi obbligatori sopra). Se ne manca
    ' solo UNO dei due, non e' un errore: XmlAddAzienda/XmlAddPersona
    ' specchiano automaticamente il valore presente sul campo mancante
    ' (vedi quelle funzioni) - qui si richiede solo che almeno uno dei due
    ' sia compilato.
    If Len(Trim$(ws.Cells(r, COL_CODICE_FISCALE).Text)) = 0 And Len(Trim$(ws.Cells(r, COL_PARTITA_IVA).Text)) = 0 Then
        msg = msg & "- Riga " & r & " (Contact id " & contactId & "): mancano sia 'Codice fiscale' che 'Partita IVA' - almeno uno dei due e' obbligatorio." & vbCrLf
    End If
    ValidaCampiComuni = msg
End Function

' ---------------------------------------------------------------------
' Legge il valore di una cella, con un fallback se vuota.
' NB: usa .Text (il testo cosi' come visualizzato in cella), NON .Value.
' Motivo (bug confermato in test il 13/11/2026): se una colonna come
' "Mastro contabile" e' in formato "Generale" e contiene un codice che
' inizia per "0" (es. "0103020103"), Excel lo converte internamente in
' numero e .Value ritorna 103020103 (senza lo zero iniziale) -> Infinity
' rifiuta il codice con errore 450 "Il link sull'item ANCONSUP e' fallito"
' (ErrorTable=CONTI), perche' il codice troncato non esiste nel piano dei
' conti. .Text legge invece il testo "cosi' come appare" nella cella, che
' e' quello che l'utente si aspetta di inviare.
' ---------------------------------------------------------------------
Private Function ValoreOFallback(ws As Worksheet, r As Long, col As Long, fallback As String) As String
    Dim v As String
    v = Trim$(ws.Cells(r, col).Text)
    If Len(v) = 0 Then
        ValoreOFallback = fallback
    Else
        ValoreOFallback = v
    End If
End Function

' ---------------------------------------------------------------------
' Stacca un eventuale prefisso nazione ISO a 2 lettere (es. "IT") da un
' codice fiscale/partita IVA, SOLO se il resto del codice e' interamente
' numerico (pattern tipico di una partita IVA con prefisso paese, es.
' "IT01234567901" -> nazione "IT", codice ridotto a "01234567901"). Un
' codice fiscale di persona fisica (16 caratteri alfanumerici, es.
' "RSSMRA80A01H501U") non viene MAI confuso con questo pattern, perche'
' contiene lettere anche dopo le prime 2 posizioni.
'
' Scoperta 14/12/2026 (risposta Zucchetti, Andrea Gaggelli): lato
' Infinity (tabella ba_contact) COIVA e' nchar(12) e COFISCALCODE e'
' nchar(16). I controlli di lunghezza erano disabilitati sull'azione:
' passando una partita IVA con prefisso nazione piu' lunga di 12
' caratteri (es. "IT01234567901", 13 caratteri), Infinity la troncava in
' SILENZIO a 12 caratteri ("IT0123456790"). Due clienti di test con
' partite IVA diverse, troncate a 12 caratteri, risultavano IDENTICHE ->
' quello che sembrava un bug di "fusione/convergenza" tra due record
' separati era in realta' questo troncamento silenzioso. Zucchetti ha
' riattivato i controlli (ora un valore troppo lungo da' errore esplicito
' invece di troncare) e raccomandato di non passare mai il prefisso
' nazione dentro COIVA/COFISCALCODE, ma di usare il tag OFNATION.
' Ritorna il codice ISO Alpha-2 staccato (es. "IT"): va convertito in
' Alpha-3 con MappaNazioneIso3 prima di scriverlo in OFNATION (vedi nota
' "CORRETTO 14/12/2026" in testa al modulo).
' ---------------------------------------------------------------------
' 21/12/2026: aggiunto caso speciale Austria - vedi commento dentro la
' funzione. Stessa logica/stesso bug presenti anche in
' NormalizzaPartitaIva (Module1.bas): tenere allineate le due funzioni
' se il formato cambia.
' 22/12/2026: reescrita de forma GENERICA, alineada con la nueva
' NormalizzaPartitaIva (Module1.bas) - ver hallazgo #37 en
' hallazgos-desarrollo.md. En vez de parches puntuales por pais (caso
' general numerico + caso especial Austria "AT"+"U"), se descartan TODAS
' las letras iniciales de la cadena (no solo las 2 del prefijo ISO),
' cubriendo tambien letras fijas pegadas al prefijo (la "U" austriaca) y
' sufijos alfanumericos como el holandes ("NL008766393B01"). El nombre
' del pais devuelto (para OFNATION) sigue siendo solo las 2 primeras
' letras (prefisso); lo que queda tras saltar TODAS las letras iniciales
' se deja en "codice" tal cual, sin tocar ceros (a diferencia de
' NormalizzaPartitaIva, aqui el valor se usa para ENVIAR COIVA/
' COFISCALCODE a Infinity, no para comparar, asi que no hace falta
' replicar el criterio de ceros de ese lado).
Private Function EstraiNazioneDaCodice(ByRef codice As String) As String
    EstraiNazioneDaCodice = ""
    If Len(codice) < 3 Then Exit Function
    Dim prefisso As String
    prefisso = UCase$(Left$(codice, 2))
    If Not (prefisso Like "[A-Z][A-Z]") Then Exit Function

    Dim i As Long
    i = 1
    Do While i <= Len(codice) And Mid$(codice, i, 1) Like "[A-Za-z]"
        i = i + 1
    Loop
    If i = 1 Or i > Len(codice) Then Exit Function

    EstraiNazioneDaCodice = prefisso
    codice = Mid$(codice, i)
End Function

' ---------------------------------------------------------------------
' Converte un codice nazione ISO Alpha-2 (es. "IT", quello estratto da
' EstraiNazioneDaCodice) nel codice ISO Alpha-3 richiesto dal tag
' OFNATION (ZSYS_AZIENDE_TRACCIATO.txt, tag n.190: "Nazione (codificata
' con ISO Alpha 3)"). Copre i principali paesi UE/EFTA + pochi extra-UE
' comuni. Se il codice non e' in tabella, ritorna stringa vuota: meglio
' OMETTERE OFNATION che inviare un valore non valido - vedi nota
' "CORRETTO 14/12/2026" in testa al modulo.
' ---------------------------------------------------------------------
Private Function MappaNazioneIso3(ByVal iso2 As String) As String
    Select Case UCase$(Trim$(iso2))
        Case "IT": MappaNazioneIso3 = "ITA"
        Case "FR": MappaNazioneIso3 = "FRA"
        Case "DE": MappaNazioneIso3 = "DEU"
        Case "ES": MappaNazioneIso3 = "ESP"
        Case "PT": MappaNazioneIso3 = "PRT"
        Case "GB": MappaNazioneIso3 = "GBR"
        Case "IE": MappaNazioneIso3 = "IRL"
        Case "NL": MappaNazioneIso3 = "NLD"
        Case "BE": MappaNazioneIso3 = "BEL"
        Case "LU": MappaNazioneIso3 = "LUX"
        Case "CH": MappaNazioneIso3 = "CHE"
        Case "AT": MappaNazioneIso3 = "AUT"
        Case "DK": MappaNazioneIso3 = "DNK"
        Case "SE": MappaNazioneIso3 = "SWE"
        Case "NO": MappaNazioneIso3 = "NOR"
        Case "FI": MappaNazioneIso3 = "FIN"
        Case "PL": MappaNazioneIso3 = "POL"
        Case "CZ": MappaNazioneIso3 = "CZE"
        Case "SK": MappaNazioneIso3 = "SVK"
        Case "HU": MappaNazioneIso3 = "HUN"
        Case "RO": MappaNazioneIso3 = "ROU"
        Case "BG": MappaNazioneIso3 = "BGR"
        Case "HR": MappaNazioneIso3 = "HRV"
        Case "SI": MappaNazioneIso3 = "SVN"
        Case "GR": MappaNazioneIso3 = "GRC"
        Case "MT": MappaNazioneIso3 = "MLT"
        Case "CY": MappaNazioneIso3 = "CYP"
        Case "US": MappaNazioneIso3 = "USA"
        Case "CA": MappaNazioneIso3 = "CAN"
        Case Else: MappaNazioneIso3 = ""   ' sconosciuta: non si invia OFNATION
    End Select
End Function

' ---------------------------------------------------------------------
' Calcola OFADDRESS/OFCAP/OFPROV per la sede primaria di una riga,
' secondo la regola decisa con l'utente il 16/12/2026 (vedi nota in testa
' al modulo), in base a "Contact country" (colonna 18):
'   - IT: OFADDRESS = "Direccion" (colonna H, puo' restare vuoto - in tal
'     caso l'utente deve completarlo a mano prima di "Caricare"); OFCAP =
'     "CAP" (colonna 19, puo' restare vuoto); OFPROV non si invia.
'   - non-IT: OFADDRESS = "Direccion" se presente, altrimenti
'     STREET_FALLBACK_ESTERO ("Street X"); OFCAP = SEMPRE
'     CAP_FISSO_ESTERO ("00000"); OFPROV = SEMPRE PROV_FISSA_ESTERO ("EE").
' Scrive i 3 risultati nei parametri ByRef (OFADDRESS/OFCAP sempre
' valorizzati, salvo il caso IT con celle vuote; OFPROV vuoto = non
' scrivere il tag).
' ---------------------------------------------------------------------
Private Sub CalcolaSedePrimaria(ws As Worksheet, r As Long, paese As String, _
                                 ByRef ofAddress As String, ByRef ofCap As String, ByRef ofProv As String)
    Dim direccion As String, capCella As String
    direccion = Trim$(CStr(ws.Cells(r, COL_LOCALITA).Value))   ' colonna H, riusata come "Direccion" - vedi nota in testa al modulo
    capCella = Trim$(ws.Cells(r, COL_CAP).Text)

    If UCase$(Trim$(paese)) = CODICE_PAESE_ITALIA Then
        ofAddress = direccion            ' puo' restare vuoto: l'utente lo completa a mano prima di "Caricare"
        ofCap = capCella                  ' puo' restare vuoto
        ofProv = ""                       ' non si invia OFPROV per IT (nessun dato di provincia strutturato ancora - PENDENTE)
    Else
        If Len(direccion) > 0 Then
            ofAddress = direccion
        Else
            ofAddress = STREET_FALLBACK_ESTERO
        End If
        ofCap = CAP_FISSO_ESTERO          ' SEMPRE "00000" per l'estero, si ignora il contenuto della colonna "CAP"
        ofProv = PROV_FISSA_ESTERO        ' SEMPRE "EE" per l'estero
    End If
End Sub

' ---------------------------------------------------------------------
' Costruisce il blocco Add_ZSYS_AZIENDE per una riga "Azienda" di
' "Nuove aziende e persone". Include la sede primaria
' (BO_ZSYS_AZIENDE_00005) con OFOFFICEID_K, OFADDRESS, OFLOCAL, OFPROV
' (se prevista), OFCAP e (se rilevata) OFNATION valorizzati - ordine dei
' tag come da ZSYS_AZIENDE_TRACCIATO.txt.
' 14/12/2026: COFISCALCODE/COIVA vengono ripuliti da un eventuale
' prefisso nazione (vedi EstraiNazioneDaCodice) prima dell'invio.
' 14/12/2026 (corretto, vedi nota in testa al modulo): il prefisso
' staccato viene convertito in ISO Alpha-3 (MappaNazioneIso3) e scritto
' come ELEMENTO FIGLIO <OFNATION> dentro <ZSYS_AZIENDE_00005> (non come
' attributo di Add_ZSYS_AZIENDE) - questo e' il formato richiesto dal
' tracciato ufficiale ed evita l'errore "Tipo non corrispondente".
' 16/12/2026: aggiunti OFADDRESS/OFCAP/OFPROV secondo la regola per
' paese di CalcolaSedePrimaria (vedi nota in testa al modulo). OFLOCAL
' resta fisso a LOCALITA_FALLBACK ("N/D"): non abbiamo un dato di citta'
' reale, la colonna "Localita'" e' stata riusata per "Direccion".
' ---------------------------------------------------------------------
Private Function XmlAddAzienda(ws As Worksheet, r As Long) As String
    Dim contactId As String, nome As String, forma As String
    Dim codFiscale As String, piva As String, paese As String
    contactId = Trim$(CStr(ws.Cells(r, COL_CONTACT_ID).Value))
    nome = Trim$(CStr(ws.Cells(r, COL_CONTACT_NAME).Value))
    forma = Trim$(CStr(ws.Cells(r, COL_FORMA_GIURIDICA).Value))
    If Len(forma) = 0 Then forma = "ALT"
    codFiscale = Trim$(ws.Cells(r, COL_CODICE_FISCALE).Text)   ' .Text, non .Value: vedi nota in ValoreOFallback (rischio zero iniziale perso)
    piva = Trim$(ws.Cells(r, COL_PARTITA_IVA).Text)            ' idem
    paese = Trim$(CStr(ws.Cells(r, COL_CONTACT_COUNTRY).Value))

    ' 22/12/2026 (hallazgo #38, requisito di processo): se manca solo UNO
    ' dei due (Codice fiscale/Partita IVA), si specchia il valore presente
    ' sul campo mancante - ValidaCampiComuni garantisce gia' che almeno
    ' uno dei due sia compilato prima di arrivare qui.
    If Len(piva) = 0 And Len(codFiscale) > 0 Then piva = codFiscale
    If Len(codFiscale) = 0 And Len(piva) > 0 Then codFiscale = piva

    Dim ofAddress As String, ofCap As String, ofProv As String
    CalcolaSedePrimaria ws, r, paese, ofAddress, ofCap, ofProv

    Dim nazione As String
    nazione = EstraiNazioneDaCodice(piva)                           ' toglie un eventuale prefisso nazione dalla partita IVA, se presente
    If Len(nazione) = 0 Then nazione = EstraiNazioneDaCodice(codFiscale)  ' altrimenti prova dal codice fiscale (spesso uguale alla piva per le aziende)
    Dim nazioneIso3 As String
    nazioneIso3 = MappaNazioneIso3(nazione)

    Dim codice As String
    codice = PREFISSO_CODICE & contactId

    Dim s As String
    s = s & "  <!-- chiave TravelSpirit (Contact id): " & XmlEscM3(contactId) & " -->" & vbCrLf
    s = s & "  <Add_ZSYS_AZIENDE" & vbCrLf
    s = s & "      COCOMPANYID_K=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      COTITLE=""" & XmlEscM3(nome) & """" & vbCrLf
    s = s & "      COTITLEADD=""" & XmlEscM3(contactId) & """" & vbCrLf
    s = s & "      COFORGIU=""" & XmlEscM3(forma) & """" & vbCrLf
    If Len(codFiscale) > 0 Then
        s = s & "      COFISCALCODE=""" & XmlEscM3(codFiscale) & """" & vbCrLf
    End If
    If Len(piva) > 0 Then
        s = s & "      COIVA=""" & XmlEscM3(piva) & """" & vbCrLf
    End If
    s = s & "      >" & vbCrLf
    s = s & "    <BO_ZSYS_AZIENDE_00005>" & vbCrLf
    s = s & "      <ZSYS_AZIENDE_00005>" & vbCrLf
    s = s & "        <OFOFFICEID_K>" & XmlEscM3(codice) & "</OFOFFICEID_K>" & vbCrLf
    If Len(ofAddress) > 0 Then
        s = s & "        <OFADDRESS>" & XmlEscM3(ofAddress) & "</OFADDRESS>" & vbCrLf
    End If
    s = s & "        <OFLOCAL>" & XmlEscM3(LOCALITA_FALLBACK) & "</OFLOCAL>" & vbCrLf
    If Len(ofProv) > 0 Then
        s = s & "        <OFPROV>" & XmlEscM3(ofProv) & "</OFPROV>" & vbCrLf
    End If
    If Len(ofCap) > 0 Then
        s = s & "        <OFCAP>" & XmlEscM3(ofCap) & "</OFCAP>" & vbCrLf
    End If
    If Len(nazioneIso3) > 0 Then
        s = s & "        <OFNATION>" & XmlEscM3(nazioneIso3) & "</OFNATION>" & vbCrLf
    End If
    s = s & "      </ZSYS_AZIENDE_00005>" & vbCrLf
    s = s & "    </BO_ZSYS_AZIENDE_00005>" & vbCrLf
    s = s & "  </Add_ZSYS_AZIENDE>" & vbCrLf

    XmlAddAzienda = s
End Function

' ---------------------------------------------------------------------
' Costruisce il blocco Add_ZSYS_PERSONE per una riga "Persona" di
' "Nuove aziende e persone". COCOMPANYID_K = stesso prefisso "TP" &
' Contact id gia' usato per le Aziende. COSURNAME/CONAME: Cognome/Nome,
' letti dalle colonne (divisione "best effort" fatta da Module1.bas,
' DividiNomeCognome - l'utente puo' averli corretti a mano).
' 14/12/2026 (corretto, vedi nota in testa al modulo): stesso fix di
' XmlAddAzienda per COFISCALCODE/COIVA/OFNATION - OFNATION, se rilevato,
' va come elemento figlio <OFNATION> dentro <ZSYS_PERSONE_00005>, in ISO
' Alpha-3 (MappaNazioneIso3), non come attributo Alpha-2.
' 16/12/2026: stesso fix di XmlAddAzienda per OFADDRESS/OFCAP/OFPROV
' (vedi CalcolaSedePrimaria e nota in testa al modulo). OFLOCAL resta
' fisso a LOCALITA_FALLBACK ("N/D").
' ---------------------------------------------------------------------
Private Function XmlAddPersona(ws As Worksheet, r As Long) As String
    Dim contactId As String, cognome As String, nome As String, forma As String
    Dim codFiscale As String, piva As String, paese As String
    contactId = Trim$(CStr(ws.Cells(r, COL_CONTACT_ID).Value))
    cognome = Trim$(CStr(ws.Cells(r, COL_COGNOME).Value))
    nome = Trim$(CStr(ws.Cells(r, COL_NOME).Value))
    forma = Trim$(CStr(ws.Cells(r, COL_FORMA_GIURIDICA).Value))
    If Len(forma) = 0 Then forma = "PER"
    codFiscale = Trim$(ws.Cells(r, COL_CODICE_FISCALE).Text)
    piva = Trim$(ws.Cells(r, COL_PARTITA_IVA).Text)
    paese = Trim$(CStr(ws.Cells(r, COL_CONTACT_COUNTRY).Value))

    ' 22/12/2026 (hallazgo #38, requisito di processo): se manca solo UNO
    ' dei due (Codice fiscale/Partita IVA), si specchia il valore presente
    ' sul campo mancante - ValidaCampiComuni garantisce gia' che almeno
    ' uno dei due sia compilato prima di arrivare qui.
    If Len(piva) = 0 And Len(codFiscale) > 0 Then piva = codFiscale
    If Len(codFiscale) = 0 And Len(piva) > 0 Then codFiscale = piva

    Dim ofAddress As String, ofCap As String, ofProv As String
    CalcolaSedePrimaria ws, r, paese, ofAddress, ofCap, ofProv

    Dim nazione As String
    nazione = EstraiNazioneDaCodice(piva)
    If Len(nazione) = 0 Then nazione = EstraiNazioneDaCodice(codFiscale)
    Dim nazioneIso3 As String
    nazioneIso3 = MappaNazioneIso3(nazione)

    Dim codice As String
    codice = PREFISSO_CODICE & contactId

    Dim s As String
    s = s & "  <!-- chiave TravelSpirit (Contact id): " & XmlEscM3(contactId) & " -->" & vbCrLf
    s = s & "  <Add_ZSYS_PERSONE" & vbCrLf
    s = s & "      COCOMPANYID_K=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      COSURNAME=""" & XmlEscM3(cognome) & """" & vbCrLf
    s = s & "      CONAME=""" & XmlEscM3(nome) & """" & vbCrLf
    s = s & "      COFORGIU=""" & XmlEscM3(forma) & """" & vbCrLf
    If Len(codFiscale) > 0 Then
        s = s & "      COFISCALCODE=""" & XmlEscM3(codFiscale) & """" & vbCrLf
    End If
    If Len(piva) > 0 Then
        s = s & "      COIVA=""" & XmlEscM3(piva) & """" & vbCrLf
    End If
    s = s & "      >" & vbCrLf
    s = s & "    <BO_ZSYS_PERSONE_00005>" & vbCrLf
    s = s & "      <ZSYS_PERSONE_00005>" & vbCrLf
    s = s & "        <OFOFFICEID_K>" & XmlEscM3(codice) & "</OFOFFICEID_K>" & vbCrLf
    If Len(ofAddress) > 0 Then
        s = s & "        <OFADDRESS>" & XmlEscM3(ofAddress) & "</OFADDRESS>" & vbCrLf
    End If
    s = s & "        <OFLOCAL>" & XmlEscM3(LOCALITA_FALLBACK) & "</OFLOCAL>" & vbCrLf
    If Len(ofProv) > 0 Then
        s = s & "        <OFPROV>" & XmlEscM3(ofProv) & "</OFPROV>" & vbCrLf
    End If
    If Len(ofCap) > 0 Then
        s = s & "        <OFCAP>" & XmlEscM3(ofCap) & "</OFCAP>" & vbCrLf
    End If
    If Len(nazioneIso3) > 0 Then
        s = s & "        <OFNATION>" & XmlEscM3(nazioneIso3) & "</OFNATION>" & vbCrLf
    End If
    s = s & "      </ZSYS_PERSONE_00005>" & vbCrLf
    s = s & "    </BO_ZSYS_PERSONE_00005>" & vbCrLf
    s = s & "  </Add_ZSYS_PERSONE>" & vbCrLf

    XmlAddPersona = s
End Function

' ---------------------------------------------------------------------
' Costruisce il blocco Add_ZSYS_RAPPORTI per una riga di "Nuove aziende /
' persone" (vale per ENTRAMBI i tipi - struttura generica). ANTIPCON_K
' (Tipo rapporto), ANCONSUP (Mastro contabile), ANCATCON (Categoria
' contabile) e ANCODPAG (Codice Pagamento, aggiunto il 14/12/2026)
' vengono letti dalle colonne della riga. CompanyId e AN__NOTE (formato
' "TravelSpirit: <Contact id>", usato anche da Module1.bas per ritrovare
' il cliente in "Mappature").
'
' Nota 14/12/2026: ANCODPAG e' un campo reale del rapporto (confermato
' nel PDF di struttura ZSYS_RAPPORTI, tag n.120) - prima di questa data
' NON veniva inviato, quindi "Mappature" tornava sempre vuoto il
' "Codice Pagamento" per un cliente appena onboardato. Il "Conto
' Contabile Ricavo" (MVCONTRO) invece NON e' un campo del rapporto: lato
' Infinity si calcola come MAX sui documenti GIA ESISTENTI del cliente,
' quindi resta strutturalmente vuoto finche' non esiste almeno un
' documento - per quello il fallback per il primo documento si applica
' in Module1.bas/Carica (ApplicaDefaultMappatura), non qui.
' ---------------------------------------------------------------------
Private Function XmlAddRapporto(ws As Worksheet, r As Long) As String
    Dim contactId As String
    Dim tipoRapporto As String, mastroContabile As String, categoriaContabile As String, codicePagamento As String
    contactId = Trim$(CStr(ws.Cells(r, COL_CONTACT_ID).Value))
    tipoRapporto = ValoreOFallback(ws, r, COL_TIPO_RAPPORTO, TIPO_RAPPORTO_FALLBACK)
    mastroContabile = ValoreOFallback(ws, r, COL_MASTRO_CONTABILE, MASTRO_CONTABILE_FALLBACK)
    categoriaContabile = ValoreOFallback(ws, r, COL_CATEGORIA_CONTABILE, CATEGORIA_CONTABILE_FALLBACK)
    codicePagamento = ValoreOFallback(ws, r, COL_CODICE_PAGAMENTO, CODICE_PAGAMENTO_FALLBACK)

    Dim codice As String
    codice = PREFISSO_CODICE & contactId

    Dim s As String
    s = s & "  <Add_ZSYS_RAPPORTI" & vbCrLf
    s = s & "      ANTIPCON_K=""" & XmlEscM3(tipoRapporto) & """" & vbCrLf
    s = s & "      ANCODICE_K=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      ANCOMPANYID=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      ANOFFICEID=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      ANCONSUP=""" & XmlEscM3(mastroContabile) & """" & vbCrLf
    s = s & "      ANCATCON=""" & XmlEscM3(categoriaContabile) & """" & vbCrLf
    s = s & "      ANCODPAG=""" & XmlEscM3(codicePagamento) & """" & vbCrLf
    s = s & "      CompanyId=""" & XmlEscM3(codice) & """" & vbCrLf
    s = s & "      AN__NOTE=""" & XmlEscM3(PREFISSO_NOTA & contactId) & """" & vbCrLf
    s = s & "  />" & vbCrLf

    XmlAddRapporto = s
End Function

' ---------------------------------------------------------------------
' Rimuove dal foglio "Nuove aziende e persone" le righe gia' caricate con
' successo (dalla piu' in basso alla piu' in alto, per non sfasare gli
' indici).
' ---------------------------------------------------------------------
Private Sub CancellaRigheNuoveAziende(ws As Worksheet, righe As Object)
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
    For i = LBound(arr) To UBound(arr)
        ws.Rows(CLng(arr(i))).Delete
    Next i
End Sub

' XmlEsc e' duplicata (stesso motivo spiegato in Modulo2: in VBA "Private"
' e' privato al modulo).
Private Function XmlEscM3(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    XmlEscM3 = s
End Function
