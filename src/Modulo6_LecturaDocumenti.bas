Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Lettura documenti (ZSYS_DOCUMENTI) via WebServices
' =====================================================================
' Servizio Zucchetti in SOLA LETTURA, analogo a quello delle
' anagrafiche/rapporti (vedi Modulo5_LecturaAnagrafiche.bas), ma su
' ZSYS_DOCUMENTI.
'
' WSDL: https://85344-s-cape.madeincloud.it/eahrw-test/servlet/SQLDataProviderServer/SERVLET1/zsys_qelenco_documenti_webservices?wsdl
' Endpoint SOAP: https://85344-s-cape.madeincloud.it:443/eahrw-test/servlet/SQLDataProviderServer/zsys_qelenco_documenti_webservices
' Namespace: http://zsys_qelenco_documenti_webservices.ws.localhost/
' (indirizzo/namespace dedotti per analogia con zsys_qelenco_clienti_webservices -
' NON ancora confermati scaricando il WSDL con ScaricaWSDL_LetturaDocumenti,
' vedi sotto - DA VERIFICARE al primo test reale)
'
' Operazione usata: zsys_qelenco_documenti_webservices_TabularQuery
' (stesso pattern della query anagrafiche: risposta <Records><item>...).
'
' CAMPI DI OUTPUT per riga (un item per riga di DETTAGLIO documento -
' testata+riga di dettaglio "appiattite" insieme in un solo elemento; nel
' nostro caso d'uso ogni documento ha SEMPRE una sola riga di dettaglio -
' vedi XmlAddDocumento in Module1.bas, CPROWNUM_K fisso a 1 - quindi in
' pratica ogni MVSERIAL_K compare in un solo item, ma il codice sotto non
' lo assume ciecamente: segnala nel Log se mai trovasse piu' di un item
' per lo stesso MVSERIAL_K):
'   Testata: MVSERIAL_K, MVTIPDOC, MVFLVEAC, MVCLADOC, MVNUMDOC, MVDATDOC,
'            MVDATREG, MVALFDOC, MVTIPSOG, MVTIPCON, MVCODCON, MVDATCIV,
'            MVCODVAL, MVCODPAG, MVFLPROV
'   Riga:    CPROWNUM_K, MVNUMRIF_K, MVCODICE, MVDESART, MVQTAMOV,
'            MVPREZZO, MVSCONT1, MVSCONT2, MVCODIVA, MVCONTRO
'
' PARAMETRI DI INPUT (tutti facoltativi - se non valorizzato, nessun
' filtro applicato):
'   m_UserName, m_Password, m_Company   - credenziali (QWS_USER/QWS_PWD/
'       QWS_COMPANY sotto - DUPLICATE da Modulo5_LecturaAnagrafiche.bas,
'       stesso servizio SQLDataProviderServer: NON ANCORA CONFERMATO se
'       sono davvero le stesse o se serve un utente dedicato per questo
'       servizio documenti - verificare al primo test reale e tenerle
'       allineate a mano con le costanti omonime in Modulo5 se cambiano).
'   pMVSERIAL_K    - filtro su un singolo documento (chiave)
'   pMVTIPDOC      - filtro su causale documento (es. "PREF7")
'   pMVCLADOC      - filtro su classe documento
'   pMVFLVEAC      - filtro Vendita/Acquisto ("V"/"A")
'   pMVNUMDOC_DA / pMVNUMDOC_A   - intervallo numero documento
'       *** PARAMETRI NUMERICI: per passare "valore vuoto" su un
'       parametro NUMERICO va impostato "0", NON una stringa vuota
'       (diverso dal comportamento della query anagrafiche, dove tutti i
'       filtri sono stringa). Qui sotto applicato a questi due
'       (NumOrZero) - il numero di documento e' l'unico campo chiaramente
'       numerico tra i filtri. Se in futuro si scopre che anche altri
'       filtri (es. pMVALFDOC_DA/_A) sono numerici lato servizio,
'       applicare lo stesso trattamento. ***
'   pMVALFDOC_DA / pMVALFDOC_A   - intervallo serie alfanumerica documento
'   pMVDATDOC_DA / pMVDATDOC_A   - intervallo data documento (formato
'       "YYYY-MM-DD")
'   pMVDATREG      - filtro su data di registrazione
'   pMVTIPSOG      - filtro su tipo soggetto (es. "CLI")
'   pMVTIPCON      - filtro su tipo conto (es. "C")
'   pMVCODCON      - filtro su codice cliente Infinity (ANCODICE) - utile
'                     per "tutti i documenti di un cliente"
'   pMVDATCIV      - filtro su data competenza IVA
'   pMVCODVAL      - filtro su valuta
'   pMVCODPAG      - filtro su codice pagamento
'   pMVFLPROV      - filtro su stato provvisorio/confermato ("S"/"N")
'
' STATO: espone per ora SOLO le funzioni di lettura (query SOAP +
' parsing) e una funzione automatica (OttieniTuttiDocumentiArray) che
' ritorna i dati come array 2D, senza scrivere su nessun foglio: e'
' Module1.bas (Sub Aggiorna) a decidere cosa farne - vedi
' AggiornaDocumentiDaInfinity in Module1.bas, che scrive il risultato nel
' foglio "Documenti Infinity" (colonna A = Chiave, lasciata vuota per ora
' in attesa di decidere come costruirla; colonne B in poi = i 24 campi
' grezzi ricevuti da Infinity, nello stesso ordine di
' CampiTabularDocumenti sotto). NON tocca ancora "Base Consolidata":
' quella decisione (come/se integrare questi dati nel confronto con
' "Base TP") resta da prendere.
' =====================================================================

Private Const QWS_DOC_URL As String = "https://85344-s-cape.madeincloud.it:443/eahrw-test/servlet/SQLDataProviderServer/zsys_qelenco_documenti_webservices"
Private Const QWS_DOC_NS As String = "http://zsys_qelenco_documenti_webservices.ws.localhost/"

' --- Credenziali: vedi nota sopra (DUPLICATE da Modulo5, da confermare) ---
Private Const QWS_USER As String = "marco.verzucoli"
Private Const QWS_PWD As String = "Firenze2023!"
Private Const QWS_COMPANY As String = "SCAPE"

Private Const WSDL_DOC_URL As String = "https://85344-s-cape.madeincloud.it/eahrw-test/servlet/SQLDataProviderServer/SERVLET1/zsys_qelenco_documenti_webservices?wsdl"

' =======================================================================
' Scarica ed esplora il WSDL (stesso meccanismo di ScaricaWSDL_Lettura in
' Modulo5) - utile per confermare indirizzo/namespace esatti prima del
' primo test reale, visto che qui sopra sono dedotti per analogia e non
' ancora verificati.
' =======================================================================
Public Sub ScaricaWSDL_LetturaDocumenti()
    On Error GoTo ErroreGenerale
    Application.StatusBar = "Scaricamento WSDL in corso..."

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", WSDL_DOC_URL, False
    On Error Resume Next
    http.setTimeouts 10000, 10000, 20000, 60000
    On Error GoTo 0
    http.send

    If http.Status <> 200 Then
        Application.StatusBar = False
        MsgBox "Il server ha risposto con HTTP " & http.Status & " (" & http.statusText & ")." & vbCrLf & _
               "Impossibile scaricare il WSDL da questa rete.", vbCritical
        Exit Sub
    End If

    Dim wsGrezzo As Worksheet
    Set wsGrezzo = OttieniFoglio("WSDL grezzo documenti")
    wsGrezzo.Cells.Clear
    wsGrezzo.Cells(1, 1).Value = "WSDL scaricato il " & Format(Now, "dd/mm/yyyy hh:mm:ss") & " da " & WSDL_DOC_URL
    wsGrezzo.Cells(1, 1).Font.Bold = True

    Dim testoWsdl As String
    testoWsdl = http.responseText

    Dim riga As Long, pos As Long, chunk As Long
    riga = 3
    pos = 1
    chunk = 30000
    Do While pos <= Len(testoWsdl)
        wsGrezzo.Cells(riga, 1).Value = Mid$(testoWsdl, pos, chunk)
        pos = pos + chunk
        riga = riga + 1
    Loop
    wsGrezzo.Columns("A").ColumnWidth = 120

    Application.StatusBar = False
    wsGrezzo.Activate
    MsgBox "WSDL scaricato correttamente. Vedi foglio 'WSDL grezzo documenti'." & vbCrLf & _
           "Confrontare indirizzo SOAP e namespace con le costanti QWS_DOC_URL/QWS_DOC_NS in cima a questo modulo.", vbInformation
    Exit Sub

ErroreGenerale:
    Application.StatusBar = False
    MsgBox "Errore durante lo scaricamento/analisi del WSDL:" & vbCrLf & Err.Description, vbCritical
End Sub

' =======================================================================
' Interrogazione reale (zsys_qelenco_documenti_webservices_TabularQuery)
' =======================================================================

Private Function CampiTabularDocumenti() As Variant
    CampiTabularDocumenti = Array( _
        "MVSERIAL_K", "MVTIPDOC", "MVFLVEAC", "MVCLADOC", "MVNUMDOC", _
        "MVDATDOC", "MVDATREG", "MVALFDOC", "MVTIPSOG", "MVTIPCON", _
        "MVCODCON", "MVDATCIV", "MVCODVAL", "MVCODPAG", "MVFLPROV", _
        "CPROWNUM_K", "MVNUMRIF_K", "MVCODICE", "MVDESART", "MVQTAMOV", _
        "MVPREZZO", "MVSCONT1", "MVSCONT2", "MVCODIVA", "MVCONTRO")
End Function

' Espone la stessa lista a Module1.bas, cosi' le intestazioni del foglio
' "Documenti Infinity" restano allineate a questo modulo senza doverle
' duplicare a mano.
Public Function NomiCampiDocumenti() As Variant
    NomiCampiDocumenti = CampiTabularDocumenti()
End Function

' Converte un parametro NUMERICO vuoto in "0", come richiesto dal
' servizio - vedi nota in cima al modulo.
Private Function NumOrZero(ByVal s As String) As String
    If Len(Trim$(s)) = 0 Then
        NumOrZero = "0"
    Else
        NumOrZero = s
    End If
End Function

' ---------------------------------------------------------------------
' Nucleo SOAP: costruisce la richiesta, la invia e ritorna il DOM della
' risposta gia' validato (nessun errore HTTP, nessun SOAP Fault, XML ben
' formato) - stesso schema di EseguiTabularQueryDOM in Modulo5. In caso
' di problema solleva un errore VBA (Err.Raise); il chiamante intercetta
' con "On Error".
' ---------------------------------------------------------------------
Private Function EseguiTabularQueryDocumentiDOM( _
    ByVal pMVSERIAL_K As String, ByVal pMVTIPDOC As String, ByVal pMVCLADOC As String, _
    ByVal pMVFLVEAC As String, ByVal pMVNUMDOC_DA As String, ByVal pMVNUMDOC_A As String, _
    ByVal pMVALFDOC_DA As String, ByVal pMVALFDOC_A As String, ByVal pMVDATDOC_DA As String, _
    ByVal pMVDATDOC_A As String, ByVal pMVDATREG As String, ByVal pMVTIPSOG As String, _
    ByVal pMVTIPCON As String, ByVal pMVCODCON As String, ByVal pMVDATCIV As String, _
    ByVal pMVCODVAL As String, ByVal pMVCODPAG As String, ByVal pMVFLPROV As String) As Object

    Dim body As String
    body = "<tns:zsys_qelenco_documenti_webservices_TabularQuery xmlns:tns=""" & QWS_DOC_NS & """>" & _
           "<m_UserName>" & XmlEsc(QWS_USER) & "</m_UserName>" & _
           "<m_Password>" & XmlEsc(QWS_PWD) & "</m_Password>" & _
           "<m_Company>" & XmlEsc(QWS_COMPANY) & "</m_Company>" & _
           "<pMVSERIAL_K>" & XmlEsc(pMVSERIAL_K) & "</pMVSERIAL_K>" & _
           "<pMVTIPDOC>" & XmlEsc(pMVTIPDOC) & "</pMVTIPDOC>" & _
           "<pMVCLADOC>" & XmlEsc(pMVCLADOC) & "</pMVCLADOC>" & _
           "<pMVFLVEAC>" & XmlEsc(pMVFLVEAC) & "</pMVFLVEAC>" & _
           "<pMVNUMDOC_DA>" & XmlEsc(NumOrZero(pMVNUMDOC_DA)) & "</pMVNUMDOC_DA>" & _
           "<pMVNUMDOC_A>" & XmlEsc(NumOrZero(pMVNUMDOC_A)) & "</pMVNUMDOC_A>" & _
           "<pMVALFDOC_DA>" & XmlEsc(pMVALFDOC_DA) & "</pMVALFDOC_DA>" & _
           "<pMVALFDOC_A>" & XmlEsc(pMVALFDOC_A) & "</pMVALFDOC_A>" & _
           "<pMVDATDOC_DA>" & XmlEsc(pMVDATDOC_DA) & "</pMVDATDOC_DA>" & _
           "<pMVDATDOC_A>" & XmlEsc(pMVDATDOC_A) & "</pMVDATDOC_A>" & _
           "<pMVDATREG>" & XmlEsc(pMVDATREG) & "</pMVDATREG>" & _
           "<pMVTIPSOG>" & XmlEsc(pMVTIPSOG) & "</pMVTIPSOG>" & _
           "<pMVTIPCON>" & XmlEsc(pMVTIPCON) & "</pMVTIPCON>" & _
           "<pMVCODCON>" & XmlEsc(pMVCODCON) & "</pMVCODCON>" & _
           "<pMVDATCIV>" & XmlEsc(pMVDATCIV) & "</pMVDATCIV>" & _
           "<pMVCODVAL>" & XmlEsc(pMVCODVAL) & "</pMVCODVAL>" & _
           "<pMVCODPAG>" & XmlEsc(pMVCODPAG) & "</pMVCODPAG>" & _
           "<pMVFLPROV>" & XmlEsc(pMVFLPROV) & "</pMVFLPROV>" & _
           "</tns:zsys_qelenco_documenti_webservices_TabularQuery>"

    Dim env As String
    env = "<?xml version=""1.0"" encoding=""UTF-8""?>" & _
          "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & _
          "<soapenv:Body>" & body & "</soapenv:Body>" & _
          "</soapenv:Envelope>"

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "POST", QWS_DOC_URL, False
    http.setRequestHeader "Content-Type", "text/xml; charset=utf-8"
    http.setRequestHeader "SOAPAction", ""
    On Error Resume Next
    http.setTimeouts 10000, 10000, 20000, 120000
    On Error GoTo 0
    http.send StringToUTF8Bytes(env)

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 1, "EseguiTabularQueryDocumentiDOM", _
            "Il server ha risposto con HTTP " & http.Status & " (" & http.statusText & ")."
    End If

    Dim dom As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.LoadXML http.responseText
    If dom.parseError.ErrorCode <> 0 Then
        Err.Raise vbObjectError + 2, "EseguiTabularQueryDocumentiDOM", _
            "Risposta ricevuta ma non interpretabile come XML (" & dom.parseError.reason & ")."
    End If
    dom.setProperty "SelectionLanguage", "XPath"

    Dim faultNode As Object, fsNode As Object
    Set faultNode = dom.SelectSingleNode("//*[local-name()='Fault']")
    If Not faultNode Is Nothing Then
        Set fsNode = dom.SelectSingleNode("//*[local-name()='faultstring']")
        Dim descrizione As String
        If Not fsNode Is Nothing Then descrizione = fsNode.Text Else descrizione = faultNode.XML
        Err.Raise vbObjectError + 3, "EseguiTabularQueryDocumentiDOM", "SOAP Fault: " & descrizione
    End If

    Set EseguiTabularQueryDocumentiDOM = dom
End Function

' Macro pronta per un primo test manuale: nessun filtro (tutti vuoti/0),
' estrazione completa - da usare con cautela se il volume di documenti e'
' molto alto (nessun limite righe noto, da verificare al primo test).
Public Sub Test_ConsultaDocumenti_Tutti()
    ConsultaDocumentiTabular
End Sub

Public Sub Test_ConsultaDocumenti_PerCliente(ByVal codiceClienteInfinity As String)
    ' codiceClienteInfinity = ANCODICE (codice interno Infinity del
    ' rapporto, NON il Contact id TravelSpirit) - si ricava da "Mappature".
    ConsultaDocumentiTabular pMVCODCON:=codiceClienteInfinity
End Sub

' ---------------------------------------------------------------------
' Uso MANUALE/di test: esegue l'interrogazione con i filtri indicati e
' scrive il risultato nel foglio "Lettura Documenti" (svuotato ad ogni
' esecuzione), con un MsgBox di conferma - stesso comportamento di
' ConsultaAnagraficheTabular in Modulo5.
' ---------------------------------------------------------------------
Public Sub ConsultaDocumentiTabular( _
    Optional ByVal pMVSERIAL_K As String = "", _
    Optional ByVal pMVTIPDOC As String = "", _
    Optional ByVal pMVCLADOC As String = "", _
    Optional ByVal pMVFLVEAC As String = "", _
    Optional ByVal pMVNUMDOC_DA As String = "", _
    Optional ByVal pMVNUMDOC_A As String = "", _
    Optional ByVal pMVALFDOC_DA As String = "", _
    Optional ByVal pMVALFDOC_A As String = "", _
    Optional ByVal pMVDATDOC_DA As String = "", _
    Optional ByVal pMVDATDOC_A As String = "", _
    Optional ByVal pMVDATREG As String = "", _
    Optional ByVal pMVTIPSOG As String = "", _
    Optional ByVal pMVTIPCON As String = "", _
    Optional ByVal pMVCODCON As String = "", _
    Optional ByVal pMVDATCIV As String = "", _
    Optional ByVal pMVCODVAL As String = "", _
    Optional ByVal pMVCODPAG As String = "", _
    Optional ByVal pMVFLPROV As String = "")

    On Error GoTo ErroreGenerale
    Application.StatusBar = "Interrogazione documenti Infinity in corso..."

    Dim dom As Object
    Set dom = EseguiTabularQueryDocumentiDOM(pMVSERIAL_K, pMVTIPDOC, pMVCLADOC, pMVFLVEAC, _
                                              pMVNUMDOC_DA, pMVNUMDOC_A, pMVALFDOC_DA, pMVALFDOC_A, _
                                              pMVDATDOC_DA, pMVDATDOC_A, pMVDATREG, pMVTIPSOG, _
                                              pMVTIPCON, pMVCODCON, pMVDATCIV, pMVCODVAL, _
                                              pMVCODPAG, pMVFLPROV)

    Dim nodiRiga As Object, nodoRiga As Object
    Set nodiRiga = dom.SelectNodes("//*[local-name()='Records']/*[local-name()='item']")

    Dim campi As Variant
    campi = CampiTabularDocumenti()

    Dim ws As Worksheet
    Set ws = OttieniFoglio("Lettura Documenti")
    ws.Cells.Clear

    Dim c As Long
    For c = 0 To UBound(campi)
        ws.Cells(1, c + 1).Value = campi(c)
    Next c
    ws.Rows(1).Font.Bold = True

    Dim r As Long
    r = 2
    For Each nodoRiga In nodiRiga
        For c = 0 To UBound(campi)
            Dim nodoCampo As Object
            Set nodoCampo = Nothing
            On Error Resume Next
            Set nodoCampo = nodoRiga.SelectSingleNode("*[local-name()='" & campi(c) & "']")
            On Error GoTo 0
            If Not nodoCampo Is Nothing Then ws.Cells(r, c + 1).Value = nodoCampo.Text
        Next c
        r = r + 1
    Next nodoRiga

    ws.Columns.AutoFit
    Application.StatusBar = False
    ws.Activate

    MsgBox "Interrogazione completata." & vbCrLf & _
           "Righe ricevute: " & (r - 2) & vbCrLf & _
           "Dati scritti nel foglio 'Lettura Documenti'.", vbInformation
    Exit Sub

ErroreGenerale:
    Application.StatusBar = False
    MsgBox "Errore durante l'interrogazione:" & vbCrLf & Err.Description, vbCritical
End Sub

' ---------------------------------------------------------------------
' Uso AUTOMATICO: richiamata da Module1.bas (AggiornaDocumentiDaInfinity,
' dentro "Aggiorna"). Interroga TUTTI i documenti (nessun filtro - vedi
' nota: se in futuro servisse limitare, es. solo MVFLVEAC="V" vendite, si
' puo' passare il filtro al chiamante). Ritorna un array 2D 1-based
' (righe x 24 colonne, stesso ordine di CampiTabularDocumenti) oppure un
' Variant VUOTO (non allocato - verificabile con IsEmpty) se il servizio
' ha risposto correttamente ma con 0 righe. NON scrive su nessun foglio e
' NON mostra MsgBox: e' compito del chiamante. In caso di problemi di
' rete/autenticazione/SOAP Fault, l'errore si propaga (Err.Raise) - il
' chiamante deve intercettarlo con "On Error".
' ---------------------------------------------------------------------
Public Function OttieniTuttiDocumentiArray(Optional ByVal filtroMVFLVEAC As String = "") As Variant
    Dim dom As Object
    Set dom = EseguiTabularQueryDocumentiDOM("", "", "", filtroMVFLVEAC, "", "", "", "", "", "", "", "", "", "", "", "", "", "")

    Dim nodiRiga As Object, nodoRiga As Object
    Set nodiRiga = dom.SelectNodes("//*[local-name()='Records']/*[local-name()='item']")

    Dim campi As Variant
    campi = CampiTabularDocumenti()

    If nodiRiga.Length = 0 Then Exit Function   ' ritorna un Variant vuoto (Empty)

    Dim arr() As Variant
    ReDim arr(1 To nodiRiga.Length, 1 To UBound(campi) + 1)
    Dim r As Long, c As Long
    r = 1
    For Each nodoRiga In nodiRiga
        For c = 0 To UBound(campi)
            Dim nodoCampo As Object
            Set nodoCampo = Nothing
            On Error Resume Next
            Set nodoCampo = nodoRiga.SelectSingleNode("*[local-name()='" & campi(c) & "']")
            On Error GoTo 0
            If Not nodoCampo Is Nothing Then
                arr(r, c + 1) = nodoCampo.Text
            Else
                arr(r, c + 1) = ""
            End If
        Next c
        r = r + 1
    Next nodoRiga

    OttieniTuttiDocumentiArray = arr
End Function

' =======================================================================
' Utilita' condivise (duplicate da Modulo5_LecturaAnagrafiche.bas - stesso
' schema di tutto il progetto: ogni modulo di lettura ha le sue copie
' private, per restare indipendente dagli altri).
' =======================================================================
Private Function OttieniFoglio(nome As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nome
    End If
    Set OttieniFoglio = ws
End Function

Private Function XmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    XmlEsc = s
End Function

Private Function StringToUTF8Bytes(ByVal s As String) As Byte()
    Dim streamObj As Object
    Set streamObj = CreateObject("ADODB.Stream")
    streamObj.Type = 2 ' adTypeText
    streamObj.Charset = "utf-8"
    streamObj.Open
    streamObj.WriteText s
    streamObj.Position = 0
    streamObj.Type = 1 ' adTypeBinary
    streamObj.Position = 3 ' salta il BOM UTF-8
    Dim raw() As Byte
    raw = streamObj.Read
    streamObj.Close
    StringToUTF8Bytes = raw
End Function
