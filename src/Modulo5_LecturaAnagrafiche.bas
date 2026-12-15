Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Lettura anagrafiche/rapporti via WebServices
' =====================================================================
' Servizio Zucchetti in SOLA LETTURA: query SQL espositiva su
' aziende/persone/rapporti.
'
' WSDL: https://85344-s-cape.madeincloud.it/eahrw-test/servlet/SQLDataProviderServer/SERVLET1/zsys_qelenco_clienti_webservices?wsdl
' Endpoint SOAP: https://85344-s-cape.madeincloud.it:443/eahrw-test/servlet/SQLDataProviderServer/zsys_qelenco_clienti_webservices
' Namespace: http://zsys_qelenco_clienti_webservices.ws.localhost/
'
' Il servizio espone due operazioni, entrambe document/literal, senza
' SOAPAction:
'   - zsys_qelenco_clienti_webservices_Query : risposta in un singolo
'     <return> stringa, formato non strutturato. NON usata qui.
'   - zsys_qelenco_clienti_webservices_TabularQuery : QUESTA SI USA.
'     Risposta: <Records><item>...</item>...</Records>, con 15 campi per
'     riga (azienda/persona + rapporto, vedi CampiTabular): COCOMPANYID,
'     COTITLE, COTITLEADD, COFORGIU, COIVA, COFISCALCODE, COSURNAME,
'     CONAME, ANTIPCON, ANCODICE, ANDESCRI, AN__NOTE, ANCODIVA (Codice
'     IVA, dall'anagrafica), ANCODPAG (Codice Pagamento, dall'anagrafica),
'     MVCONTRO (Conto Contabile Ricavo, letto dai documenti del cliente
'     CON IL MAX - un cliente puo' avere righe documento con MVCONTRO
'     diverso tra loro; il MAX basta come valore di riferimento per
'     confronto/precompilazione, le eccezioni si gestiscono a mano).
'     Questi 3 campi sostituiscono il vecchio merge-preserve locale in
'     "Mappature" (Module1.bas, AggiornaMappatureDaInfinity): ora letti
'     direttamente da Infinity ad ogni "Aggiorna".
'
' PARAMETRI DI INPUT (dichiarati minOccurs="1" nello schema, ma nessun
' filtro e' in realta' obbligatorio: se non valorizzato non filtra nulla
' - quindi si passano sempre tutti, vuoti quelli che non si usano):
'   m_UserName, m_Password, m_Company   - credenziali (QWS_USER/QWS_PWD/
'                                          QWS_COMPANY sotto - locali a
'                                          questo file, non condividerle)
'   pCOCOMPANYID / pCOTITLE / pCOFORGIU / pCOIVA / pCOFISCALCODE /
'   pCOSURNAME / pCONAME                - filtri sull'anagrafica
'   pANTIPCON      - filtro tipo rapporto: "C" clienti / "F" fornitori
'                     (consigliato valorizzare sempre uno dei due,
'                     altrimenti arrivano entrambi)
'   pANCODICE      - filtro su codice rapporto (AN...)
'   pAN__NOTE      - filtro sul campo note del rapporto, in modalita' LIKE
'                     (contiene): utile per cercare per Contact id
'                     TravelSpirit una volta scritto li'
'   pANCODIVA / pANCODPAG / pMVCONTRO   - filtri sui 3 campi fiscali sopra
'   m_bCount       - SOLO nella _Query (non nella _TabularQuery): se True,
'                     presumibilmente restituisce solo il conteggio.
'                     Non rilevante qui.
'
' DUE MODALITA' D'USO (stessa logica SOAP/parsing condivisa in
' EseguiTabularQueryDOM):
'   - ConsultaAnagraficheTabular : uso MANUALE/di test, scrive il
'     risultato nel foglio "Lettura Anagrafiche" con un MsgBox di conferma.
'   - OttieniTuttiContattiArray : uso AUTOMATICO, richiamata da
'     Module1.bas dentro "Aggiorna" per ripopolare "Mappature". Ritorna i
'     dati come array 2D (senza scrivere su nessun foglio ne' mostrare
'     MsgBox); in caso di problemi di rete/autenticazione/SOAP Fault
'     solleva un errore VBA che Module1.bas intercetta con On Error senza
'     bloccare il resto di "Aggiorna". Filtro fisso: pANTIPCON="C" (solo
'     rapporti cliente - i fornitori non servono per generare documenti
'     di vendita).
'
' ScaricaWSDL_Lettura (sotto) scarica ed esplora il WSDL in 3 fogli
' ("WSDL grezzo"/"WSDL operazioni"/"WSDL messaggi"): lasciata nel modulo
' per rieseguirla in futuro se il servizio cambia, non serve per l'uso
' ordinario.
' =====================================================================

Private Const QWS_URL As String = "https://85344-s-cape.madeincloud.it:443/eahrw-test/servlet/SQLDataProviderServer/zsys_qelenco_clienti_webservices"
Private Const QWS_NS As String = "http://zsys_qelenco_clienti_webservices.ws.localhost/"

' --- Credenziali del servizio di sola lettura (ambiente TEST) - locali a
' questo file, non condividerle in chat/email/documentazione. ---
Private Const QWS_USER As String = "marco.verzucoli"
Private Const QWS_PWD As String = "Firenze2023!"
Private Const QWS_COMPANY As String = "SCAPE"

' =======================================================================
' Scarica ed esplora il WSDL (da rieseguire solo se il servizio cambia).
' =======================================================================
Private Const WSDL_URL As String = "https://85344-s-cape.madeincloud.it/eahrw-test/servlet/SQLDataProviderServer/SERVLET1/zsys_qelenco_clienti_webservices?wsdl"

Public Sub ScaricaWSDL_Lettura()
    On Error GoTo ErroreGenerale
    Application.StatusBar = "Scaricamento WSDL in corso..."

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", WSDL_URL, False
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

    Dim testoWsdl As String
    testoWsdl = http.responseText

    Dim wsGrezzo As Worksheet
    Set wsGrezzo = OttieniFoglio("WSDL grezzo")
    wsGrezzo.Cells.Clear
    wsGrezzo.Cells(1, 1).Value = "WSDL scaricato il " & Format(Now, "dd/mm/yyyy hh:mm:ss") & " da " & WSDL_URL
    wsGrezzo.Cells(1, 1).Font.Bold = True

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

    Dim wsOp As Worksheet
    Set wsOp = OttieniFoglio("WSDL operazioni")
    wsOp.Cells.Clear
    wsOp.Cells(1, 1).Value = "Operazione (wsdl:operation name)"
    wsOp.Cells(1, 2).Value = "Messaggio di input (riferimento)"
    wsOp.Cells(1, 3).Value = "Messaggio di output (riferimento)"
    wsOp.Rows(1).Font.Bold = True

    Dim dom As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.LoadXML testoWsdl
    If dom.parseError.ErrorCode <> 0 Then
        MsgBox "WSDL scaricato ma non interpretabile come XML (" & dom.parseError.reason & ")." & vbCrLf & _
               "Testo grezzo comunque disponibile nel foglio 'WSDL grezzo'.", vbExclamation
        GoTo Fine
    End If
    dom.setProperty "SelectionLanguage", "XPath"

    Dim nodiOperazione As Object, nodoOp As Object
    Set nodiOperazione = dom.SelectNodes("//*[local-name()='portType']/*[local-name()='operation']")
    Dim r As Long
    r = 2
    For Each nodoOp In nodiOperazione
        Dim nodoInput As Object, nodoOutput As Object
        Set nodoInput = Nothing: Set nodoOutput = Nothing
        On Error Resume Next
        Set nodoInput = nodoOp.SelectSingleNode("*[local-name()='input']")
        Set nodoOutput = nodoOp.SelectSingleNode("*[local-name()='output']")
        On Error GoTo 0
        wsOp.Cells(r, 1).Value = nodoOp.getAttribute("name")
        If Not nodoInput Is Nothing Then wsOp.Cells(r, 2).Value = nodoInput.getAttribute("message")
        If Not nodoOutput Is Nothing Then wsOp.Cells(r, 3).Value = nodoOutput.getAttribute("message")
        r = r + 1
    Next nodoOp
    wsOp.Columns("A:C").AutoFit

    Dim wsMsg As Worksheet
    Set wsMsg = OttieniFoglio("WSDL messaggi")
    wsMsg.Cells.Clear
    wsMsg.Cells(1, 1).Value = "Messaggio (wsdl:message name)"
    wsMsg.Cells(1, 2).Value = "Parte (part name)"
    wsMsg.Cells(1, 3).Value = "Elemento/Tipo (element o type)"
    wsMsg.Rows(1).Font.Bold = True

    Dim nodiMessaggio As Object, nodoMsg As Object, nodiParte As Object, nodoParte As Object
    Set nodiMessaggio = dom.SelectNodes("//*[local-name()='message']")
    r = 2
    For Each nodoMsg In nodiMessaggio
        Set nodiParte = nodoMsg.SelectNodes("*[local-name()='part']")
        If nodiParte.Length = 0 Then
            wsMsg.Cells(r, 1).Value = nodoMsg.getAttribute("name")
            r = r + 1
        Else
            For Each nodoParte In nodiParte
                wsMsg.Cells(r, 1).Value = nodoMsg.getAttribute("name")
                wsMsg.Cells(r, 2).Value = nodoParte.getAttribute("name")
                Dim rifElemento As String
                rifElemento = nodoParte.getAttribute("element")
                If Len(rifElemento) = 0 Then rifElemento = nodoParte.getAttribute("type")
                wsMsg.Cells(r, 3).Value = rifElemento
                r = r + 1
            Next nodoParte
        End If
    Next nodoMsg
    wsMsg.Columns("A:C").AutoFit

Fine:
    Application.StatusBar = False
    wsOp.Activate
    MsgBox "WSDL scaricato correttamente. Vedi fogli 'WSDL operazioni'/'WSDL messaggi'/'WSDL grezzo'.", vbInformation
    Exit Sub

ErroreGenerale:
    Application.StatusBar = False
    MsgBox "Errore durante lo scaricamento/analisi del WSDL:" & vbCrLf & Err.Description, vbCritical
End Sub

' =======================================================================
' Interrogazione reale (zsys_qelenco_clienti_webservices_TabularQuery)
' =======================================================================

' Elenco/ordine dei campi restituiti dalla query - lo stesso ordine e'
' usato da Module1.bas (AggiornaMappatureDaInfinity/CaricaMappature) per
' scrivere/leggere "Mappature": tenere i due moduli allineati se cambia.
Private Function CampiTabular() As Variant
    CampiTabular = Array("COCOMPANYID", "COTITLE", "COTITLEADD", "COFORGIU", "COIVA", "COFISCALCODE", _
                          "COSURNAME", "CONAME", "ANTIPCON", "ANCODICE", "ANDESCRI", "AN__NOTE", _
                          "ANCODIVA", "ANCODPAG", "MVCONTRO")
End Function

' ---------------------------------------------------------------------
' Nucleo SOAP condiviso: costruisce la richiesta, la invia e ritorna il
' DOM della risposta gia' validato (nessun errore HTTP, nessun SOAP
' Fault, XML ben formato). In caso di problema solleva un errore VBA
' (Err.Raise) con una descrizione leggibile - il chiamante lo intercetta
' con "On Error".
' ---------------------------------------------------------------------
Private Function EseguiTabularQueryDOM( _
    ByVal pCOCOMPANYID As String, ByVal pCOTITLE As String, ByVal pCOFORGIU As String, _
    ByVal pCOIVA As String, ByVal pCOFISCALCODE As String, ByVal pCOSURNAME As String, _
    ByVal pCONAME As String, ByVal pANTIPCON As String, ByVal pANCODICE As String, _
    ByVal pAN__NOTE As String, ByVal pANCODIVA As String, ByVal pANCODPAG As String, _
    ByVal pMVCONTRO As String) As Object

    Dim body As String
    body = "<tns:zsys_qelenco_clienti_webservices_TabularQuery xmlns:tns=""" & QWS_NS & """>" & _
           "<m_UserName>" & XmlEsc(QWS_USER) & "</m_UserName>" & _
           "<m_Password>" & XmlEsc(QWS_PWD) & "</m_Password>" & _
           "<m_Company>" & XmlEsc(QWS_COMPANY) & "</m_Company>" & _
           "<pCOCOMPANYID>" & XmlEsc(pCOCOMPANYID) & "</pCOCOMPANYID>" & _
           "<pCOTITLE>" & XmlEsc(pCOTITLE) & "</pCOTITLE>" & _
           "<pCOFORGIU>" & XmlEsc(pCOFORGIU) & "</pCOFORGIU>" & _
           "<pCOIVA>" & XmlEsc(pCOIVA) & "</pCOIVA>" & _
           "<pCOFISCALCODE>" & XmlEsc(pCOFISCALCODE) & "</pCOFISCALCODE>" & _
           "<pCOSURNAME>" & XmlEsc(pCOSURNAME) & "</pCOSURNAME>" & _
           "<pCONAME>" & XmlEsc(pCONAME) & "</pCONAME>" & _
           "<pANTIPCON>" & XmlEsc(pANTIPCON) & "</pANTIPCON>" & _
           "<pANCODICE>" & XmlEsc(pANCODICE) & "</pANCODICE>" & _
           "<pAN__NOTE>" & XmlEsc(pAN__NOTE) & "</pAN__NOTE>" & _
           "<pANCODIVA>" & XmlEsc(pANCODIVA) & "</pANCODIVA>" & _
           "<pANCODPAG>" & XmlEsc(pANCODPAG) & "</pANCODPAG>" & _
           "<pMVCONTRO>" & XmlEsc(pMVCONTRO) & "</pMVCONTRO>" & _
           "</tns:zsys_qelenco_clienti_webservices_TabularQuery>"

    Dim env As String
    env = "<?xml version=""1.0"" encoding=""UTF-8""?>" & _
          "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & _
          "<soapenv:Body>" & body & "</soapenv:Body>" & _
          "</soapenv:Envelope>"

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "POST", QWS_URL, False
    http.setRequestHeader "Content-Type", "text/xml; charset=utf-8"
    http.setRequestHeader "SOAPAction", ""
    On Error Resume Next
    http.setTimeouts 10000, 10000, 20000, 120000
    On Error GoTo 0
    http.send StringToUTF8Bytes(env)

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 1, "EseguiTabularQueryDOM", _
            "Il server ha risposto con HTTP " & http.Status & " (" & http.statusText & ")."
    End If

    Dim dom As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.LoadXML http.responseText
    If dom.parseError.ErrorCode <> 0 Then
        Err.Raise vbObjectError + 2, "EseguiTabularQueryDOM", _
            "Risposta ricevuta ma non interpretabile come XML (" & dom.parseError.reason & ")."
    End If
    dom.setProperty "SelectionLanguage", "XPath"

    Dim faultNode As Object, fsNode As Object
    Set faultNode = dom.SelectSingleNode("//*[local-name()='Fault']")
    If Not faultNode Is Nothing Then
        Set fsNode = dom.SelectSingleNode("//*[local-name()='faultstring']")
        Dim descrizione As String
        If Not fsNode Is Nothing Then descrizione = fsNode.Text Else descrizione = faultNode.XML
        Err.Raise vbObjectError + 3, "EseguiTabularQueryDOM", "SOAP Fault: " & descrizione
    End If

    Set EseguiTabularQueryDOM = dom
End Function

' Macro pronta da assegnare a un pulsante: esegue una query di PROVA con
' un solo filtro (pANTIPCON = "C", solo rapporti cliente, come consigliato
' da Zucchetti) e nessun altro filtro, per vedere subito dei dati reali.
' Per una ricerca mirata, usare invece direttamente la funzione
' ConsultaAnagraficheTabular (vedi sotto) dal Immediate Window (Ctrl+G)
' o da un'altra macro, passando i filtri che servono.
Public Sub Test_ConsultaAnagrafiche_Clienti()
    ConsultaAnagraficheTabular pANTIPCON:="C"
End Sub

Public Sub Test_ConsultaAnagrafiche_PerContactId(ByVal contactIdTravelSpirit As String)
    ' Cerca per il Contact id TravelSpirit nel campo AN__NOTE (LIKE),
    ' utile una volta che quel campo viene valorizzato sui rapporti.
    ConsultaAnagraficheTabular pAN__NOTE:=contactIdTravelSpirit
End Sub

' ---------------------------------------------------------------------
' Uso MANUALE/di test: esegue l'interrogazione con i filtri indicati e
' scrive il risultato nel foglio "Lettura Anagrafiche" (svuotato ad ogni
' esecuzione), con un MsgBox di conferma.
' ---------------------------------------------------------------------
Public Sub ConsultaAnagraficheTabular( _
    Optional ByVal pCOCOMPANYID As String = "", _
    Optional ByVal pCOTITLE As String = "", _
    Optional ByVal pCOFORGIU As String = "", _
    Optional ByVal pCOIVA As String = "", _
    Optional ByVal pCOFISCALCODE As String = "", _
    Optional ByVal pCOSURNAME As String = "", _
    Optional ByVal pCONAME As String = "", _
    Optional ByVal pANTIPCON As String = "", _
    Optional ByVal pANCODICE As String = "", _
    Optional ByVal pAN__NOTE As String = "", _
    Optional ByVal pANCODIVA As String = "", _
    Optional ByVal pANCODPAG As String = "", _
    Optional ByVal pMVCONTRO As String = "")

    On Error GoTo ErroreGenerale
    Application.StatusBar = "Interrogazione anagrafiche/rapporti Infinity in corso..."

    Dim dom As Object
    Set dom = EseguiTabularQueryDOM(pCOCOMPANYID, pCOTITLE, pCOFORGIU, pCOIVA, pCOFISCALCODE, _
                                    pCOSURNAME, pCONAME, pANTIPCON, pANCODICE, pAN__NOTE, _
                                    pANCODIVA, pANCODPAG, pMVCONTRO)

    Dim nodiRiga As Object, nodoRiga As Object
    Set nodiRiga = dom.SelectNodes("//*[local-name()='Records']/*[local-name()='item']")

    Dim campi As Variant
    campi = CampiTabular()

    Dim ws As Worksheet
    Set ws = OttieniFoglio("Lettura Anagrafiche")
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
           "Dati scritti nel foglio 'Lettura Anagrafiche'.", vbInformation
    Exit Sub

ErroreGenerale:
    Application.StatusBar = False
    MsgBox "Errore durante l'interrogazione:" & vbCrLf & Err.Description, vbCritical
End Sub

' ---------------------------------------------------------------------
' Uso AUTOMATICO: richiamata da Module1.bas dentro "Aggiorna" per
' ripopolare "Mappature" ad ogni aggiornamento. Interroga SOLO i rapporti
' CLIENTE (pANTIPCON="C" - i fornitori non servono per generare documenti
' di vendita). Ritorna un array 2D 1-based (righe x 15 colonne, stesso
' ordine di CampiTabular) oppure un Variant VUOTO (non allocato -
' verificabile con IsEmpty) se il servizio ha risposto correttamente ma
' con 0 righe. NON scrive su nessun foglio e NON mostra MsgBox: e'
' compito del chiamante. In caso di problemi di rete/autenticazione/SOAP
' Fault, l'errore si propaga da EseguiTabularQueryDOM (Err.Raise) - il
' chiamante deve intercettarlo con "On Error".
' ---------------------------------------------------------------------
Public Function OttieniTuttiContattiArray(Optional ByVal filtroANTIPCON As String = "C") As Variant
    Dim dom As Object
    Set dom = EseguiTabularQueryDOM("", "", "", "", "", "", "", filtroANTIPCON, "", "", "", "", "")

    Dim nodiRiga As Object, nodoRiga As Object
    Set nodiRiga = dom.SelectNodes("//*[local-name()='Records']/*[local-name()='item']")

    Dim campi As Variant
    campi = CampiTabular()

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

    OttieniTuttiContattiArray = arr
End Function

' =======================================================================
' Utilita' condivise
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
