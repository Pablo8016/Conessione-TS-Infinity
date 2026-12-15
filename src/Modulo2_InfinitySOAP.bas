Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Connessione SOAP a InfinitySyncro
' =====================================================================
' Implementa la sequenza SOAP della "Guida all'integrazione con Infinity
' Zucchetti" (connect -> initXml -> putXml -> closeXml -> doProcess ->
' checkDoProcess -> getXmlLength/getXml) contro il server di TEST S-CAPE
' (credenziali in dati_integrazione_cliente.txt).
'
' Due macro pubbliche, assegnabili a pulsanti nel foglio "Main":
'
'   TestConnessioneInfinity  - connect + initXml + closeXml su ZSYS_DOCUMENTI,
'                              solo per verificare credenziali/rete. Non invia dati.
'
'   InviaInfinity            - chiede di selezionare uno o piu' file XML
'                              gia' generati da "Carica" e li invia al
'                              server, registrando l'esito nel foglio
'                              unico "Log" (tipo "Log Infinity"). Oggi
'                              "Carica" genera solo ZSYS_DOCUMENTI_*.xml
'                              (gli incassi sono gestiti da amministrazione
'                              con un flusso di lavoro separato); il riconoscimento
'                              del prefisso "ZSYS_INCASSI" resta solo per
'                              compatibilita'.
'
' sAtomicLevel="ENTITY": valore usato nell'esempio ufficiale Zucchetti per
' un singolo bo (aziende); non confermato esplicitamente per ZSYS_DOCUMENTI/
' ZSYS_INCASSI - primo punto da rivedere in caso di errore legato a questo
' parametro (vedi "para pedir a tecnicos de Zucchetti.md").
'
' Foglio di log UNICO "Log" (colonna "Tipo" distingue la provenienza),
' gestito qui (OttieniFoglioLog/RegistraLog, Public, richiamate anche da
' Module1.bas e Modulo3_NuoveAziende.bas). Tipi in uso:
'   "Log Infinity"                  - invii ZSYS_DOCUMENTI (questo modulo)
'   "Log Nuove Aziende"              - onboarding ZSYS_AZIENDE/PERSONE/RAPPORTI (Modulo3)
'   "Log Aggiornamento Anagrafiche"  - refresh "Mappature" da Infinity (Module1)
'   "Log Lettura Documenti"          - refresh "Base Consolidata" da Infinity (Module1)
' Nuovi tipi si aggiungono passando una stringa diversa a RegistraLog, senza
' modificare la struttura del foglio.
'
' 14/12/2026: InfGetXmlLength e il polling in InviaInfinity resi piu'
' difensivi - un primo test di InviaInfinity falliva con il solo
' messaggio generico "ERRORE: Tipo non corrispondente" (errore VBA 13,
' Type Mismatch), senza nessun dettaglio utile nel log (ContextId
' presente, ma ProcessId/Esiti tutti "-", perche' il ramo ErroreFile li
' registra sempre cosi'). Causa piu' probabile: CLng(...) in
' InfGetXmlLength applicato a un valore non numerico restituito da
' getXmlLengthReturn (es. il processo doProcess non aveva ancora
' raggiunto lo stato "finished"/"error" dopo i 15 tentativi di polling,
' quindi il server non aveva ancora un log pronto da misurare). Corretto
' per: (1) non chiamare affatto getXmlLength/getXml se il polling non ha
' raggiunto uno stato finale, registrando invece un messaggio esplicito;
' (2) in InfGetXmlLength, validare con IsNumeric prima di CLng e, se non
' numerico, sollevare un errore che riporta il valore grezzo ricevuto -
' cosi' un eventuale prossimo fallimento mostra la causa reale invece del
' solo "Tipo non corrispondente".
' =====================================================================

' --- Credenziali e parametri del server di TEST S-CAPE ---
' (DA CAMBIARE con i dati di PRODUZIONE solo quando il progetto passa a
'  produzione, e solo dopo averlo deciso esplicitamente.)
Private Const INF_URL As String = "https://85344-s-cape.madeincloud.it/eahrw-test/services/InfinitySyncro"
Private Const INF_USER As String = "marco.verzucoli"
Private Const INF_PWD As String = "Firenze2023!"
Private Const INF_COMPANYID As String = "SCAPE"      ' sCompanyId (codice per web services) - invariato anche in test
Private Const INF_OWNER As String = "ZS001"           ' sOwner (codice applicazione registrata)
Private Const INF_ATOMIC_LEVEL As String = "ENTITY"   ' sAtomicLevel - vedi nota sopra
Private Const INF_NS As String = "http://services.syncro.infinity.zucchetti.it"

' Numero massimo di tentativi di polling su checkDoProcess, con 2 secondi
' di attesa tra uno e l'altro (il processo doProcess puo' essere asincrono).
Private Const INF_MAX_POLL_TENTATIVI As Long = 15

Private Const TIPO_LOG_INFINITY As String = "Log Infinity"

' =======================================================================
' MACRO 1: test rapido di connessione (nessun invio di dati)
' =======================================================================
Public Sub TestConnessioneInfinity()
    On Error GoTo ErroreTest
    Dim contextId As String, esitoInit As String, esitoClose As String

    Application.StatusBar = "Test di connessione a Infinity in corso..."
    contextId = InfConnect()
    esitoInit = InfInitXml(contextId, "ZSYS_DOCUMENTI")
    esitoClose = InfCloseXml(contextId, "ZSYS_DOCUMENTI")
    Application.StatusBar = False

    MsgBox "Test di connessione riuscito." & vbCrLf & _
           "ContextId ottenuto: " & contextId & vbCrLf & _
           "Esito initXml (azione ZSYS_DOCUMENTI): " & esitoInit & vbCrLf & _
           "Esito closeXml: " & esitoClose & vbCrLf & vbCrLf & _
           "Se entrambi gli esiti sono 0, le credenziali, la rete e la configurazione " & _
           "dell'azione su bo ZSYS_DOCUMENTI lato Infinity sono corrette.", vbInformation
    Exit Sub

ErroreTest:
    Application.StatusBar = False
    MsgBox "Test di connessione FALLITO:" & vbCrLf & Err.Description, vbCritical
End Sub

' =======================================================================
' MACRO 2: invia a Infinity uno o due file XML gia' generati da "Carica"
' =======================================================================
Public Sub InviaInfinity()
    Dim fd As FileDialog
    Dim files As Variant

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Seleziona i file XML da inviare a Infinity (ZSYS_DOCUMENTI_*.xml e/o ZSYS_INCASSI_*.xml)"
        .Filters.Clear
        .Filters.Add "File XML", "*.xml"
        .AllowMultiSelect = True
        If .Show <> -1 Then Exit Sub
        Set files = .SelectedItems   ' SelectedItems e' un OGGETTO (collezione): serve Set, non "=" (altrimenti Errore 450)
    End With

    Dim contextId As String
    Dim nInviati As Long, nErrori As Long

    On Error GoTo ErroreConnect
    Application.StatusBar = "Connessione al server Infinity..."
    contextId = InfConnect()
    On Error GoTo 0

    Dim i As Long
    For i = 1 To files.Count
        Dim percorsoFile As String, nomeFile As String, azione As String
        percorsoFile = CStr(files(i))
        nomeFile = Mid$(percorsoFile, InStrRev(percorsoFile, Application.PathSeparator) + 1)

        If UCase$(Left$(nomeFile, 14)) = "ZSYS_DOCUMENTI" Then
            azione = "ZSYS_DOCUMENTI"
        ElseIf UCase$(Left$(nomeFile, 12)) = "ZSYS_INCASSI" Then
            azione = "ZSYS_INCASSI"
        Else
            RegistraLog TIPO_LOG_INFINITY, nomeFile, "-", contextId, "-", "-", "-", "-", "-", _
                "File ignorato: il nome non inizia con ZSYS_DOCUMENTI o ZSYS_INCASSI, impossibile dedurre l'azione su bo."
            nErrori = nErrori + 1
            GoTo ProssimoFile
        End If

        Dim contenutoXml As String
        contenutoXml = LeggiFileTesto(percorsoFile)

        Dim esitoInit As String, esitoPut As String, esitoClose As String
        Dim processId As String, statoProc As String, logDecod As String

        On Error GoTo ErroreFile
        Application.StatusBar = "Invio " & nomeFile & " (azione " & azione & ")..."

        esitoInit = InfInitXml(contextId, azione)
        esitoPut = InfPutXml(contextId, azione, contenutoXml)
        esitoClose = InfCloseXml(contextId, azione)
        processId = InfDoProcess(contextId, azione)

        ' polling di checkDoProcess: il processo di import puo' essere asincrono
        Dim tentativi As Long
        statoProc = ""
        For tentativi = 1 To INF_MAX_POLL_TENTATIVI
            statoProc = InfCheckDoProcess(contextId, processId)
            If LCase$(statoProc) = "finished" Or LCase$(statoProc) = "error" Then Exit For
            Application.Wait Now + TimeSerial(0, 0, 2)
        Next tentativi

        ' 14/12/2026: se il polling non ha raggiunto uno stato finale
        ' ("finished"/"error") entro INF_MAX_POLL_TENTATIVI tentativi, NON
        ' si chiama getXmlLength/getXml - il server potrebbe non avere
        ' ancora un log pronto, e il valore restituito potrebbe non essere
        ' numerico (causa sospetta del bug "Tipo non corrispondente" visto
        ' in test il 14/12/2026). Si registra invece un messaggio esplicito,
        ' e il file NON si considera inviato con successo (resta dov'era).
        Dim lunghezzaLog As Long
        If LCase$(statoProc) = "finished" Or LCase$(statoProc) = "error" Then
            lunghezzaLog = InfGetXmlLength(contextId, processId, azione)
            If lunghezzaLog > 0 Then
                logDecod = InfGetXml(contextId, processId, azione, 0, lunghezzaLog)
            Else
                logDecod = "(log di importazione vuoto)"
            End If
        Else
            lunghezzaLog = 0
            logDecod = "Il processo non ha raggiunto lo stato 'finished'/'error' dopo " & _
                INF_MAX_POLL_TENTATIVI & " tentativi di polling (circa " & (INF_MAX_POLL_TENTATIVI * 2) & _
                " secondi). Ultimo stato rilevato da checkDoProcess: '" & statoProc & "'."
        End If

        RegistraLog TIPO_LOG_INFINITY, nomeFile, azione, contextId, processId, esitoInit, esitoPut, esitoClose, statoProc, logDecod

        ' "Processato con successo" = stato processo non 'error' E il log di
        ' importazione decodificato non contiene la parola 'error' (alcuni
        ' errori riga per riga arrivano cosi', anche con stato "finished").
        Dim inviatoConSuccesso As Boolean
        inviatoConSuccesso = (LCase$(statoProc) = "finished") And (InStr(1, logDecod, "error", vbTextCompare) = 0)

        If inviatoConSuccesso Then
            nInviati = nInviati + 1
            SpostaFileInStorico percorsoFile
        Else
            nErrori = nErrori + 1
        End If
        On Error GoTo 0
        GoTo ProssimoFile

ErroreFile:
        RegistraLog TIPO_LOG_INFINITY, nomeFile, azione, contextId, "-", "-", "-", "-", "-", "ERRORE: " & Err.Description
        nErrori = nErrori + 1
        On Error GoTo 0

ProssimoFile:
    Next i

    Application.StatusBar = False

    ' 15/12/2026: flusso visivo "pokayoke" (Modulo7_FlussoVisivo.bas) -
    ' se TUTTI i file sono stati inviati con successo (nessun errore),
    ' il processo e' concluso: si torna al Passo 1 (Aggiorna). Se e'
    ' rimasto anche un solo errore, si resta al Passo 5 (Invia a
    ' Infinity) per permettere di correggere e ritentare l'invio.
    If nErrori = 0 Then ImpostaPassoFlusso 1

    MsgBox "Invio a Infinity completato." & vbCrLf & _
           "File inviati con successo: " & nInviati & " (spostati in 'Storico\enviados')" & vbCrLf & _
           "File con errori: " & nErrori & " (rimasti dove erano, da verificare)" & vbCrLf & vbCrLf & _
           "Dettaglio completo (ContextId, ProcessId, esiti e log decodificato) nel foglio 'Log' (Tipo = '" & TIPO_LOG_INFINITY & "').", vbInformation
    OttieniFoglioLog.Activate
    Exit Sub

ErroreConnect:
    Application.StatusBar = False
    MsgBox "Non sono riuscito a connettermi al server Infinity (metodo connect):" & vbCrLf & Err.Description, vbCritical
End Sub

' =======================================================================
' Archiviazione: sposta il file XML gia' inviato con successo in una
' sottocartella "Storico\enviados", creata dentro alla STESSA cartella da
' cui il file e' stato preso. Se lo spostamento fallisce, il file resta
' dov'era: non si considera un errore di invio (gia' registrato nel log),
' si perde solo l'archiviazione automatica.
' =======================================================================
Private Sub SpostaFileInStorico(percorsoFile As String)
    On Error Resume Next   ' l'archiviazione non deve mai far fallire InviaInfinity

    Dim posUltimoSep As Long
    posUltimoSep = InStrRev(percorsoFile, Application.PathSeparator)
    If posUltimoSep = 0 Then Exit Sub   ' percorso anomalo, non dovrebbe succedere

    Dim cartellaBase As String, nomeFile As String
    cartellaBase = Left$(percorsoFile, posUltimoSep)
    nomeFile = Mid$(percorsoFile, posUltimoSep + 1)

    Dim cartellaStorico As String, cartellaEnviados As String
    cartellaStorico = cartellaBase & "Storico" & Application.PathSeparator
    cartellaEnviados = cartellaStorico & "enviados" & Application.PathSeparator

    CreaCartellaSeNonEsiste cartellaStorico
    CreaCartellaSeNonEsiste cartellaEnviados

    Dim destinazione As String
    destinazione = cartellaEnviados & nomeFile

    ' se esiste gia' un file con lo stesso nome in "enviados" (es. stesso
    ' secondo esatto, o rilanciato lo stesso file), aggiunge un suffisso
    ' invece di sovrascriverlo o perdere lo spostamento.
    If Len(Dir$(destinazione)) > 0 Then
        Dim base As String, estensione As String, punto As Long
        punto = InStrRev(nomeFile, ".")
        If punto > 0 Then
            base = Left$(nomeFile, punto - 1)
            estensione = Mid$(nomeFile, punto)
        Else
            base = nomeFile
            estensione = ""
        End If
        destinazione = cartellaEnviados & base & "_" & Format(Now, "hhmmss") & estensione
    End If

    Name percorsoFile As destinazione
    On Error GoTo 0
End Sub

Private Sub CreaCartellaSeNonEsiste(percorso As String)
    Dim p As String
    p = percorso
    If Right$(p, 1) = Application.PathSeparator Then p = Left$(p, Len(p) - 1)
    If Len(p) = 0 Then Exit Sub
    If Len(Dir$(p, vbDirectory)) = 0 Then MkDir p
End Sub

' =======================================================================
' Foglio di log UNICO ("Log", con colonna "Tipo"). Creato al primo
' utilizzo se non esiste gia'. PUBLIC: richiamato anche da Module1.bas e
' Modulo3_NuoveAziende.bas.
' =======================================================================
Public Function OttieniFoglioLog() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Log")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Log"
        ws.Cells(1, 1).Value = "Tipo"
        ws.Cells(1, 2).Value = "Data/Ora"
        ws.Cells(1, 3).Value = "File / Azione (bo)"
        ws.Cells(1, 4).Value = "ContextId"
        ws.Cells(1, 5).Value = "ProcessId"
        ws.Cells(1, 6).Value = "Esito initXml"
        ws.Cells(1, 7).Value = "Esito putXml"
        ws.Cells(1, 8).Value = "Esito closeXml"
        ws.Cells(1, 9).Value = "Stato processo"
        ws.Cells(1, 10).Value = "Dettaglio / Log importazione"
        ws.Rows(1).Font.Bold = True
        ws.Columns("A:I").AutoFit
        ws.Columns("J").ColumnWidth = 80
        ws.Columns("J").WrapText = True
    End If
    Set OttieniFoglioLog = ws
End Function

' tipo         : "Log Infinity" / "Log Nuove Aziende" / "Log Aggiornamento
'                Anagrafiche" / "Log Lettura Documenti" / un nuovo tipo futuro
' fileOAzione  : nome file (se rilevante) - "" se non applicabile
' azione       : azione/bo coinvolto (es. "ZSYS_DOCUMENTI", "ZSYS_AZIENDE",
'                "zsys_qelenco_clienti_webservices_TabularQuery")
' contextId/processId/esitoInit/esitoPut/esitoClose/statoProcesso: come da
'                protocollo SOAP InfinitySyncro - "-" se non applicabile
' dettaglio    : log di importazione decodificato, o messaggio di
'                errore/esito rilevante per quel tipo di log.
Public Sub RegistraLog(ByVal tipo As String, ByVal fileOAzione As String, ByVal azione As String, _
                        ByVal contextId As String, ByVal processId As String, ByVal esitoInit As String, _
                        ByVal esitoPut As String, ByVal esitoClose As String, ByVal statoProcesso As String, _
                        ByVal dettaglio As String)
    Dim ws As Worksheet
    Set ws = OttieniFoglioLog()
    Dim r As Long
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = tipo
    ws.Cells(r, 2).Value = Now
    ws.Cells(r, 2).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    If Len(fileOAzione) > 0 Then
        ws.Cells(r, 3).Value = fileOAzione & " / " & azione
    Else
        ws.Cells(r, 3).Value = azione
    End If
    ws.Cells(r, 4).Value = contextId
    ws.Cells(r, 5).Value = processId
    ws.Cells(r, 6).Value = esitoInit
    ws.Cells(r, 7).Value = esitoPut
    ws.Cells(r, 8).Value = esitoClose
    ws.Cells(r, 9).Value = statoProcesso
    ws.Cells(r, 10).Value = dettaglio
End Sub

' =======================================================================
' Lettura del file XML gia' generato da "Carica" (Module1)
' =======================================================================
' Usa Line Input (come il resto del progetto usa Print# per scrivere),
' cosi' la rilettura usa la stessa codifica ANSI di sistema con cui il
' file e' stato scritto. La conversione a UTF-8 avviene solo al momento
' dell'invio (Base64EncodeUTF8).
Private Function LeggiFileTesto(percorso As String) As String
    Dim ff As Integer, riga As String, risultato As String
    ff = FreeFile
    Open percorso For Input As #ff
    Do While Not EOF(ff)
        Line Input #ff, riga
        risultato = risultato & riga & vbCrLf
    Loop
    Close #ff
    LeggiFileTesto = risultato
End Function

' =======================================================================
' Chiamate SOAP a InfinitySyncro (una funzione pubblica per metodo)
' =======================================================================
Public Function InfConnect() As String
    Dim body As String
    body = "<ser:connect>" & _
           "<sUser>" & XmlEsc(INF_USER) & "</sUser>" & _
           "<sPwd>" & XmlEsc(INF_PWD) & "</sPwd>" & _
           "<sCompanyId>" & XmlEsc(INF_COMPANYID) & "</sCompanyId>" & _
           "</ser:connect>"
    InfConnect = ExtractReturn(SoapCall(body, "connect"), "connectReturn")
End Function

Public Function InfInitXml(contextId As String, azione As String) As String
    Dim body As String
    body = "<ser:initXml>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sAction>" & XmlEsc(azione) & "</sAction>" & _
           "</ser:initXml>"
    InfInitXml = ExtractReturn(SoapCall(body, "initXml"), "initXmlReturn")
End Function

Public Function InfPutXml(contextId As String, azione As String, xmlContent As String) As String
    Dim b64 As String
    b64 = Base64EncodeUTF8(xmlContent)
    Dim body As String
    body = "<ser:putXml>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sAction>" & XmlEsc(azione) & "</sAction>" & _
           "<bXml>" & b64 & "</bXml>" & _
           "<sFlags>0</sFlags>" & _
           "</ser:putXml>"
    InfPutXml = ExtractReturn(SoapCall(body, "putXml"), "putXmlReturn")
End Function

Public Function InfCloseXml(contextId As String, azione As String) As String
    Dim body As String
    body = "<ser:closeXml>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sAction>" & XmlEsc(azione) & "</sAction>" & _
           "</ser:closeXml>"
    InfCloseXml = ExtractReturn(SoapCall(body, "closeXml"), "closeXmlReturn")
End Function

Public Function InfDoProcess(contextId As String, azioneList As String) As String
    Dim body As String
    body = "<ser:doProcess>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sActionList>" & XmlEsc(azioneList) & "</sActionList>" & _
           "<sAtomicLevel>" & INF_ATOMIC_LEVEL & "</sAtomicLevel>" & _
           "<sOwner>" & XmlEsc(INF_OWNER) & "</sOwner>" & _
           "</ser:doProcess>"
    InfDoProcess = ExtractReturn(SoapCall(body, "doProcess"), "doProcessReturn")
End Function

Public Function InfCheckDoProcess(contextId As String, processId As String) As String
    Dim body As String
    body = "<ser:checkDoProcess>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sProcessId>" & XmlEsc(processId) & "</sProcessId>" & _
           "</ser:checkDoProcess>"
    InfCheckDoProcess = ExtractReturn(SoapCall(body, "checkDoProcess"), "checkDoProcessReturn")
End Function

' 14/12/2026: validazione aggiunta prima di CLng - un valore non numerico
' in getXmlLengthReturn (es. "" se il processo non e' ancora pronto)
' faceva fallire CLng con il generico errore VBA 13 "Type Mismatch"
' ("Tipo non corrispondente" in italiano), senza nessun dettaglio nel
' log. Ora, se il valore non e' numerico, si solleva un errore che
' riporta il valore grezzo ricevuto dal server.
Public Function InfGetXmlLength(contextId As String, processId As String, azione As String) As Long
    Dim body As String
    body = "<ser:getXmlLength>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sProcessId>" & XmlEsc(processId) & "</sProcessId>" & _
           "<sAction>" & XmlEsc(azione) & "</sAction>" & _
           "</ser:getXmlLength>"
    Dim rawValue As String
    rawValue = ExtractReturn(SoapCall(body, "getXmlLength"), "getXmlLengthReturn")
    If IsNumeric(rawValue) Then
        InfGetXmlLength = CLng(rawValue)
    Else
        Err.Raise vbObjectError + 1003, "InfGetXmlLength", _
            "getXmlLength ha restituito un valore non numerico ('" & rawValue & "'), impossibile convertirlo in lunghezza."
    End If
End Function

Public Function InfGetXml(contextId As String, processId As String, azione As String, lFrom As Long, lTo As Long) As String
    Dim body As String
    body = "<ser:getXml>" & _
           "<sContextId>" & XmlEsc(contextId) & "</sContextId>" & _
           "<sProcessId>" & XmlEsc(processId) & "</sProcessId>" & _
           "<sAction>" & XmlEsc(azione) & "</sAction>" & _
           "<lFrom>" & lFrom & "</lFrom>" & _
           "<lTo>" & lTo & "</lTo>" & _
           "<sFlags>0</sFlags>" & _
           "</ser:getXml>"
    Dim b64 As String
    b64 = ExtractReturn(SoapCall(body, "getXml"), "getXmlReturn")
    InfGetXml = Base64DecodeToUTF8(b64)
End Function

' =======================================================================
' Motore SOAP/HTTP condiviso
' =======================================================================
Private Function SoapCall(bodyInner As String, nomeMetodo As String) As String
    Dim env As String
    env = "<?xml version=""1.0"" encoding=""UTF-8""?>" & _
          "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ser=""" & INF_NS & """>" & _
          "<soapenv:Header/>" & _
          "<soapenv:Body>" & bodyInner & "</soapenv:Body>" & _
          "</soapenv:Envelope>"

    ' NB: si usa MSXML2.XMLHTTP (non ServerXMLHTTP) perche' rispetta le
    ' impostazioni di proxy di Windows (le stesse del browser dell'utente).
    ' ServerXMLHTTP usa una propria configurazione di rete a livello di
    ' sistema, che su reti aziendali con proxy spesso fallisce.
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "POST", INF_URL, False
    http.setRequestHeader "Content-Type", "text/xml; charset=utf-8"
    http.setRequestHeader "SOAPAction", ""
    On Error Resume Next   ' setTimeouts non e' garantito su tutte le versioni di MSXML2.XMLHTTP
    http.setTimeouts 10000, 10000, 20000, 60000
    On Error GoTo 0
    http.send StringToUTF8Bytes(env)

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 1000, "SoapCall", _
            nomeMetodo & ": il server ha risposto con HTTP " & http.Status & " (" & http.statusText & ")." & vbCrLf & http.responseText
    End If

    SoapCall = http.responseText

    ' controlla se la risposta e' un SOAP Fault
    Dim domCheck As Object, faultNode As Object, fsNode As Object
    Set domCheck = CreateObject("MSXML2.DOMDocument.6.0")
    domCheck.async = False
    domCheck.LoadXML SoapCall
    domCheck.setProperty "SelectionLanguage", "XPath"
    Set faultNode = domCheck.SelectSingleNode("//*[local-name()='Fault']")
    If Not faultNode Is Nothing Then
        Set fsNode = domCheck.SelectSingleNode("//*[local-name()='faultstring']")
        Dim descrizione As String
        If Not fsNode Is Nothing Then descrizione = fsNode.Text Else descrizione = faultNode.XML
        Err.Raise vbObjectError + 1001, "SoapCall", nomeMetodo & " ha restituito un SOAP Fault: " & descrizione
    End If
End Function

Private Function ExtractReturn(xmlRisposta As String, nomeTag As String) As String
    Dim dom As Object, n As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.LoadXML xmlRisposta
    dom.setProperty "SelectionLanguage", "XPath"
    Set n = dom.SelectSingleNode("//*[local-name()='" & nomeTag & "']")
    If n Is Nothing Then
        Err.Raise vbObjectError + 1002, "ExtractReturn", _
            "Tag '" & nomeTag & "' non trovato nella risposta del server:" & vbCrLf & xmlRisposta
    End If
    ExtractReturn = n.Text
End Function

' =======================================================================
' Utilita': escape XML, conversione stringa<->UTF-8<->Base64
' (XmlEsc e' duplicata rispetto a Module1: in VBA "Private" e' privato al
'  modulo, quindi non e' richiamabile da un modulo diverso senza renderla
'  Public - si preferisce non toccare Module1 piu' del necessario.)
' =======================================================================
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
    streamObj.Position = 3 ' salta il BOM UTF-8 (EF BB BF) che ADODB.Stream inserisce sempre
    Dim raw() As Byte
    raw = streamObj.Read
    streamObj.Close
    StringToUTF8Bytes = raw
End Function

Private Function Base64EncodeUTF8(ByVal s As String) As String
    Dim bytes() As Byte
    bytes = StringToUTF8Bytes(s)
    Dim dom As Object, nodeEl As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    Set nodeEl = dom.createElement("b64")
    nodeEl.DataType = "bin.base64"
    nodeEl.nodeTypedValue = bytes
    Base64EncodeUTF8 = nodeEl.Text
End Function

Private Function Base64DecodeToUTF8(ByVal b64 As String) As String
    Dim dom As Object, nodeEl As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    Set nodeEl = dom.createElement("b64")
    nodeEl.DataType = "bin.base64"
    nodeEl.Text = b64

    Dim bytes() As Byte
    bytes = nodeEl.nodeTypedValue

    Dim haBytes As Boolean
    On Error Resume Next
    haBytes = (UBound(bytes) >= 0)
    On Error GoTo 0
    If Not haBytes Then
        Base64DecodeToUTF8 = ""
        Exit Function
    End If

    Dim streamObj As Object
    Set streamObj = CreateObject("ADODB.Stream")
    streamObj.Type = 1 ' adTypeBinary
    streamObj.Open
    streamObj.Write bytes
    streamObj.Position = 0
    streamObj.Type = 2 ' adTypeText
    streamObj.Charset = "utf-8"
    Base64DecodeToUTF8 = streamObj.ReadText
    streamObj.Close
End Function
