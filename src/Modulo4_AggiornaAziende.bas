Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Aggiornamento di COTITLEADD sulle aziende
' GIA' ESISTENTI in Infinity (ZSYS_AZIENDE, tag Add_ZSYS_AZIENDE)
' =====================================================================
' Versione 3 (18/11/2026): layout colonne del file Confronto_contatti.xlsx,
' spazio non separabile (nbsp) tolto dagli id, righe con codice duplicato saltate.
' Versione 2 (13/11/2026): esito RIGA PER RIGA leggendo il log di Infinity.
'
' Automatizza l'intera procedura che prima si faceva a mano in SoapUI
' (vedi "SoapUI - procedura import ZSYS_AZIENDE.md"): costruzione dell'XML,
' Base64, connect -> initXml -> putXml -> closeXml -> doProcess ->
' checkDoProcess -> getXmlLength -> getXml, lettura del log.
' Riusa InfConnect (Modulo2) e InviaBatch (Modulo3).
'
' PREREQUISITI (modifiche minime a moduli esistenti):
'   Modulo3_NuoveAziende.bas:
'     - "Private Function InviaBatch"             -> "Public Function InviaBatch"
'     - "Private Function OttieniFoglioLogAziende" -> "Public Function OttieniFoglioLogAziende"
'   Modulo2_InfinitySOAP.bas: aggiungere in fondo alla sezione SOAP
'     Public Function InfAmbiente() As String
'         InfAmbiente = INF_URL
'     End Function
'
' FOGLIO DI INPUT: "Aziende Esistenti" (da creare una tantum), colonne:
'   A = Codice (Stampe contatti)          15 caratteri con zeri iniziali (formato TESTO)
'   B = Ragione sociale (Stampe contatti) solo riferimento
'   C = Partita IVA                       come in Infinity (formato TESTO) -> COIVA
'   D = Codice Fiscale                    come in Infinity (formato TESTO) -> COFISCALCODE
'   E = contact_id (id TravelSpirit)      formato TESTO (ci sono id con zero iniziale) -> COTITLEADD
'   F = Aggiornare                        scrivere "si" sulle righe da inviare
'   G = Stato                             compilata dalla macro
' (A:E si copiano cosi' come sono dal foglio "Corrispondenza Esatta" di
'  Confronto_contatti.xlsx; imposta le colonne A, C, D, E in formato Testo
'  PRIMA di incollare, per non perdere gli zeri iniziali.)
'
' P.IVA E CODICE FISCALE VENGONO INVIATI ESATTAMENTE COME SONO NELLA CELLA,
' SPAZI INIZIALI/FINALI COMPRESI: l'import cerca l'azienda confrontando il
' valore con quello memorizzato in Infinity (che in alcuni casi contiene
' spazi, es. "  IE036671"). Non togliere gli spazi dalle celle D/E.
'
' ESITO PER RIGA (colonna G), letto dal log di Infinity per ogni
' Add_ZSYS_AZIENDE (si abbina per COCOMPANYID_K):
'   "OK gg/mm/aaaa hh:mm"      aggiornata l'azienda attesa
'   "OK - ATTENZIONE: ..."     Infinity ha aggiornato un'AZIENDA DIVERSA da
'                              quella attesa (COCOMPANYID restituito diverso
'                              da COCOMPANYID_K: stessa P.IVA/CF su piu' aziende)
'                              - riga evidenziata in arancione
'   "ERRORE: ..."              Infinity non l'ha aggiornata (messaggio nel testo)
'   "SALTATA: ..."             non inviata (dati non validi)
'
' PERCHE' UN ERRORE NON FERMA PIU' L'ELABORAZIONE: nell'XML NON si invia
' COTITLE (ragione sociale). Se Infinity non trova l'azienda per P.IVA/CF
' prova a crearne una nuova e fallisce con "Inserire la ragione sociale"
' (errore 450): quindi una riga non abbinata NON crea duplicati, resta
' solo come ERRORE. Per questo la macro prosegue con i lotti successivi.
' Le righe ERRORE si possono rilanciare (le righe OK vengono saltate).
' =====================================================================

Private Const NOME_FOGLIO_AZIENDE_ESISTENTI As String = "Aziende Esistenti"
Private Const DIMENSIONE_BATCH As Long = 20

Private Const COL_CODICE As Long = 1
Private Const COL_RAGSOC As Long = 2
Private Const COL_PIVA As Long = 3
Private Const COL_CF As Long = 4
Private Const COL_TITLEADD As Long = 5
Private Const COL_AGGIORNARE As Long = 6
Private Const COL_STATO As Long = 7

Private Const LEN_CODICE As Long = 15
Private Const MAX_LEN_COIVA As Long = 12
Private Const MAX_LEN_CF As Long = 16
Private Const MAX_LEN_TITLEADD As Long = 60

' =======================================================================
' MACRO: aggiorna COTITLEADD delle aziende marcate "si" nel foglio
' =======================================================================
Public Sub AggiornaAziendeEsistenti()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(NOME_FOGLIO_AZIENDE_ESISTENTI)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Non trovo il foglio '" & NOME_FOGLIO_AZIENDE_ESISTENTI & "'.", vbCritical
        Exit Sub
    End If

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, COL_CODICE).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Il foglio '" & NOME_FOGLIO_AZIENDE_ESISTENTI & "' non ha righe.", vbExclamation
        Exit Sub
    End If

    ' --- raccoglie e valida le righe marcate "si" (le non valide vengono
    '     segnate "SALTATA" e non bloccano le altre) ---
    Dim righe As Collection
    Set righe = New Collection
    Dim r As Long, stato As String, motivo As String
    Dim nSaltate As Long, nGiaOk As Long
    Dim dizCodici As Object, codRiga As String
    Set dizCodici = CreateObject("Scripting.Dictionary")

    For r = 2 To lastRow
        If LCase$(Testo(ws, r, COL_AGGIORNARE)) = "si" Then
            stato = Testo(ws, r, COL_STATO)
            If UCase$(Left$(stato, 2)) = "OK" Then
                nGiaOk = nGiaOk + 1
            Else
                motivo = ValidaRiga(ws, r)
                codRiga = CodiceNormalizzato(ws, r)
                If Len(motivo) = 0 Then
                    ' stesso codice azienda gia' presente piu' in alto tra le righe da inviare:
                    ' si invia solo la prima (altrimenti l'esito per riga non sarebbe attribuibile)
                    If dizCodici.Exists(codRiga) Then
                        motivo = "codice " & codRiga & " duplicato (gia' presente alla riga " & dizCodici(codRiga) & ")."
                    End If
                End If
                If Len(motivo) > 0 Then
                    ws.Cells(r, COL_STATO).Value = "SALTATA: " & motivo
                    nSaltate = nSaltate + 1
                Else
                    dizCodici(codRiga) = r
                    righe.Add r
                End If
            End If
        End If
    Next r

    If righe.Count = 0 Then
        MsgBox "Nessuna riga da inviare." & vbCrLf & _
               "Saltate perche' non valide: " & nSaltate & " (vedi colonna Stato)" & vbCrLf & _
               "Gia' OK in precedenza: " & nGiaOk & vbCrLf & vbCrLf & _
               "Ricorda di scrivere 'si' nella colonna 'Aggiornare' delle righe da inviare.", vbExclamation
        Exit Sub
    End If

    ' --- conferma esplicita, con l'ambiente di destinazione ben visibile ---
    Dim url As String, ambiente As String, icona As VbMsgBoxStyle
    url = InfAmbiente()
    If InStr(1, url, "eahrw-test", vbTextCompare) > 0 Then
        ambiente = "TEST"
        icona = vbQuestion + vbYesNo
    Else
        ambiente = "PRODUZIONE !!!"
        icona = vbExclamation + vbYesNo + vbDefaultButton2
    End If

    Dim nLotti As Long
    nLotti = (righe.Count + DIMENSIONE_BATCH - 1) \ DIMENSIONE_BATCH

    If MsgBox("Verranno inviate a Infinity " & righe.Count & " aziende in " & nLotti & " lotti da max " & _
              DIMENSIONE_BATCH & " (Add_ZSYS_AZIENDE: COTITLEADD + COIVA + COFISCALCODE)." & vbCrLf & vbCrLf & _
              "AMBIENTE: " & ambiente & vbCrLf & url & vbCrLf & vbCrLf & _
              "Saltate perche' non valide: " & nSaltate & "   |   Gia' OK: " & nGiaOk & vbCrLf & vbCrLf & _
              "Procedere?", icona, "Conferma aggiornamento aziende") <> vbYes Then
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Dim wsLog As Worksheet
    Set wsLog = OttieniFoglioLogAziende()

    Dim contextId As String
    On Error GoTo ErroreConnect
    Application.StatusBar = "Connessione al server Infinity..."
    contextId = InfConnect()
    On Error GoTo 0

    ' --- invio a lotti: esito riga per riga letto dal log ---
    Dim i As Long, j As Long, fine As Long, lotto As Long
    Dim xml As String, esito As String
    Dim nOk As Long, nAttenzione As Long, nErrori As Long, nNonInLog As Long
    Dim fermato As Boolean, motivoStop As String
    Dim dizRighe As Object

    i = 1
    Do While i <= righe.Count
        lotto = lotto + 1
        fine = i + DIMENSIONE_BATCH - 1
        If fine > righe.Count Then fine = righe.Count

        Set dizRighe = CreateObject("Scripting.Dictionary")
        xml = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_AZIENDE applicationId=""ZS001"">" & vbCrLf
        For j = i To fine
            xml = xml & XmlAddAziendaEsistente(ws, CLng(righe(j)))
            dizRighe(CodiceNormalizzato(ws, CLng(righe(j)))) = CLng(righe(j))
        Next j
        xml = xml & "</ZSYS_AZIENDE>"

        Application.StatusBar = "Aggiornamento aziende: lotto " & lotto & " di " & nLotti & "..."
        esito = InviaBatch(contextId, "ZSYS_AZIENDE", xml, wsLog)

        If Not ApplicaEsitoLotto(ws, esito, dizRighe, nOk, nAttenzione, nErrori, nNonInLog) Then
            ' il log non e' interpretabile (errore di rete/SOAP/processo): si ferma
            For j = i To fine
                ws.Cells(CLng(righe(j)), COL_STATO).Value = "ERRORE lotto " & lotto & ": log non interpretabile - vedi 'Log Nuove Aziende'."
            Next j
            nErrori = nErrori + (fine - i + 1)
            fermato = True
            motivoStop = Left$(esito, 300)
            Exit Do
        End If
        i = fine + 1
    Loop

    Application.StatusBar = False
    Application.ScreenUpdating = True

    Dim msg As String
    msg = "Aggiornamento aziende " & IIf(fermato, "INTERROTTO.", "completato.") & vbCrLf & vbCrLf & _
          "Aggiornate correttamente: " & (nOk - nAttenzione) & vbCrLf & _
          "Aggiornate ma ABBINATE A UN'AZIENDA DIVERSA (arancione): " & nAttenzione & vbCrLf & _
          "Errori: " & nErrori & vbCrLf
    If nNonInLog > 0 Then msg = msg & "Righe assenti dal log (da verificare): " & nNonInLog & vbCrLf
    msg = msg & "Saltate perche' non valide: " & nSaltate & vbCrLf
    If fermato Then
        msg = msg & vbCrLf & "I lotti successivi NON sono stati inviati: la risposta di Infinity non era leggibile." & vbCrLf & _
              "Dettaglio: " & motivoStop & vbCrLf
    End If
    msg = msg & vbCrLf & "Dettaglio per riga nella colonna 'Stato'; log SOAP completo nel foglio 'Log Nuove Aziende'." & vbCrLf & _
          "Dopo l'invio verifica in Infinity che non siano comparse aziende duplicate."
    MsgBox msg, IIf(fermato Or nErrori > 0 Or nAttenzione > 0, vbExclamation, vbInformation)
    wsLog.Activate
    Exit Sub

ErroreConnect:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Non sono riuscito a connettermi al server Infinity (metodo connect):" & vbCrLf & Err.Description, vbCritical
End Sub

' ---------------------------------------------------------------------
' Legge il log del lotto (stringa restituita da InviaBatch: contiene il log
' XML decodificato, eventualmente preceduto dal prefisso "ERRORE: ...") e
' scrive l'esito di ogni riga nella colonna Stato. Ritorna False se nel
' testo non c'e' nessun log XML interpretabile (errore di rete/SOAP).
' ---------------------------------------------------------------------
Private Function ApplicaEsitoLotto(ws As Worksheet, esito As String, dizRighe As Object, _
        ByRef nOk As Long, ByRef nAttenzione As Long, ByRef nErrori As Long, ByRef nNonInLog As Long) As Boolean
    Dim p1 As Long, p2 As Long, xmlLog As String
    p1 = InStr(1, esito, "<ZSYS_AZIENDE", vbTextCompare)
    p2 = InStrRev(esito, "</ZSYS_AZIENDE>", -1, vbTextCompare)
    If p1 = 0 Or p2 = 0 Or p2 < p1 Then
        ApplicaEsitoLotto = False
        Exit Function
    End If
    xmlLog = Mid$(esito, p1, p2 + Len("</ZSYS_AZIENDE>") - p1)

    Dim dom As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.setProperty "SelectionLanguage", "XPath"
    If Not dom.LoadXML(xmlLog) Then
        ApplicaEsitoLotto = False
        Exit Function
    End If

    Dim nodi As Object, nodo As Object
    Set nodi = dom.SelectNodes("//*[local-name()='Add_ZSYS_AZIENDE']")
    If nodi.Length = 0 Then
        ApplicaEsitoLotto = False
        Exit Function
    End If

    Dim visti As Object
    Set visti = CreateObject("Scripting.Dictionary")

    Dim k As String, idInterno As String, codErr As String, msgErr As String, riga As Long
    For Each nodo In nodi
        k = AttrXml(nodo, "COCOMPANYID_K")
        idInterno = AttrXml(nodo, "COCOMPANYID")
        codErr = Replace(AttrXml(nodo, "ErrorCode"), "@@@", "")
        msgErr = Trim$(Replace(AttrXml(nodo, "NewError"), "@@@", ""))
        If Len(msgErr) = 0 Then msgErr = Trim$(Replace(AttrXml(nodo, "Error"), "@@@", ""))

        If dizRighe.Exists(k) Then
            riga = dizRighe(k)
            visti(k) = True
            If Len(codErr) > 0 Then
                If InStr(1, msgErr, "ragione sociale", vbTextCompare) > 0 Then
                    ws.Cells(riga, COL_STATO).Value = "ERRORE: azienda NON TROVATA in Infinity per P.IVA/CF (nessun duplicato creato). " & msgErr
                Else
                    ws.Cells(riga, COL_STATO).Value = "ERRORE " & codErr & ": " & msgErr
                End If
                nErrori = nErrori + 1
            ElseIf Len(idInterno) > 0 And idInterno <> k Then
                ws.Cells(riga, COL_STATO).Value = "OK - ATTENZIONE: aggiornata l'azienda " & idInterno & " invece di " & k & _
                    " (stessa P.IVA/CF su piu' aziende?) " & Format(Now, "dd/mm/yyyy hh:mm")
                ws.Cells(riga, COL_STATO).Interior.Color = RGB(255, 196, 120)
                nOk = nOk + 1
                nAttenzione = nAttenzione + 1
            Else
                ws.Cells(riga, COL_STATO).Value = "OK " & Format(Now, "dd/mm/yyyy hh:mm")
                ws.Cells(riga, COL_STATO).Interior.Pattern = xlNone
                nOk = nOk + 1
            End If
        End If
    Next nodo

    ' righe inviate ma assenti dal log
    Dim chiave As Variant
    For Each chiave In dizRighe.Keys
        If Not visti.Exists(CStr(chiave)) Then
            ws.Cells(CLng(dizRighe(chiave)), COL_STATO).Value = "DA VERIFICARE: non compare nel log di Infinity."
            nNonInLog = nNonInLog + 1
        End If
    Next chiave

    ApplicaEsitoLotto = True
End Function

' Valore di un attributo XML, "" se non esiste.
Private Function AttrXml(nodo As Object, nome As String) As String
    Dim a As Object
    Set a = nodo.Attributes.getNamedItem(nome)
    If a Is Nothing Then
        AttrXml = ""
    Else
        AttrXml = CStr(a.Text)
    End If
End Function

' ---------------------------------------------------------------------
' Controlla una riga. Ritorna "" se ok, altrimenti il motivo per cui
' va saltata.
' ---------------------------------------------------------------------
Private Function ValidaRiga(ws As Worksheet, r As Long) As String
    Dim codice As String, titleAdd As String, piva As String, cf As String
    codice = CodiceNormalizzato(ws, r)
    titleAdd = Testo(ws, r, COL_TITLEADD)
    piva = TestoGrezzo(ws, r, COL_PIVA)
    cf = TestoGrezzo(ws, r, COL_CF)

    If Len(codice) <> LEN_CODICE Then
        ValidaRiga = "codice azienda non di " & LEN_CODICE & " caratteri ('" & codice & "')."
    ElseIf Len(titleAdd) = 0 Then
        ValidaRiga = "ragione sociale supplementare (id TravelSpirit) vuota."
    ElseIf Len(titleAdd) > MAX_LEN_TITLEADD Then
        ValidaRiga = "ragione sociale supplementare oltre " & MAX_LEN_TITLEADD & " caratteri."
    ElseIf Len(Trim$(piva)) = 0 And Len(Trim$(cf)) = 0 Then
        ValidaRiga = "ne' P.IVA ne' CF: Infinity non potrebbe riconoscere l'azienda."
    ElseIf Len(piva) > MAX_LEN_COIVA Then
        ValidaRiga = "P.IVA oltre " & MAX_LEN_COIVA & " caratteri (non entra in COIVA)."
    ElseIf Len(cf) > MAX_LEN_CF Then
        ValidaRiga = "codice fiscale oltre " & MAX_LEN_CF & " caratteri."
    End If
End Function

' ---------------------------------------------------------------------
' Costruisce la riga Add_ZSYS_AZIENDE per un'azienda gia' esistente.
' COIVA e COFISCALCODE solo se valorizzati, con il valore ESATTO della
' cella (spazi compresi). NIENTE COTITLE (cosi' una riga non abbinata
' fallisce invece di creare un duplicato) e NIENTE commenti XML dentro
' il tag (bug gia' visto: rendono invalido l'intero documento).
' ---------------------------------------------------------------------
Private Function XmlAddAziendaEsistente(ws As Worksheet, r As Long) As String
    Dim s As String, piva As String, cf As String
    piva = TestoGrezzo(ws, r, COL_PIVA)
    cf = TestoGrezzo(ws, r, COL_CF)

    s = "  <Add_ZSYS_AZIENDE COCOMPANYID_K=""" & XmlEscM4(CodiceNormalizzato(ws, r)) & """" & _
        " COTITLEADD=""" & XmlEscM4(Testo(ws, r, COL_TITLEADD)) & """"
    If Len(Trim$(piva)) > 0 Then s = s & " COIVA=""" & XmlEscM4(piva) & """"
    If Len(Trim$(cf)) > 0 Then s = s & " COFISCALCODE=""" & XmlEscM4(cf) & """"
    s = s & "/>" & vbCrLf
    XmlAddAziendaEsistente = s
End Function

' Codice azienda a 15 caratteri: se e' solo numerico e piu' corto
' (zeri iniziali persi da Excel) lo riporta a 15 con zeri a sinistra.
Private Function CodiceNormalizzato(ws As Worksheet, r As Long) As String
    Dim c As String
    c = Testo(ws, r, COL_CODICE)
    If Len(c) > 0 And Len(c) < LEN_CODICE Then
        If c Like String(Len(c), "#") Then c = Right$(String(LEN_CODICE, "0") & c, LEN_CODICE)
    End If
    CodiceNormalizzato = c
End Function

' Testo della cella come mostrato, SENZA togliere gli spazi; se la colonna
' e' troppo stretta per un numero Excel restituisce "####": in quel caso
' si usa il valore.
Private Function TestoGrezzo(ws As Worksheet, r As Long, col As Long) As String
    Dim t As String
    t = ws.Cells(r, col).Text
    If Len(t) > 0 Then
        If Left$(t, 1) = "#" Then t = CStr(ws.Cells(r, col).Value)
    End If
    TestoGrezzo = t
End Function

' Come TestoGrezzo ma con spazi iniziali/finali tolti (per codici e id).
' Toglie anche lo spazio non separabile (nbsp, codice 160), che Trim$ non
' rimuove: alcuni id del file arrivano come "21277" + nbsp.
Private Function Testo(ws As Worksheet, r As Long, col As Long) As String
    Testo = Trim$(Replace(TestoGrezzo(ws, r, col), ChrW$(160), " "))
End Function

' XmlEsc duplicata (in VBA "Private" e' privato al modulo).
Private Function XmlEscM4(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    XmlEscM4 = s
End Function
