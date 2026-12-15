Option Explicit

' =====================================================================
' TravelSpirit -> Infinity : Scrittura del Contact id TravelSpirit nel
' campo NOTE (AN__NOTE) dei RAPPORTI (ZSYS_RAPPORTI) GIA' ESISTENTI.
' =====================================================================
' Backfill una tantum per i rapporti storici (creati prima che AN__NOTE
' diventasse il campo di matching standard - vedi Module1.bas). Scrive
' SOLO il Contact id in AN__NOTE (senza prefisso), stesso meccanismo usato
' da Modulo3_NuoveAziende.bas per i rapporti nuovi.
'
' PERCHE' AN__NOTE: COTITLEADD e' sconsigliato (finisce nelle fatture
' elettroniche generate da AHRW) e non ci sono campi adatti su
' ZSYS_AZIENDE/ZSYS_PERSONE. AN__NOTE vive sul RAPPORTO (ZSYS_RAPPORTI),
' vale per Aziende e Persone, ed e' visibile in AHRW (scheda cliente, tab
' Note).
'
' COMPORTAMENTO DEL CAMPO: AN__NOTE viene SEMPRE SOVRASCRITTO da Infinity,
' mai accodato. La macro legge quindi la nota attuale (dalla query in
' lettura, Modulo5) e costruisce la NUOVA nota completa:
'   - nota vuota                 -> "<id>"
'   - nota con una riga = id     -> riga saltata (gia' presente)
'   - nota fatta solo di cifre   -> riga saltata (CONFLITTO: probabile altro
'                                   Contact id, da verificare a mano)
'   - nota con altro testo       -> testo esistente + a capo + id
'
' FLUSSO (2 macro):
'   1) PreparaRapportiEsistenti : unisce il file di matching (codice
'      azienda/persona -> Contact id) con l'export della query in lettura
'      (COCOMPANYID -> ANCODICE) e riempie il foglio "Rapporti Esistenti".
'   2) AggiornaNoteRapporti     : invia a Infinity le righe con "si".
'      AggiornaNoteRapporti_Prova invia SOLO la prima riga con "si"
'      (da usare per il primo test).
'
' FOGLI NECESSARI NEL LIBRO:
'   "Corrispondenza Esatta" : file di matching, cosi' com'e' (col A =
'        codice azienda/persona 15 cifre, col B = ragione sociale,
'        col E = contact_id). Colonne A ed E in formato TESTO.
'   "Clienti" e "Fornitori" : output di Modulo5 (ConsultaAnagraficheTabular)
'        con pANTIPCON = "C" e "F" (header: COCOMPANYID, COTITLE,
'        ANTIPCON, ANCODICE, ANDESCRI, AN__NOTE...). Le colonne vengono
'        trovate per NOME, l'ordine non conta. Se manca uno dei due fogli
'        viene saltato (con avviso).
'   "Rapporti Esistenti"    : creato/svuotato dalla macro 1.
'
' REGOLE DI SCRITTURA: la nota si scrive su TUTTI i rapporti (cliente E
' fornitore) del codice azienda/persona del file di matching: una azienda
' con rapporto C e rapporto F ottiene la nota su entrambi. Se non lo si
' vuole, mettere vuota la colonna "Aggiornare" sulle righe da escludere.
'
' CONTROLLO NOME: i codici dell'export TEST possono non coincidere con
' quelli del file di matching (provenienza diversa). La macro 1 confronta
' il nome del file di matching con COTITLEADD/ragione sociale/descrizione
' dell'export: se non hanno nemmeno una parola (4+ lettere) in comune, la
' riga NON viene marcata "si" e riceve lo stato "VERIFICARE NOME".
'
' OPERAZIONE XML: Add_ZSYS_RAPPORTI con SOLO ANTIPCON_K, ANCODICE_K e
' AN__NOTE. Update_ NON funziona (errore 401 "L'entita' non risulta
' inviata": i rapporti storici non sono nel registro di federazione).
'
' PREREQUISITI: Modulo3_NuoveAziende.bas (InviaBatch, OttieniFoglioLogAziende
' Public) e Modulo2_InfinitySOAP.bas (InfAmbiente Public) - verificare che
' esistano con questi nomi esatti prima di lanciare, se il modulo e' stato
' toccato nel frattempo.
'
' ESITO PER RIGA (colonna Stato) dopo l'invio:
'   "OK gg/mm/aaaa hh:mm"   rapporto aggiornato
'   "OK - ATTENZIONE: ...'  Infinity ha aggiornato un rapporto con ANCODICE
'                           diverso da quello inviato (riga arancione)
'   "ERRORE: ..."           non aggiornato (messaggio di Infinity nel testo)
'   "SALTATA: ..."          non inviata (dati non validi)
'   "DA VERIFICARE: ..."    inviata ma assente dal log
' Le righe OK vengono saltate ai lanci successivi; le ERRORE si possono
' rilanciare. Un errore su un lotto NON ferma i lotti successivi.
' =====================================================================

Private Const NOME_FOGLIO_MATCH As String = "Corrispondenza Esatta"
Private Const NOME_FOGLIO_CLIENTI As String = "Clienti"
Private Const NOME_FOGLIO_FORNITORI As String = "Fornitori"
Private Const NOME_FOGLIO_RAPPORTI As String = "Rapporti Esistenti"
Private Const NOME_FOGLIO_NON_TROVATI As String = "Match senza rapporto"

Private Const DIMENSIONE_BATCH As Long = 20
Private Const PREFISSO_NOTA As String = ""   ' solo il Contact id, nessun prefisso
Private Const LEN_CODICE As Long = 15

' "Corrispondenza Esatta"
Private Const MATCH_COL_CODICE As Long = 1
Private Const MATCH_COL_RAGSOC As Long = 2
Private Const MATCH_COL_CONTACT As Long = 5

' "Rapporti Esistenti"
Private Const COL_CODICE As Long = 1
Private Const COL_RAGSOC As Long = 2
Private Const COL_CONTACT As Long = 3
Private Const COL_TIPO As Long = 4
Private Const COL_NOTA As Long = 5
Private Const COL_AGGIORNARE As Long = 6
Private Const COL_STATO As Long = 7

' =======================================================================
' MACRO 1: prepara il foglio "Rapporti Esistenti"
' =======================================================================
Public Sub PreparaRapportiEsistenti()
    Dim wsMatch As Worksheet
    Set wsMatch = TrovaFoglio(NOME_FOGLIO_MATCH)
    If wsMatch Is Nothing Then
        MsgBox "Non trovo il foglio '" & NOME_FOGLIO_MATCH & "' (file di matching codice azienda/persona - Contact id).", vbCritical
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' --- 1) file di matching: codice azienda/persona (15 cifre) -> Contact id ---
    Dim dizId As Object, dizNome As Object, dizConflitti As Object
    Set dizId = CreateObject("Scripting.Dictionary")
    Set dizNome = CreateObject("Scripting.Dictionary")
    Set dizConflitti = CreateObject("Scripting.Dictionary")

    Dim lastM As Long, r As Long, cod As String, cid As String
    lastM = wsMatch.Cells(wsMatch.Rows.Count, MATCH_COL_CODICE).End(xlUp).Row
    For r = 2 To lastM
        cod = Pad15(TestoCella(wsMatch, r, MATCH_COL_CODICE))
        cid = NormId(TestoCella(wsMatch, r, MATCH_COL_CONTACT))
        If Len(cod) > 0 And Len(cid) > 0 Then
            If dizId.Exists(cod) Then
                If dizId(cod) <> cid Then dizConflitti(cod) = True
            Else
                dizId(cod) = cid
                dizNome(cod) = TestoCella(wsMatch, r, MATCH_COL_RAGSOC)
            End If
        End If
    Next r
    Dim kk As Variant
    For Each kk In dizConflitti.Keys
        dizId.Remove kk   ' stesso codice con due Contact id diversi: non si scrive nulla
    Next kk

    ' --- 2) foglio di output ---
    Dim wsOut As Worksheet
    Set wsOut = OttieniFoglioRapporti()
    Dim lastOut As Long
    lastOut = wsOut.Cells(wsOut.Rows.Count, 1).End(xlUp).Row
    If lastOut >= 2 Then
        wsOut.Range(wsOut.Cells(2, 1), wsOut.Cells(lastOut, COL_STATO)).ClearContents
        wsOut.Range(wsOut.Cells(2, 1), wsOut.Cells(lastOut, COL_STATO)).Interior.Pattern = xlNone
    End If
    wsOut.Columns(COL_CODICE).NumberFormat = "@"
    wsOut.Columns(COL_CONTACT).NumberFormat = "@"
    wsOut.Columns(COL_NOTA).NumberFormat = "@"

    ' --- 3) export della query in lettura: Clienti e Fornitori ---
    Dim nomiFogli As Variant, nf As Variant
    nomiFogli = Array(NOME_FOGLIO_CLIENTI, NOME_FOGLIO_FORNITORI)
    Dim wsSrc As Worksheet
    Dim cCo As Long, cTit As Long, cTitAdd As Long, cTip As Long, cAn As Long, cDes As Long, cNota As Long
    Dim lastS As Long, rigaOut As Long
    Dim dizVisti As Object
    Set dizVisti = CreateObject("Scripting.Dictionary")
    Dim nFogliMancanti As Long, nDaFare As Long, nNonDaFare As Long
    Dim codRapp As String, tipo As String, nota As String, ragsoc As String
    Dim nomiExport As String, agg As String, st As String
    rigaOut = 2

    For Each nf In nomiFogli
        Set wsSrc = TrovaFoglio(CStr(nf))
        If wsSrc Is Nothing Then
            nFogliMancanti = nFogliMancanti + 1
        Else
            cCo = ColonnaPerNome(wsSrc, "COCOMPANYID")
            cTit = ColonnaPerNome(wsSrc, "COTITLE")
            cTitAdd = ColonnaPerNome(wsSrc, "COTITLEADD")
            cTip = ColonnaPerNome(wsSrc, "ANTIPCON")
            cAn = ColonnaPerNome(wsSrc, "ANCODICE")
            cDes = ColonnaPerNome(wsSrc, "ANDESCRI")
            cNota = ColonnaPerNome(wsSrc, "AN__NOTE")
            If cCo = 0 Or cTip = 0 Or cAn = 0 Or cNota = 0 Then
                Application.ScreenUpdating = True
                MsgBox "Nel foglio '" & CStr(nf) & "' mancano intestazioni obbligatorie " & _
                       "(COCOMPANYID, ANTIPCON, ANCODICE, AN__NOTE).", vbCritical
                Exit Sub
            End If

            lastS = wsSrc.Cells(wsSrc.Rows.Count, cCo).End(xlUp).Row
            For r = 2 To lastS
                cod = Pad15(TestoCella(wsSrc, r, cCo))
                If Len(cod) > 0 Then
                    If dizId.Exists(cod) Then
                        codRapp = Pad15(TestoCella(wsSrc, r, cAn))
                        tipo = UCase$(TestoCella(wsSrc, r, cTip))
                        nota = ValoreCella(wsSrc, r, cNota)
                        ragsoc = ""
                        If cDes > 0 Then ragsoc = TestoCella(wsSrc, r, cDes)
                        If Len(ragsoc) = 0 And cTit > 0 Then ragsoc = TestoCella(wsSrc, r, cTit)

                        nomiExport = ragsoc
                        If cTit > 0 Then nomiExport = nomiExport & " " & TestoCella(wsSrc, r, cTit)
                        If cTitAdd > 0 Then nomiExport = nomiExport & " " & TestoCella(wsSrc, r, cTitAdd)

                        ClassificaRiga CStr(dizId(cod)), nota, CStr(dizNome(cod)), nomiExport, agg, st

                        wsOut.Cells(rigaOut, COL_CODICE).Value = codRapp
                        wsOut.Cells(rigaOut, COL_RAGSOC).Value = ragsoc
                        wsOut.Cells(rigaOut, COL_CONTACT).Value = CStr(dizId(cod))
                        wsOut.Cells(rigaOut, COL_TIPO).Value = tipo
                        wsOut.Cells(rigaOut, COL_NOTA).Value = nota
                        wsOut.Cells(rigaOut, COL_AGGIORNARE).Value = agg
                        wsOut.Cells(rigaOut, COL_STATO).Value = st
                        If agg = "si" Then
                            nDaFare = nDaFare + 1
                        Else
                            nNonDaFare = nNonDaFare + 1
                            wsOut.Range(wsOut.Cells(rigaOut, 1), wsOut.Cells(rigaOut, COL_STATO)).Interior.Color = RGB(255, 235, 156)
                        End If
                        dizVisti(cod) = True
                        rigaOut = rigaOut + 1
                    End If
                End If
            Next r
        End If
    Next nf

    ' --- 4) codici del match senza nessun rapporto nell'export ---
    Dim wsNT As Worksheet
    Set wsNT = OttieniFoglioNonTrovati()
    Dim lastNT As Long
    lastNT = wsNT.Cells(wsNT.Rows.Count, 1).End(xlUp).Row
    If lastNT >= 2 Then wsNT.Range(wsNT.Cells(2, 1), wsNT.Cells(lastNT, 3)).ClearContents
    wsNT.Columns(1).NumberFormat = "@"
    wsNT.Columns(2).NumberFormat = "@"
    Dim rigaNT As Long
    rigaNT = 2
    For Each kk In dizId.Keys
        If Not dizVisti.Exists(CStr(kk)) Then
            wsNT.Cells(rigaNT, 1).Value = CStr(kk)
            wsNT.Cells(rigaNT, 2).Value = CStr(dizId(kk))
            wsNT.Cells(rigaNT, 3).Value = CStr(dizNome(kk))
            rigaNT = rigaNT + 1
        End If
    Next kk

    wsOut.Columns("A:G").AutoFit
    wsOut.Columns(COL_RAGSOC).ColumnWidth = 50
    wsOut.Columns(COL_NOTA).ColumnWidth = 34
    wsOut.Columns(COL_STATO).ColumnWidth = 60
    Application.ScreenUpdating = True
    wsOut.Activate

    Dim msg As String
    msg = "Foglio '" & NOME_FOGLIO_RAPPORTI & "' preparato." & vbCrLf & vbCrLf & _
          "Rapporti da aggiornare (Aggiornare = si): " & nDaFare & vbCrLf & _
          "Rapporti NON da aggiornare (evidenziati in giallo, vedi Stato): " & nNonDaFare & vbCrLf & _
          "Codici del match senza nessun rapporto (foglio '" & NOME_FOGLIO_NON_TROVATI & "'): " & (rigaNT - 2) & vbCrLf
    If dizConflitti.Count > 0 Then
        msg = msg & "Codici con DUE Contact id diversi nel match (esclusi): " & dizConflitti.Count & vbCrLf
    End If
    If nFogliMancanti > 0 Then
        msg = msg & vbCrLf & "ATTENZIONE: manca " & nFogliMancanti & " foglio tra '" & NOME_FOGLIO_CLIENTI & _
              "' e '" & NOME_FOGLIO_FORNITORI & "': i rapporti di quel tipo non sono stati considerati." & vbCrLf
    End If
    MsgBox msg, vbInformation
End Sub

' ---------------------------------------------------------------------
' Decide, per un rapporto, se va aggiornato e perche' no.
'   agg = "si" oppure ""     st = testo informativo per la colonna Stato
' ---------------------------------------------------------------------
Private Sub ClassificaRiga(ByVal cid As String, ByVal nota As String, ByVal nomeMatch As String, _
                           ByVal nomiExport As String, ByRef agg As String, ByRef st As String)
    Dim tag As String
    tag = PREFISSO_NOTA & cid
    agg = ""
    st = ""

    If Not NomiCompatibili(nomeMatch, nomiExport) Then
        st = "VERIFICARE NOME: nel match '" & nomeMatch & "', in Infinity '" & Trim$(nomiExport) & "' - possibile codice non corrispondente."
    ElseIf Len(Trim$(nota)) = 0 Then
        agg = "si"
    ElseIf ContieneTag(nota, tag) Then
        st = "GIA' PRESENTE: la nota contiene gia' '" & tag & "'."
    ElseIf SoloCifre(nota) Then
        st = "CONFLITTO: la nota contiene gia' un altro numero (Contact id?) - verificare a mano."
    Else
        agg = "si"
        st = "Nota esistente: il Contact id verra' accodato."
    End If
End Sub

' True se la nota ha una riga che e' esattamente il tag (Contact id). Il
' confronto per riga evita falsi positivi: senza prefisso un numero puo'
' comparire per caso dentro altro testo (es. "Cliente dal 2019").
Private Function ContieneTag(ByVal nota As String, ByVal tag As String) As Boolean
    Dim righeNota() As String, i As Long
    righeNota = Split(Replace(nota, vbCr, vbLf), vbLf)
    For i = LBound(righeNota) To UBound(righeNota)
        If Trim$(righeNota(i)) = tag Then
            ContieneTag = True
            Exit Function
        End If
    Next i
    ContieneTag = False
End Function

' True se la nota e' fatta solo di cifre (probabile altro Contact id).
Private Function SoloCifre(ByVal nota As String) As Boolean
    nota = Replace(Replace(Replace(nota, " ", ""), vbCr, ""), vbLf, "")
    SoloCifre = (Len(nota) > 0) And (nota Like String(Len(nota), "#"))
End Function

' True se i due testi hanno almeno una parola (4+ caratteri) in comune.
Private Function NomiCompatibili(ByVal a As String, ByVal b As String) As Boolean
    Dim pa As Variant, pb As Variant, wa As Variant, wb As Variant
    pa = ParoleSignificative(a)
    pb = ParoleSignificative(b)
    If UBound(pa) < 0 Or UBound(pb) < 0 Then
        NomiCompatibili = True   ' niente da confrontare: non si blocca
        Exit Function
    End If
    For Each wa In pa
        For Each wb In pb
            If CStr(wa) = CStr(wb) Then
                NomiCompatibili = True
                Exit Function
            End If
        Next wb
    Next wa
    NomiCompatibili = False
End Function

' Elenco delle parole (solo lettere a-z e cifre, minuscole) di almeno 4
' caratteri. Se non ce ne sono ritorna un array vuoto (UBound = -1).
Private Function ParoleSignificative(ByVal s As String) As Variant
    Dim i As Long, ch As String, buf As String, n As Long
    Dim out() As String
    ReDim out(0 To 0)
    n = -1
    s = LCase$(s) & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            buf = buf & ch
        Else
            If Len(buf) >= 4 Then
                n = n + 1
                ReDim Preserve out(0 To n)
                out(n) = buf
            End If
            buf = ""
        End If
    Next i
    If n < 0 Then
        ParoleSignificative = Array()
    Else
        ParoleSignificative = out
    End If
End Function

' =======================================================================
' MACRO 2: invia a Infinity le righe marcate "si"
' =======================================================================
Public Sub AggiornaNoteRapporti()
    EseguiAggiornamento 0
End Sub

' Prova: invia SOLO la prima riga marcata "si" (primo test in TEST).
Public Sub AggiornaNoteRapporti_Prova()
    EseguiAggiornamento 1
End Sub

Private Sub EseguiAggiornamento(ByVal maxRighe As Long)
    Dim ws As Worksheet
    Set ws = TrovaFoglio(NOME_FOGLIO_RAPPORTI)
    If ws Is Nothing Then
        MsgBox "Non trovo il foglio '" & NOME_FOGLIO_RAPPORTI & "'. Esegui prima PreparaRapportiEsistenti.", vbCritical
        Exit Sub
    End If

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, COL_CODICE).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Il foglio '" & NOME_FOGLIO_RAPPORTI & "' non ha righe.", vbExclamation
        Exit Sub
    End If

    ' --- raccoglie e valida le righe marcate "si" ---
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
            ElseIf maxRighe > 0 And righe.Count >= maxRighe Then
                ' modalita' prova: ci si ferma alla prima riga valida
                motivo = ""
            Else
                motivo = ValidaRiga(ws, r)
                codRiga = CodiceNormalizzato(ws, r)
                If Len(motivo) = 0 Then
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
               "Le righe da inviare hanno 'si' nella colonna 'Aggiornare'.", vbExclamation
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

    Dim testoProva As String
    If maxRighe > 0 Then testoProva = vbCrLf & "MODALITA' PROVA: solo la prima riga con 'si'."

    If MsgBox("Verranno inviati a Infinity " & righe.Count & " rapporti in " & nLotti & " lotti da max " & _
              DIMENSIONE_BATCH & " (Add_ZSYS_RAPPORTI: solo AN__NOTE)." & testoProva & vbCrLf & vbCrLf & _
              "AN__NOTE viene sempre sovrascritto da Infinity: dove c'e' gia' una nota, il testo esistente " & _
              "e' stato ricopiato prima del Contact id." & vbCrLf & vbCrLf & _
              "AMBIENTE: " & ambiente & vbCrLf & url & vbCrLf & vbCrLf & _
              "Saltate perche' non valide: " & nSaltate & "   |   Gia' OK: " & nGiaOk & vbCrLf & vbCrLf & _
              "Procedere?", icona, "Conferma aggiornamento note rapporti") <> vbYes Then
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
        xml = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & "<ZSYS_RAPPORTI applicationId=""ZS001"">" & vbCrLf
        For j = i To fine
            xml = xml & XmlRapportoNota(ws, CLng(righe(j)))
            dizRighe(CodiceNormalizzato(ws, CLng(righe(j)))) = CLng(righe(j))
        Next j
        xml = xml & "</ZSYS_RAPPORTI>"

        Application.StatusBar = "Aggiornamento note rapporti: lotto " & lotto & " di " & nLotti & "..."
        esito = InviaBatch(contextId, "ZSYS_RAPPORTI", xml, wsLog)

        If Not ApplicaEsitoLotto(ws, esito, dizRighe, nOk, nAttenzione, nErrori, nNonInLog) Then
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
    Dim esitoTesto As String
    If fermato Then esitoTesto = "INTERROTTO." Else esitoTesto = "completato."
    msg = "Aggiornamento note rapporti " & esitoTesto & vbCrLf & vbCrLf & _
          "Aggiornati correttamente: " & (nOk - nAttenzione) & vbCrLf & _
          "Aggiornati ma con ANCODICE DIVERSO (arancione): " & nAttenzione & vbCrLf & _
          "Errori: " & nErrori & vbCrLf
    If nNonInLog > 0 Then msg = msg & "Righe assenti dal log (da verificare): " & nNonInLog & vbCrLf
    msg = msg & "Saltate perche' non valide: " & nSaltate & vbCrLf
    If fermato Then
        msg = msg & vbCrLf & "I lotti successivi NON sono stati inviati: la risposta di Infinity non era leggibile." & vbCrLf & _
              "Dettaglio: " & motivoStop & vbCrLf
    End If
    msg = msg & vbCrLf & "Dettaglio per riga nella colonna 'Stato'; log SOAP completo nel foglio 'Log Nuove Aziende'." & vbCrLf & _
          "Verifica in AHRW (scheda cliente / Note) che la nota sia comparsa e che non siano stati creati rapporti nuovi."
    If fermato Or nErrori > 0 Or nAttenzione > 0 Then
        MsgBox msg, vbExclamation
    Else
        MsgBox msg, vbInformation
    End If
    wsLog.Activate
    Exit Sub

ErroreConnect:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Non sono riuscito a connettermi al server Infinity (metodo connect):" & vbCrLf & Err.Description, vbCritical
End Sub

' ---------------------------------------------------------------------
' Legge il log del lotto (stringa restituita da InviaBatch) e scrive
' l'esito di ogni riga nella colonna Stato. Ritorna False se nel testo non
' c'e' nessun log XML interpretabile (errore di rete/SOAP).
' Abbina per ANCODICE_K. Accetta sia Add_ sia Update_ nel log.
' ---------------------------------------------------------------------
Private Function ApplicaEsitoLotto(ws As Worksheet, esito As String, dizRighe As Object, _
        ByRef nOk As Long, ByRef nAttenzione As Long, ByRef nErrori As Long, ByRef nNonInLog As Long) As Boolean
    Dim p1 As Long, p2 As Long, xmlLog As String
    p1 = InStr(1, esito, "<ZSYS_RAPPORTI", vbTextCompare)
    p2 = InStrRev(esito, "</ZSYS_RAPPORTI>", -1, vbTextCompare)
    If p1 = 0 Or p2 = 0 Or p2 < p1 Then
        ApplicaEsitoLotto = False
        Exit Function
    End If
    xmlLog = Mid$(esito, p1, p2 + Len("</ZSYS_RAPPORTI>") - p1)

    Dim dom As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    dom.async = False
    dom.setProperty "SelectionLanguage", "XPath"
    If Not dom.LoadXML(xmlLog) Then
        ApplicaEsitoLotto = False
        Exit Function
    End If

    Dim nodi As Object, nodo As Object
    Set nodi = dom.SelectNodes("//*[local-name()='Add_ZSYS_RAPPORTI' or local-name()='Update_ZSYS_RAPPORTI']")
    If nodi.Length = 0 Then
        ApplicaEsitoLotto = False
        Exit Function
    End If

    Dim visti As Object
    Set visti = CreateObject("Scripting.Dictionary")

    Dim k As String, idInterno As String, codErr As String, msgErr As String, riga As Long
    For Each nodo In nodi
        k = Pad15(AttrXml(nodo, "ANCODICE_K"))
        idInterno = Pad15(AttrXml(nodo, "ANCODICE"))
        codErr = Replace(AttrXml(nodo, "ErrorCode"), "@@@", "")
        msgErr = Trim$(Replace(AttrXml(nodo, "NewError"), "@@@", ""))
        If Len(msgErr) = 0 Then msgErr = Trim$(Replace(AttrXml(nodo, "Error"), "@@@", ""))

        If dizRighe.Exists(k) Then
            riga = dizRighe(k)
            visti(k) = True
            If Len(codErr) > 0 Then
                ws.Cells(riga, COL_STATO).Value = "ERRORE " & codErr & ": " & msgErr
                nErrori = nErrori + 1
            ElseIf Len(idInterno) > 0 And idInterno <> k Then
                ws.Cells(riga, COL_STATO).Value = "OK - ATTENZIONE: aggiornato il rapporto " & idInterno & " invece di " & k & _
                    " " & Format(Now, "dd/mm/yyyy hh:mm")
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

    Dim chiave As Variant
    For Each chiave In dizRighe.Keys
        If Not visti.Exists(CStr(chiave)) Then
            ws.Cells(CLng(dizRighe(chiave)), COL_STATO).Value = "DA VERIFICARE: non compare nel log di Infinity."
            nNonInLog = nNonInLog + 1
        End If
    Next chiave

    ApplicaEsitoLotto = True
End Function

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
' Controlla una riga marcata "si". Ritorna "" se ok, altrimenti il motivo.
' ---------------------------------------------------------------------
Private Function ValidaRiga(ws As Worksheet, r As Long) As String
    Dim codice As String, contactId As String, tipo As String
    codice = CodiceNormalizzato(ws, r)
    contactId = NormId(Testo(ws, r, COL_CONTACT))
    tipo = UCase$(Testo(ws, r, COL_TIPO))

    If Len(codice) = 0 Then
        ValidaRiga = "codice rapporto vuoto."
    ElseIf Len(codice) > LEN_CODICE Then
        ValidaRiga = "codice rapporto oltre " & LEN_CODICE & " caratteri ('" & codice & "')."
    ElseIf Len(contactId) = 0 Then
        ValidaRiga = "Contact id TravelSpirit vuoto."
    ElseIf tipo <> "C" And tipo <> "F" Then
        ValidaRiga = "tipo rapporto non valido ('" & tipo & "'): deve essere C o F."
    End If
End Function

' ---------------------------------------------------------------------
' Nota completa da inviare (AN__NOTE viene sempre sovrascritto):
'   nota vuota -> solo il Contact id;  altrimenti nota esistente + a capo + id.
' ---------------------------------------------------------------------
Private Function NotaDaInviare(ws As Worksheet, r As Long) As String
    Dim tag As String, esistente As String
    tag = PREFISSO_NOTA & NormId(Testo(ws, r, COL_CONTACT))
    esistente = ValoreCella(ws, r, COL_NOTA)
    If Len(Trim$(esistente)) = 0 Then
        NotaDaInviare = tag
    ElseIf ContieneTag(esistente, tag) Then
        NotaDaInviare = esistente
    Else
        NotaDaInviare = esistente & vbLf & tag
    End If
End Function

' ---------------------------------------------------------------------
' Riga Add_ZSYS_RAPPORTI con SOLO le chiavi e AN__NOTE: nessun altro
' campo del rapporto viene toccato. NIENTE commenti XML dentro il tag
' (bug gia' visto: rendono invalido l'intero documento).
' ---------------------------------------------------------------------
Private Function XmlRapportoNota(ws As Worksheet, r As Long) As String
    XmlRapportoNota = "  <Add_ZSYS_RAPPORTI" & _
        " ANTIPCON_K=""" & XmlEscM4(UCase$(Testo(ws, r, COL_TIPO))) & """" & _
        " ANCODICE_K=""" & XmlEscM4(CodiceNormalizzato(ws, r)) & """" & _
        " AN__NOTE=""" & XmlEscM4(NotaDaInviare(ws, r)) & """" & _
        "/>" & vbCrLf
End Function

' =======================================================================
' Utilita'
' =======================================================================
Private Function TrovaFoglio(nome As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
    Set TrovaFoglio = ws
End Function

Private Function OttieniFoglioRapporti() As Worksheet
    Dim ws As Worksheet
    Set ws = TrovaFoglio(NOME_FOGLIO_RAPPORTI)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = NOME_FOGLIO_RAPPORTI
        ws.Cells(1, COL_CODICE).Value = "Codice cliente (ANCODICE)"
        ws.Cells(1, COL_RAGSOC).Value = "Ragione sociale"
        ws.Cells(1, COL_CONTACT).Value = "Contact id TravelSpirit"
        ws.Cells(1, COL_TIPO).Value = "Tipo (C/F)"
        ws.Cells(1, COL_NOTA).Value = "Nota attuale (AN__NOTE)"
        ws.Cells(1, COL_AGGIORNARE).Value = "Aggiornare"
        ws.Cells(1, COL_STATO).Value = "Stato"
        ws.Rows(1).Font.Bold = True
    End If
    Set OttieniFoglioRapporti = ws
End Function

Private Function OttieniFoglioNonTrovati() As Worksheet
    Dim ws As Worksheet
    Set ws = TrovaFoglio(NOME_FOGLIO_NON_TROVATI)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = NOME_FOGLIO_NON_TROVATI
        ws.Cells(1, 1).Value = "Codice azienda/persona"
        ws.Cells(1, 2).Value = "Contact id TravelSpirit"
        ws.Cells(1, 3).Value = "Ragione sociale (file di matching)"
        ws.Rows(1).Font.Bold = True
    End If
    Set OttieniFoglioNonTrovati = ws
End Function

' Numero di colonna con quell'intestazione nella riga 1 (0 se non c'e').
Private Function ColonnaPerNome(ws As Worksheet, nome As String) As Long
    Dim c As Long, lastC As Long
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If UCase$(Trim$(CStr(ws.Cells(1, c).Value))) = UCase$(nome) Then
            ColonnaPerNome = c
            Exit Function
        End If
    Next c
    ColonnaPerNome = 0
End Function

' Valore di cella cosi' com'e' (testo, anche multi-riga).
Private Function ValoreCella(ws As Worksheet, r As Long, col As Long) As String
    Dim v As Variant
    v = ws.Cells(r, col).Value
    If IsError(v) Then
        ValoreCella = ""
    ElseIf IsNull(v) Or IsEmpty(v) Then
        ValoreCella = ""
    Else
        ValoreCella = CStr(v)
    End If
End Function

' Testo "pulito" di cella (nbsp -> spazio, spazi ai lati tolti).
Private Function TestoCella(ws As Worksheet, r As Long, col As Long) As String
    TestoCella = Trim$(Replace(ValoreCella(ws, r, col), ChrW$(160), " "))
End Function

Private Function Testo(ws As Worksheet, r As Long, col As Long) As String
    Testo = TestoCella(ws, r, col)
End Function

' Contact id: senza spazi ne' nbsp. ATTENZIONE: se la cella e' numerica
' l'eventuale zero iniziale e' gia' perso (la colonna deve essere TESTO).
Private Function NormId(ByVal s As String) As String
    NormId = Trim$(Replace(Replace(s, ChrW$(160), ""), " ", ""))
End Function

' Codice a 15 caratteri: se e' solo numerico e piu' corto (zeri iniziali
' persi da Excel) lo riporta a 15 con zeri a sinistra. Altri valori
' (es. "CLIENTE PROVA") restano invariati.
Private Function Pad15(ByVal c As String) As String
    c = Trim$(Replace(c, ChrW$(160), " "))
    If Len(c) > 0 And Len(c) < LEN_CODICE Then
        If c Like String(Len(c), "#") Then c = Right$(String(LEN_CODICE, "0") & c, LEN_CODICE)
    End If
    Pad15 = c
End Function

Private Function CodiceNormalizzato(ws As Worksheet, r As Long) As String
    CodiceNormalizzato = Pad15(Testo(ws, r, COL_CODICE))
End Function

' XmlEsc duplicata (in VBA "Private" e' privato al modulo). In un attributo
' XML gli a capo vanno scritti come &#10; (altrimenti diventano spazi).
Private Function XmlEscM4(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, vbCrLf, "&#10;")
    s = Replace(s, vbLf, "&#10;")
    s = Replace(s, vbCr, "&#10;")
    XmlEscM4 = s
End Function
