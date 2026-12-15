Option Explicit

' =====================================================================
' Flusso visivo "pokayoke" del pannello di controllo (foglio "Main")
' =====================================================================
' Mostra solo il box/pulsante del PASSO che si puo' eseguire ora,
' nascondendo gli altri 4 - cosi' non e' fisicamente possibile premere
' un pulsante nel momento sbagliato (es. "Carica" prima di aver fatto
' "Analizza"). Il box del passo corrente si evidenzia con un colore,
' gli altri restano in un unico colore "spento" uniforme.
'
' Il passo corrente si memorizza nella cella nascosta CELLA_PASSO_ATTUALE
' (Foglio1) e si aggiorna in automatico alla fine di ogni macro del
' flusso - l'utente non deve fare nulla, salvo il pulsante "Reset"
' (assegnato dall'utente stesso a un pulsante a scelta, macro
' ResettaFlusso) per ricominciare dal Passo 1 in qualsiasi momento.
'
' Ordine dei 5 passi (corrisponde alle etichette "PASSO N" sul foglio
' "Main"), con un unico ramo condizionale dopo "Analizza":
'   1) Aggiorna                       (pulsante "Button 1")
'   2) Analizza                       (pulsante "Button 2")
'   3) Carica nuove aziende e persone (pulsante "Button 4") - SOLO se
'      "Analizza" ha trovato aziende/persone non ancora mappate
'   4) Genera XML (macro "Carica")    (pulsante "Button 3")
'   5) Invia a Infinity               (pulsante "Button 8")
' Se non ci sono aziende/persone nuove dopo "Analizza", si salta
' direttamente dal Passo 2 al Passo 4. Dopo un invio a Infinity concluso
' SENZA errori, si torna al Passo 1.
'
' "TestConnessioneInfinity" (pulsante "Button 6") resta FUORI da questo
' flusso ed e' sempre visibile (non e' un passo del processo, e' uno
' strumento di diagnostica) - in futuro l'utente lo trasformera' nel
' pulsante "Reset".
'
' 15/12/2026: creato su richiesta dell'utente.
'
' 15/12/2026 (15): caso limite segnalato dall'utente - "Analizza" puo'
' concludere con 0 nuovi / 0 modificati / 0 aziende-persone nuove (es.
' "Base TP" non e' cambiata dall'ultimo giro, o un'esecuzione ripetuta
' per errore). In quel caso non ha senso avanzare al Passo 3/4: non c'e'
' niente da caricare/generare. ImpostaPassoDopoAnalizza ora riceve anche
' nNuovi/nMod da Analizza e, se TUTTI E TRE i conteggi sono zero, riporta
' il flusso al Passo 1 (Aggiorna), invece di saltare al Passo 4.
' =====================================================================

Private Const CELLA_PASSO_ATTUALE As String = "Z1"   ' cella nascosta su Foglio1 - memorizza il passo corrente (1-5)
Private Const NOME_FOGLIO_NUOVE_AZIENDE_FLUSSO As String = "Nuove aziende e persone"

' ---------------------------------------------------------------------
' Da richiamare alla FINE di ogni macro del flusso (Aggiorna, Carica,
' CaricaNuoveAziende, InviaInfinity - vedi integrazione nei rispettivi
' moduli). "passo": il PROSSIMO passo da mostrare (1-5).
' ---------------------------------------------------------------------
Public Sub ImpostaPassoFlusso(ByVal passo As Long)
    Foglio1.Range(CELLA_PASSO_ATTUALE).Value = passo
    AggiornaVisibilitaFlusso
End Sub

' Da richiamare alla fine di "Analizza" al posto di ImpostaPassoFlusso
' diretto: decide se il prossimo passo e' il 3 (ci sono aziende/persone
' da caricare), se si salta al 4 (nessuna riga in "Nuove aziende e
' persone" ma almeno un nuovo/modificato), o se si torna al Passo 1
' (nNuovi/nMod/aziende nuove TUTTI zero - vedi nota 15/12/2026 (15)).
' "nNuovi"/"nMod": i conteggi che Analizza ha gia' calcolato, passati qui
' per non doverli ricalcolare.
Public Sub ImpostaPassoDopoAnalizza(ByVal nNuovi As Long, ByVal nMod As Long)
    Dim nNuoveAziende As Long
    nNuoveAziende = ContaRigheNuoveAziendeFlusso()

    If nNuovi = 0 And nMod = 0 And nNuoveAziende = 0 Then
        ImpostaPassoFlusso 1
    ElseIf nNuoveAziende > 0 Then
        ImpostaPassoFlusso 3
    Else
        ImpostaPassoFlusso 4
    End If
End Sub

' Pulsante "Reset" (l'utente assegna questa macro a un pulsante a sua
' scelta): torna sempre al Passo 1, qualunque sia lo stato attuale.
Public Sub ResettaFlusso()
    ImpostaPassoFlusso 1
End Sub

' ---------------------------------------------------------------------
' Applica la visibilita' dei 5 pulsanti e il colore dei 5 box in base al
' passo memorizzato. Richiamabile anche manualmente (es. da
' Workbook_Open, da aggiungere a parte nel modulo "ThisWorkbook" - non
' incluso qui perche' non e' un modulo standard importabile) cosi' il
' pannello si ripresenta correttamente anche riaprendo il file.
' ---------------------------------------------------------------------
Public Sub AggiornaVisibilitaFlusso()
    Dim passo As Long
    passo = PassoAttualeFlusso()

    ApplicaStatoPasso Foglio1.Range("B10:E15"), Foglio1.Shapes("Button 1"), (passo = 1)
    ApplicaStatoPasso Foglio1.Range("F10:I15"), Foglio1.Shapes("Button 2"), (passo = 2)
    ApplicaStatoPasso Foglio1.Range("J10:M15"), Foglio1.Shapes("Button 4"), (passo = 3)
    ApplicaStatoPasso Foglio1.Range("N10:Q15"), Foglio1.Shapes("Button 3"), (passo = 4)
    ApplicaStatoPasso Foglio1.Range("R10:U15"), Foglio1.Shapes("Button 8"), (passo = 5)
End Sub

Private Function PassoAttualeFlusso() As Long
    Dim v As Variant
    v = Foglio1.Range(CELLA_PASSO_ATTUALE).Value
    If IsNumeric(v) Then
        If CLng(v) >= 1 And CLng(v) <= 5 Then
            PassoAttualeFlusso = CLng(v)
            Exit Function
        End If
    End If
    PassoAttualeFlusso = 1   ' cella vuota/non valida (es. prima apertura) -> Passo 1 di default
End Function

' Colori: regolabili qui in un unico punto. ATTIVO = passo corrente
' (evidenziato), INATTIVO = colore unico per tutti gli altri 4 box.
Private Sub ApplicaStatoPasso(box As Range, pulsante As Shape, ByVal attivo As Boolean)
    If attivo Then
        box.Interior.Color = RGB(0, 222, 150)     ' evidenziato (stesso verde/teal gia' usato altrove nel pannello)
        pulsante.Visible = True
    Else
        box.Interior.Color = RGB(225, 225, 225)   ' "spento", uniforme per tutti i passi non correnti
        pulsante.Visible = False
    End If
End Sub

Private Function ContaRigheNuoveAziendeFlusso() As Long
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(NOME_FOGLIO_NUOVE_AZIENDE_FLUSSO)
    On Error GoTo 0
    If ws Is Nothing Then
        ContaRigheNuoveAziendeFlusso = 0
        Exit Function
    End If
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        ContaRigheNuoveAziendeFlusso = 0
    Else
        ContaRigheNuoveAziendeFlusso = lastRow - 1
    End If
End Function
