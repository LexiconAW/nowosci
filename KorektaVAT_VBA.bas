' ============================================================
' KOREKTA VAT - kod do MODUŁU FORMULARZA faktury
'
' 1. Otwórz formularz w widoku projektu, dodaj przycisk.
' 2. Właściwości przycisku > Zdarzenia > Przy kliknięciu:
'    wybierz z listy [Procedura zdarzenia], kliknij "...".
' 3. Otworzy się edytor VBA z pustą procedurą, np.:
'       Private Sub Polecenie123_Click()
'       End Sub
'    Wpisz w jej środku jedną linię:   KorektaVAT
' 4. Pod spodem (poza tą procedurą) wklej całą procedurę
'    KorektaVAT poniżej. Zapisz (Ctrl+S), zamknij edytor.
' ============================================================

Private Sub KorektaVAT()
    On Error GoTo Blad

    Dim kurs As Double, waluta As String, cel As Double
    Dim ctl As Control, sf As Form, rs As DAO.Recordset
    Dim sumaVAT As Double, potrzebnaSuma As Double, delta As Double
    Dim n As Long, i As Long, j As Long, ile As Long
    Dim vat() As Double, tyt() As String, idx() As Long, tmp As Long
    Dim msg As String, krok As Double

    kurs = Nz(Me!SngKurs, 0)
    waluta = Nz(Me!LngzWaluta, "")
    cel = Round(Nz(Me!SngPodatekPLN, 0), 2)
    If kurs = 0 Or cel = 0 Then
        MsgBox "Brak kursu (SngKurs) lub podatku (SngPodatekPLN).", vbExclamation
        Exit Sub
    End If

    ' znajdź podformularz automatycznie
    For Each ctl In Me.Controls
        If ctl.ControlType = acSubform Then Set sf = ctl.Form: Exit For
    Next
    If sf Is Nothing Then MsgBox "Nie znaleziono podformularza.": Exit Sub

    Set rs = sf.RecordsetClone
    If rs.RecordCount = 0 Then MsgBox "Brak pozycji.": Exit Sub
    rs.MoveLast: n = rs.RecordCount: rs.MoveFirst
    ReDim vat(1 To n): ReDim tyt(1 To n): ReDim idx(1 To n)

    i = 0
    Do While Not rs.EOF
        i = i + 1
        vat(i) = Nz(rs!curWartoscVAT, 0)
        tyt(i) = Left(Nz(rs!Tyt1, ""), 35)
        idx(i) = i
        sumaVAT = sumaVAT + vat(i)
        rs.MoveNext
    Loop
    sumaVAT = Round(sumaVAT, 2)

    ' jaka suma VAT w walucie daje po przeliczeniu dokładnie cel?
    potrzebnaSuma = Round(cel / kurs, 2)
    For krok = -0.03 To 0.031 Step 0.01
        If Round(Round(potrzebnaSuma + krok, 2) * kurs, 2) = cel Then
            potrzebnaSuma = Round(potrzebnaSuma + krok, 2): Exit For
        End If
    Next
    delta = Round(potrzebnaSuma - sumaVAT, 2)

    msg = "Waluta: " & waluta & "   Kurs: " & Format(kurs, "0.00000") & vbCrLf & _
          "Suma VAT: " & Format(sumaVAT, "0.00") & " " & waluta & _
          "  x kurs = " & Format(Round(sumaVAT * kurs, 2), "0.00") & " PLN" & vbCrLf & _
          "Podatek (cel): " & Format(cel, "0.00") & " PLN" & vbCrLf & vbCrLf

    If delta = 0 Then
        MsgBox msg & "Wszystko się zgadza - nic nie trzeba zmieniać.", vbInformation, "Korekta VAT"
        Exit Sub
    End If

    ' największe kwoty VAT na początek (najmniejsza względna zmiana)
    For i = 1 To n - 1
        For j = i + 1 To n
            If vat(idx(j)) > vat(idx(i)) Then tmp = idx(i): idx(i) = idx(j): idx(j) = tmp
        Next
    Next

    ile = Round(Abs(delta) / 0.01, 0)
    If ile > n Then ile = n
    msg = msg & "Suma VAT powinna wynosić " & Format(potrzebnaSuma, "0.00") & _
          " (zmiana " & Format(delta, "+0.00;-0.00") & ")." & vbCrLf & _
          "Zmień Kwotę VAT w pozycjach:" & vbCrLf & vbCrLf
    For i = 1 To ile
        msg = msg & "  poz. " & idx(i) & "  " & tyt(idx(i)) & vbCrLf & _
              "      " & Format(vat(idx(i)), "0.00") & "  ->  " & _
              Format(vat(idx(i)) + Sgn(delta) * 0.01, "0.00") & vbCrLf
    Next

    MsgBox msg, vbInformation, "Korekta VAT"
    Exit Sub

Blad:
    MsgBox "Błąd: " & Err.Description & vbCrLf & _
           "(sprawdź nazwy pól: SngKurs, LngzWaluta, SngPodatekPLN, curWartoscVAT, Tyt1)", vbCritical
End Sub
