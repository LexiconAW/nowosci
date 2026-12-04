' ============================================================
' Moduł standardowy (nie moduł formularza!)
' Wstaw > Moduł, wklej kod, zapisz.
' Na przycisku w formularzu: On Click = =KorektaVAT_Popup()
' UWAGA: zmień "frmFakturaKsiazki_VAT_7" na dokładną nazwę formularza
'        zmień "Szczegoly" na nazwę kontrolki podformularza
' ============================================================

Public Function KorektaVAT_Popup()

    Dim frm As Form
    Dim kurs As Double
    Dim rs As DAO.Recordset
    Dim i As Long
    Dim sumVATeur As Double
    Dim sumLinePLN As Double
    Dim targetPLN As Double
    Dim diff As Double
    Dim msg As String

    ' Referencja do aktywnego formularza
    Set frm = Screen.ActiveForm

    ' Pobierz kurs i walutę z formularza
    Dim waluta As String
    waluta = Nz(frm!LngzWaluta, "")
    kurs = Nz(frm!SngKurs, 0)
    If kurs = 0 Then
        MsgBox "Brak kursu (SngKurs)!", vbExclamation
        Exit Function
    End If
    If waluta = "" Then
        MsgBox "Brak waluty (LngzWaluta)!", vbExclamation
        Exit Function
    End If

    ' Pobierz oczekiwany podatek PLN
    targetPLN = Nz(frm!SngPodatekPLN, 0)
    If targetPLN = 0 Then
        MsgBox "Brak wartości SngPodatekPLN!", vbExclamation
        Exit Function
    End If

    ' Przejdź po liniach podformularza
    ' UWAGA: zmień "Szczegoly" na rzeczywistą nazwę kontrolki podformularza
    Set rs = frm![Szczegoly].Form.RecordsetClone

    If rs.RecordCount = 0 Then
        MsgBox "Brak linii na fakturze!", vbExclamation
        Exit Function
    End If

    ' Krok 1: Policz sumę VAT EUR i sumę zaokrąglonych linii PLN
    Dim lineCount As Long
    ReDim vatEUR(1 To 500) As Double
    ReDim vatPLN(1 To 500) As Double
    ReDim tytuly(1 To 500) As String

    rs.MoveFirst
    lineCount = 0
    sumVATeur = 0
    sumLinePLN = 0

    Do While Not rs.EOF
        lineCount = lineCount + 1
        vatEUR(lineCount) = Nz(rs!curWartoscVAT, 0)
        vatPLN(lineCount) = Round(vatEUR(lineCount) * kurs, 2)
        tytuly(lineCount) = Left(Nz(rs!Tyt1, "(brak)"), 40)

        sumVATeur = sumVATeur + vatEUR(lineCount)
        sumLinePLN = sumLinePLN + vatPLN(lineCount)

        rs.MoveNext
    Loop

    sumLinePLN = Round(sumLinePLN, 2)
    diff = Round(targetPLN - sumLinePLN, 2)

    ' Krok 2: Jeśli różnica = 0, nie trzeba nic zmieniać
    If Abs(diff) < 0.005 Then
        MsgBox "Sumy się zgadzają — korekta niepotrzebna." & vbCrLf & vbCrLf & _
               "Suma VAT linia po linii (PLN): " & Format(sumLinePLN, "#,##0.00") & vbCrLf & _
               "Podatek PLN (cel): " & Format(targetPLN, "#,##0.00"), _
               vbInformation, "Korektor VAT"
        Exit Function
    End If

    ' Krok 3: Znajdź linie, których zmiana o 0.01 EUR da pożądany efekt
    Dim direction As Integer
    If diff > 0 Then direction = 1 Else direction = -1
    Dim adjustEUR As Double
    adjustEUR = direction * 0.01

    msg = "Waluta: " & waluta & "  |  Kurs: " & Format(kurs, "#,##0.00000") & vbCrLf
    msg = msg & "RÓŻNICA: " & Format(diff, "+#,##0.00;-#,##0.00") & " PLN" & vbCrLf
    msg = msg & "Suma linii PLN: " & Format(sumLinePLN, "#,##0.00") & vbCrLf
    msg = msg & "Cel (PodatekPLN): " & Format(targetPLN, "#,##0.00") & vbCrLf
    msg = msg & String(50, "-") & vbCrLf & vbCrLf

    Dim remaining As Double
    remaining = diff
    Dim foundAny As Boolean
    foundAny = False
    Dim sugCount As Integer
    sugCount = 0

    ' Szukaj greedy - linie które dają efekt w dobrym kierunku
    Dim effects() As Double
    Dim effectLines() As Long
    Dim effectCount As Long
    effectCount = 0
    ReDim effects(1 To lineCount)
    ReDim effectLines(1 To lineCount)

    Dim j As Long
    For j = 1 To lineCount
        If vatEUR(j) = 0 Then GoTo NextLine

        Dim curPLN As Double
        Dim newVAT As Double
        Dim newPLN As Double
        Dim plnChange As Double

        curPLN = Round(vatEUR(j) * kurs, 2)
        newVAT = Round(vatEUR(j) + adjustEUR, 2)
        newPLN = Round(newVAT * kurs, 2)
        plnChange = Round(newPLN - curPLN, 2)

        If Abs(plnChange) > 0.004 And Sgn(plnChange) = Sgn(diff) Then
            effectCount = effectCount + 1
            effects(effectCount) = plnChange
            effectLines(effectCount) = j
        End If
NextLine:
    Next j

    ' Greedy matching
    Dim usedLines() As Boolean
    ReDim usedLines(1 To lineCount) As Boolean

    Do While Abs(remaining) >= 0.005 And sugCount < 10
        Dim bestIdx As Long
        Dim bestDist As Double
        bestIdx = 0
        bestDist = 999999

        Dim k As Long
        For k = 1 To effectCount
            Dim ln As Long
            ln = effectLines(k)
            If Not usedLines(ln) Then
                Dim dist As Double
                dist = Abs(Abs(remaining) - Abs(effects(k)))
                If dist < bestDist Then
                    bestDist = dist
                    bestIdx = k
                End If
            End If
        Next k

        If bestIdx = 0 Then Exit Do

        ln = effectLines(bestIdx)
        usedLines(ln) = True
        sugCount = sugCount + 1
        foundAny = True

        Dim oldV As Double, newV As Double
        oldV = vatEUR(ln)
        newV = Round(oldV + adjustEUR, 2)

        msg = msg & "► Linia " & ln & ": " & tytuly(ln) & vbCrLf
        msg = msg & "   Zmień KwotaVAT z " & Format(oldV, "#,##0.00") & _
              " na " & Format(newV, "#,##0.00") & " EUR" & vbCrLf
        msg = msg & "   (PLN: " & Format(vatPLN(ln), "#,##0.00") & " → " & _
              Format(Round(newV * kurs, 2), "#,##0.00") & _
              ", efekt: " & Format(effects(bestIdx), "+#,##0.00;-#,##0.00") & " PLN)" & vbCrLf & vbCrLf

        remaining = Round(remaining - effects(bestIdx), 2)
    Loop

    If Not foundAny Then
        msg = msg & "Nie znaleziono linii do korekty o 0,01 EUR." & vbCrLf
        msg = msg & "Wymaga ręcznej korekty."
    ElseIf Abs(remaining) >= 0.005 Then
        msg = msg & "Pozostaje: " & Format(remaining, "+#,##0.00;-#,##0.00") & " PLN — ręczna korekta."
    Else
        msg = msg & "✓ Po powyższych zmianach sumy będą zgodne."
    End If

    MsgBox msg, vbInformation, "Korektor VAT — sugestia korekty"

End Function
