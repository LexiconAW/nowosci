' ============================================================
' KOREKTA VAT / BRUTTO - kod do MODUŁU FORMULARZA faktury
' Działa w obu formularzach: Książki i Kontynuacje.
'
' Przycisk > Przy kliknięciu > [Procedura zdarzenia] > "..." >
' w środku wpisz:  KorektaVATBrutto
' Cały kod poniżej wklej pod spodem w tym samym module.
' ============================================================

Private Function PobierzWartosc(f As Form, nazwa As String) As Variant
    On Error Resume Next
    PobierzWartosc = Null
    PobierzWartosc = f.Controls(nazwa).Value
End Function

Private Function PoleRs(rs As DAO.Recordset, nazwa As String) As Variant
    On Error Resume Next
    PoleRs = Null
    PoleRs = rs.Fields(nazwa).Value
End Function

' Początek tytułu pozycji (książki: Tyt1, czasopisma: inne nazwy pola)
Private Function TytulRs(rs As DAO.Recordset) As String
    Dim nazwy As Variant, x As Variant, fld As DAO.Field, v As Variant
    nazwy = Array("Tyt1", "chrTytul", "Tytul", "Tytuł", "WyrS", "chrTytulCzasopisma")
    For Each x In nazwy
        v = PoleRs(rs, CStr(x))
        If Not IsNull(v) Then If Trim(v & "") <> "" Then TytulRs = Left(Trim(v), 40): Exit Function
    Next
    For Each fld In rs.Fields
        If LCase(fld.Name) Like "*tyt*" Then
            If Not IsNull(fld.Value) Then TytulRs = Left(Trim(fld.Value), 40): Exit Function
        End If
    Next
End Function

' Okienko z przewijanym tekstem (MsgBox ucina po ~1024 znakach).
' Przy pierwszym użyciu tworzy formularz frmKomunikat.
Private Sub PokazTekst(tytul As String, tresc As String)
    On Error GoTo Awaryjnie
    Dim ao As AccessObject, jest As Boolean, f As Form, c As Control, nazwa As String

    For Each ao In CurrentProject.AllForms
        If ao.Name = "frmKomunikat" Then jest = True: Exit For
    Next
    If Not jest Then
        Set f = CreateForm
        f.PopUp = True
        f.Modal = False
        f.RecordSelectors = False
        f.NavigationButtons = False
        f.DividingLines = False
        f.ScrollBars = 0
        f.AutoCenter = True
        f.Width = 11500
        f.Section(acDetail).Height = 8200
        Set c = CreateControl(f.Name, acTextBox, acDetail, , , 120, 120, 11200, 7900)
        c.Name = "txtTresc"
        c.ScrollBars = 2
        c.FontName = "Courier New"
        c.FontSize = 10
        c.Locked = True
        nazwa = f.Name
        DoCmd.Close acForm, nazwa, acSaveYes
        DoCmd.Rename "frmKomunikat", acForm, nazwa
    End If

    DoCmd.OpenForm "frmKomunikat"
    Forms!frmKomunikat.Caption = tytul
    Forms!frmKomunikat!txtTresc = tresc
    Forms!frmKomunikat!txtTresc.SelStart = 0
    Exit Sub

Awaryjnie:
    MsgBox Left(tresc, 1000), vbInformation, tytul
End Sub

Private Sub KorektaVATBrutto()
    On Error GoTo Blad

    Dim kurs As Double, waluta As String, cel As Currency, v As Variant
    Dim ctl As Control, sf As Form, rs As DAO.Recordset
    Dim n As Long, i As Long, j As Long, ile As Long, s As Integer, znal As Long
    Dim cena() As Currency, ilosc() As Double, vat() As Currency, rab() As Double
    Dim baza() As Currency, tyt() As String
    Dim k As Double, stawki As Variant, st As Variant, traf As Long, najTraf As Long
    Dim nCena As Currency, nBaza As Currency, netto As Currency, nNetto As Currency, nVat As Currency
    Dim sumaVAT As Currency, potrzebna As Currency, delta As Currency, krok As Currency
    Dim uzyta() As Boolean, msg As String, delta2 As Currency
    Dim sumaNetto As Currency, dN As Currency, tryb As Integer, okNetto As Boolean

    ' --- kurs i cel ---
    v = PobierzWartosc(Me, "txtKurs")
    If IsNull(v) Then v = PobierzWartosc(Me, "SngKurs")
    kurs = Nz(v, 0)
    waluta = Nz(PobierzWartosc(Me, "LngzWaluta"), Nz(PobierzWartosc(Me, "Waluta"), ""))
    cel = Round(Nz(PobierzWartosc(Me, "SngPodatekPLN"), 0), 2)
    If kurs = 0 Or cel = 0 Then
        MsgBox "Brak kursu (txtKurs/SngKurs) lub podatku (SngPodatekPLN).", vbExclamation
        Exit Sub
    End If

    ' --- podformularz ---
    On Error Resume Next
    Set sf = Me.Controls("Szczegóły faktury").Form
    On Error GoTo Blad
    If sf Is Nothing Then
        For Each ctl In Me.Controls
            If ctl.ControlType = acSubform Then Set sf = ctl.Form: Exit For
        Next
    End If
    If sf Is Nothing Then MsgBox "Nie znaleziono podformularza.": Exit Sub

    ' --- pozycje ---
    Set rs = sf.RecordsetClone
    If rs.RecordCount = 0 Then MsgBox "Brak pozycji.": Exit Sub
    rs.MoveLast: n = rs.RecordCount: rs.MoveFirst
    ReDim cena(1 To n): ReDim ilosc(1 To n): ReDim vat(1 To n)
    ReDim rab(1 To n): ReDim baza(1 To n): ReDim tyt(1 To n): ReDim uzyta(1 To n)
    i = 0
    Do While Not rs.EOF
        i = i + 1
        cena(i) = Nz(PoleRs(rs, "curCenadoVAT"), 0)
        ilosc(i) = Nz(PoleRs(rs, "IntIloscR"), 1)
        vat(i) = Nz(PoleRs(rs, "curWartoscVAT"), 0)
        rab(i) = Nz(PoleRs(rs, "sngRabat"), 0)
        If rab(i) > 1 Then rab(i) = rab(i) / 100
        baza(i) = Nz(PoleRs(rs, "curCenaPoRabacie"), cena(i))   ' od tego liczy się netto
        tyt(i) = TytulRs(rs)
        sumaVAT = sumaVAT + vat(i)
        rs.MoveNext
    Loop

    ' --- stawka VAT: ta, przy której najwięcej pozycji ma VAT = brutto - netto ---
    stawki = Array(5, 7, 8, 23, 0)
    k = 0: najTraf = -1
    For Each st In stawki
        traf = 0
        For i = 1 To n
            If vat(i) = Round(baza(i) * ilosc(i), 2) - Round(Round(baza(i) * ilosc(i), 2) / (1 + st / 100), 2) Then traf = traf + 1
        Next
        If traf > najTraf Then najTraf = traf: k = 1 + st / 100
    Next

    For i = 1 To n
        sumaNetto = sumaNetto + Round(Round(baza(i) * ilosc(i), 2) / k, 2)
    Next

    ' --- jaka suma VAT daje dokładnie cel ---
    potrzebna = Round(cel / kurs, 2)
    For krok = -0.03 To 0.03 Step 0.01
        If Round(Round(potrzebna + krok, 2) * kurs, 2) = cel Then
            potrzebna = Round(potrzebna + krok, 2): Exit For
        End If
    Next
    delta = potrzebna - sumaVAT

    s = Sgn(delta)
    ile = Round(Abs(delta) / 0.01, 0)
    If delta = 0 Then
        If Round(sumaNetto * (k - 1), 2) = sumaVAT Then
            PokazTekst "Korekta VAT", "Wszystko się zgadza (Podatek PLN " & Format(cel, "0.00") & _
                       ", VAT od netto = suma VAT) - nic nie trzeba zmieniać."
            Exit Sub
        End If
        ile = 1   ' VAT bez zmian, poprawiamy tylko netto
    End If

    ' --- szukamy pozycji: najmniejsza zmiana Cena+Porto, po której VAT zmienia się o 0,01 ---
    Dim c As Long, kier As Integer
    ' tryb 1: dodatkowo VAT od sumy netto = suma VAT; tryb 2: bez tego warunku
    For tryb = 1 To 2
    znal = 0: msg = "": delta2 = 0: dN = 0: ReDim uzyta(1 To n)
    For c = 1 To 10
        For kier = 1 To -1 Step -2
            For i = 1 To n
                If znal >= ile Then Exit For
                If ilosc(i) = 1 And Not uzyta(i) Then
                    netto = Round(baza(i) / k, 2)
                    nCena = cena(i) + kier * c * 0.01
                    nBaza = Round(nCena * (1 - rab(i)), 2)
                    nNetto = Round(nBaza / k, 2)
                    nVat = nBaza - nNetto
                    okNetto = True
                    If tryb = 1 And znal + 1 = ile Then
                        okNetto = (Round((sumaNetto + dN + nNetto - netto) * (k - 1), 2) = potrzebna)
                    End If
                    If okNetto And nCena > 0 And nVat = vat(i) + s * 0.01 And nNetto + nVat = nBaza Then
                        dN = dN + nNetto - netto
                        znal = znal + 1: uzyta(i) = True
                        msg = msg & "poz. " & i & "  " & tyt(i) & vbCrLf & _
                              "   *Cena + Porto:  " & Format(cena(i), "0.00") & "  ->  " & Format(nCena, "0.00") & vbCrLf
                        If baza(i) <> cena(i) Or rab(i) <> 0 Then
                            msg = msg & "   *Po rabacie:    " & Format(baza(i), "0.00") & "  ->  " & Format(nBaza, "0.00") & vbCrLf
                        End If
                        msg = msg & "   *Kwota VAT:     " & Format(vat(i), "0.00") & "  ->  " & Format(nVat, "0.00") & vbCrLf & _
                              "   (netto " & Format(netto, "0.00") & " -> " & Format(nNetto, "0.00") & ")" & vbCrLf & vbCrLf
                        delta2 = delta2 + (nCena - cena(i))
                    End If
                End If
            Next
        Next
    Next
    If znal = ile Or s = 0 Then Exit For
    Next tryb

    If znal = ile Then
        If tryb = 2 Then msg = msg & "UWAGA: VAT liczony od sumy netto będzie się różnił o 0,01." & vbCrLf & vbCrLf
        msg = "ZMIEŃ:" & vbCrLf & vbCrLf & msg & _
              "Po zmianie: Kwota VAT = " & Format(potrzebna, "0.00") & " " & waluta & _
              ", Podatek PLN = " & Format(cel, "0.00") & vbCrLf & _
              "(wartość faktury zmieni się o " & Format(delta2, "+0.00;-0.00") & " " & waluta & ")"
    ElseIf s = 0 Then
        msg = "Nie znaleziono zmiany Cena+Porto, która wyrówna VAT od sumy netto." & vbCrLf & _
              "(VAT od netto: " & Format(Round(sumaNetto * (k - 1), 2), "0.00") & _
              ", suma VAT: " & Format(sumaVAT, "0.00") & ")"
    Else
        ' nie da się przez brutto - tylko VAT w największych pozycjach
        msg = "Nie da się poprawić przez Cena+Porto." & vbCrLf & _
              "ZMIEŃ tylko Kwotę VAT:" & vbCrLf & vbCrLf
        ReDim uzyta(1 To n)
        For znal = 1 To ile
            j = 0
            For i = 1 To n
                If Not uzyta(i) Then
                    If j = 0 Then
                        j = i
                    ElseIf vat(i) > vat(j) Then
                        j = i
                    End If
                End If
            Next
            If j = 0 Then Exit For
            uzyta(j) = True
            msg = msg & "poz. " & j & "  " & tyt(j) & vbCrLf & _
                  "   *Kwota VAT:  " & Format(vat(j), "0.00") & "  ->  " & _
                  Format(vat(j) + s * 0.01, "0.00") & vbCrLf & vbCrLf
        Next
        msg = msg & "Po zmianie: Podatek PLN = " & Format(cel, "0.00")
    End If

    PokazTekst "Korekta VAT", msg
    Exit Sub

Blad:
    MsgBox "Błąd: " & Err.Description, vbCritical
End Sub
