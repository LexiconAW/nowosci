' ============================================================
' KOREKTA VAT / BRUTTO - kod do MODUŁU FORMULARZA faktury
' (np. frmFakturaKontynuacje_VAT_Nowa)
'
' Podłączenie jak poprzednio: przycisk > Przy kliknięciu >
' [Procedura zdarzenia] > "..." > w środku wpisz:  KorektaVATBrutto
' Całą procedurę poniżej wklej pod spodem w tym samym module.
'
' Pola: SngPodatekPLN (cel), txtKurs / SngKurs, LngzWaluta,
' w podformularzu: curCenadoVAT, IntIloscR, curWartoscVAT, chrStawka1
' (opcjonalnie curCenaPoRabacie, sngRabat - formularz książek)
' Działa w obu formularzach: Książki i Kontynuacje.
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

' Okienko z przewijanym tekstem (MsgBox ucina po ~1024 znakach).
' Przy pierwszym użyciu tworzy formularz frmKomunikat.
' Początek tytułu pozycji (książki: Tyt1, czasopisma: inne nazwy pola)
Private Function TytulRs(rs As DAO.Recordset) As String
    Dim nazwy As Variant, x As Variant, fld As DAO.Field, v As Variant
    nazwy = Array("Tyt1", "chrTytul", "Tytul", "Tytuł", "WyrS", "chrTytulCzasopisma")
    For Each x In nazwy
        v = PoleRs(rs, CStr(x))
        If Not IsNull(v) Then If Trim(v & "") <> "" Then TytulRs = Left(Trim(v), 30): Exit Function
    Next
    For Each fld In rs.Fields
        If LCase(fld.Name) Like "*tyt*" Then
            If Not IsNull(fld.Value) Then TytulRs = Left(Trim(fld.Value), 30): Exit Function
        End If
    Next
End Function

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

    Dim kurs As Double, waluta As String, cel As Currency, k As Double, v As Variant
    Dim ctl As Control, sf As Form, rs As DAO.Recordset
    Dim n As Long, i As Long, ile As Long, s As Integer, znal As Long
    Dim cena() As Currency, ilosc() As Double, vat() As Currency, rab() As Double, baza() As Currency, nBaza As Currency, tyt() As String
    Dim brutto As Currency, netto As Currency, nBrutto As Currency, nNetto As Currency
    Dim sumaVAT As Currency, potrzebna As Currency, delta As Currency, krok As Currency
    Dim msg As String, msgVAT As String, msgBr As String, uwagi As String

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

    ' --- stawka VAT (np. 1,08 albo 8) ---
    v = PobierzWartosc(sf, "chrStawka1")
    If IsNull(v) Then v = PobierzWartosc(Me, "chrStawka1")
    If IsNull(v) Then v = PobierzWartosc(Me, "chrStawka")
    If IsNull(v) Then v = PobierzWartosc(Me, "cboVAT")
    k = Val(Replace(Nz(v, "0"), ",", "."))
    If k > 1.5 Then k = 1 + k / 100
    If k <= 1 Then MsgBox "Nie mogę odczytać stawki VAT (chrStawka1).": Exit Sub

    ' --- pozycje ---
    Set rs = sf.RecordsetClone
    If rs.RecordCount = 0 Then MsgBox "Brak pozycji.": Exit Sub
    rs.MoveLast: n = rs.RecordCount: rs.MoveFirst
    ReDim cena(1 To n): ReDim ilosc(1 To n): ReDim vat(1 To n): ReDim rab(1 To n): ReDim baza(1 To n): ReDim tyt(1 To n)
    i = 0
    Do While Not rs.EOF
        i = i + 1
        cena(i) = Nz(PoleRs(rs, "curCenadoVAT"), 0)
        ilosc(i) = Nz(PoleRs(rs, "IntIloscR"), 1)
        vat(i) = Nz(PoleRs(rs, "curWartoscVAT"), 0)
        tyt(i) = TytulRs(rs)
        rab(i) = Nz(PoleRs(rs, "sngRabat"), 0)
        If rab(i) > 1 Then rab(i) = rab(i) / 100
        ' netto liczy się od ceny po rabacie, jeśli takie pole jest
        baza(i) = Nz(PoleRs(rs, "curCenaPoRabacie"), cena(i))
        sumaVAT = sumaVAT + vat(i)
        ' kontrola: czy VAT pozycji = brutto - netto
        brutto = Round(baza(i) * ilosc(i), 2)
        netto = Round(brutto / k, 2)
        If vat(i) <> brutto - netto Then
            uwagi = uwagi & "  poz. " & i & " " & tyt(i) & vbCrLf & "      VAT " & Format(vat(i), "0.00") & _
                    ", a brutto-netto = " & Format(brutto - netto, "0.00") & vbCrLf
        End If
        rs.MoveNext
    Loop

    ' --- jaka suma VAT daje dokładnie cel ---
    potrzebna = Round(cel / kurs, 2)
    For krok = -0.03 To 0.03 Step 0.01
        If Round(Round(potrzebna + krok, 2) * kurs, 2) = cel Then
            potrzebna = Round(potrzebna + krok, 2): Exit For
        End If
    Next
    delta = potrzebna - sumaVAT

    msg = "Waluta: " & waluta & "   Kurs: " & Format(kurs, "0.00000") & _
          "   Stawka: " & Format((k - 1) * 100, "0") & "%" & vbCrLf & _
          "Suma VAT: " & Format(sumaVAT, "0.00") & " x kurs = " & _
          Format(Round(sumaVAT * kurs, 2), "0.00") & " PLN" & vbCrLf & _
          "Podatek (cel): " & Format(cel, "0.00") & " PLN" & vbCrLf & vbCrLf

    If uwagi <> "" Then
        msg = msg & "UWAGA - pozycje, gdzie netto + VAT <> brutto:" & vbCrLf & uwagi & vbCrLf
    End If

    If delta = 0 Then
        PokazTekst "Korekta VAT", msg & "Podatek się zgadza - nic nie trzeba zmieniać."
        Exit Sub
    End If

    s = Sgn(delta)
    ile = Round(Abs(delta) / 0.01, 0)
    msg = msg & "Suma VAT powinna wynosić " & Format(potrzebna, "0.00") & _
          " (zmiana " & Format(delta, "+0.00;-0.00") & ", czyli " & ile & " x 0,01)." & vbCrLf & vbCrLf

    ' --- WARIANT B: zmiana Cena+Porto (curCenadoVAT), netto bez zmian ---
    znal = 0
    For i = 1 To n
        If znal >= ile Then Exit For
        If ilosc(i) = 1 Then
            brutto = baza(i)
            netto = Round(brutto / k, 2)
            nBrutto = cena(i) + s * 0.01
            nBaza = Round(nBrutto * (1 - rab(i)), 2)
            nNetto = Round(nBaza / k, 2)
            If nNetto = netto And nBaza = baza(i) + s * 0.01 And nBrutto > 0 Then
                znal = znal + 1
                msgBr = msgBr & "  poz. " & i & " " & tyt(i) & vbCrLf & "      Cena+Porto " & Format(cena(i), "0.00") & _
                        " -> " & Format(nBrutto, "0.00") & _
                        "   (VAT " & Format(vat(i), "0.00") & " -> " & _
                        Format(nBaza - nNetto, "0.00") & ", netto " & _
                        Format(netto, "0.00") & " bez zmian)" & vbCrLf
            End If
        End If
    Next
    If znal = ile Then
        msg = msg & "ZALECANE - zmień brutto (Cena+Porto) i VAT w pozycjach:" & vbCrLf & msgBr & _
              "  (wartość faktury zmieni się o " & Format(delta, "+0.00;-0.00") & " " & waluta & ")" & vbCrLf & vbCrLf
    Else
        msg = msg & "Zmiana brutto: nie znaleziono wystarczająco pozycji (z 1 egz.), " & _
              "w których netto zostaje bez zmian." & vbCrLf & msgBr & vbCrLf
    End If

    ' --- WARIANT A: zmiana tylko Kwoty VAT (brutto bez zmian) ---
    For i = 1 To ile
        If i > n Then Exit For
        msgVAT = msgVAT & "  poz. " & i & " " & tyt(i) & vbCrLf & "      Kwota VAT " & Format(vat(i), "0.00") & _
                 " -> " & Format(vat(i) + s * 0.01, "0.00") & vbCrLf
    Next
    msg = msg & "Alternatywa - tylko Kwota VAT (wtedy netto + VAT <> brutto):" & vbCrLf & msgVAT

    PokazTekst "Korekta VAT / brutto", msg
    Exit Sub

Blad:
    MsgBox "Błąd: " & Err.Description & vbCrLf & _
           "(sprawdź nazwy pól: txtKurs, SngPodatekPLN, curCenadoVAT, IntIloscR, curWartoscVAT, chrStawka1)", vbCritical
End Sub
