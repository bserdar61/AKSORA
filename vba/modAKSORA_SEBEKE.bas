Attribute VB_Name = "modAKSORA_SEBEKE"
Option Explicit

Private Const SEBEKE_KAPAK As String = "SEBEKE IL SECIM"
Private Const S_ETIKET As String = "AKSORA_SEBEKE_V1"

'==========================================================
' SEBEKE BIRIMI (S_ sayfalari)
' Ek SAP sistemi yok: malzeme biriminin MB52 PANEL okumasi (AKSORA_YATIRIM_MB52, tek tesis) kullanilir.
' CDP / EPP depolari: malzeme birimi depo kurali (AKSORA_IL_DEPO_GECERLI NORMAL); ILCE: K001-K999 (CDP + EPP).
' Sayac ve modem (musteri birimi mal gruplari) alinmaz. Seri numarali malzemeler (trafo, pano, hucre ...)
' IQ09'dan (yalniz birimin malzemeleri) seri numarasiyla gelir: her seri bir satir (1 adet, birim deger).
' Kayit: _SB_<IL> (paketli, 14 sutun; CDP + EPP, D ve K depolari birlikte).
' Sayfalar musteri biriminin kilitli tasarimindan kopyalanir (Y_KUR sebeke:=True).
'==========================================================

Public Function S_ADLAR() As Variant
    S_ADLAR = Array("S_ANA PANEL", "S_MALZEME_ARA", "S_CDP_STOK", "S_CDP_RAPOR", "S_EPP_STOK", "S_EPP_RAPOR", _
        "S_BÝRLEÞÝK_STOK", "S_BÝRLEÞÝK_RAPOR", "S_ÝLÇE_STOK", "S_ÝLÇE_RAPOR")
End Function

Public Function S_TUR(ByVal ad As String) As String
    If ad = "S_ANA PANEL" Then
        S_TUR = "PANEL"
    ElseIf ad = "S_MALZEME_ARA" Then
        S_TUR = "ARAMA"
    ElseIf Right$(ad, 5) = "_STOK" Then
        S_TUR = "STOK"
    Else
        S_TUR = "RAPOR"
    End If
End Function

Public Function AKSORA_SEBEKE_SAYFA(ByVal sh As Object) As Boolean
    Dim ad As Variant
    If Not TypeOf sh Is Worksheet Then Exit Function
    If Left$(sh.Name, 2) <> "S_" Then Exit Function
    For Each ad In S_ADLAR()
        If sh.Name = CStr(ad) Then AKSORA_SEBEKE_SAYFA = (CStr(sh.Range("BX1").Value2) = S_ETIKET): Exit Function
    Next ad
End Function

Public Sub AKSORA_BIRIM_SEBEKE()
    Dim ac As Boolean, no As Long, metin As String
    If Not BIRIM_SIFRE_KONTROL("SEBEKE", "ÞEBEKE BÝRÝMÝ") Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÞEBEKE BÝRÝMÝ", "Birim açýlýyor...")
    On Error GoTo son
    YATIRIM_KAPAK_AC False, True
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox metin, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_SEBEKE_GIRIS()
    Dim ac As Boolean, no As Long, metin As String, kod As String
    kod = CStr(ThisWorkbook.Worksheets(SEBEKE_KAPAK).Range("AZ1").Value2)
    If Len(kod) = 0 Then MsgBox "Lütfen bir il seçiniz.", vbInformation, "AKSORA": Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÞEBEKE BÝRÝMÝ", "Ýl stoklarý ve ekranlar hazýrlanýyor...")
    On Error GoTo son
    S_GIRIS kod
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox metin, vbExclamation, "AKSORA"
End Sub

' Kopyalanan sayfanin dugmeleri sebeke birimine baglanir.
Public Sub S_TEMIZLE(ByVal ws As Worksheet)
    Select Case S_TUR(ws.Name)
        Case "PANEL": S_PANEL_TEMIZLE ws
        Case "ARAMA": Y_ARAMA_TEMIZLE ws
        Case "STOK": Y_STOK_TEMIZLE ws
        Case Else: Y_RAPOR_TEMIZLE ws
    End Select
    If S_TUR(ws.Name) = "STOK" Then ws.Range("A7").Value2 = "Veri bekleniyor: STOKLARI GÜNCELLE ile depo stoklarý ve seri numaralarý SAP'den alýnýr."
    If S_TUR(ws.Name) = "RAPOR" Then ws.Range("A9").Value2 = "Veri bekleniyor: stoklar güncellenince rapor oluþacak."
    S_BAGLA ws
End Sub

Public Sub S_BAGLA(ByVal ws As Worksheet)
    Dim s As Shape
    Y_BAGLA Y_SEKIL(ws, "btnAnaPanelDon"), "S_ANA PANEL"
    Y_BAGLA Y_SEKIL(ws, "btnMalzemeAnaPanel"), "S_ANA PANEL"
    Set s = Y_SEKIL(ws, "SAP_STOK_GUNCELLE_BTN")
    If Not s Is Nothing Then
        s.OnAction = BIRIM_MAKRO("AKSORA_SEBEKE_GUNCELLE")
        Y_YAZ s, "SAP STOKLARINI GÜNCELLE"
    End If
    If ws.Name = "S_MALZEME_ARA" Then
        Set s = Y_SEKIL(ws, "AKSORA_TOPLU_GUNCELLE")
        If Not s Is Nothing Then
            Y_YAZ s, "BÜTÜN ÝLLERÝ GÜNCELLE" & vbLf & "MB52 + IQ09  |  5 ÝL"
            s.OnAction = BIRIM_MAKRO("AKSORA_SEBEKE_BUTUN_ILLER")
        End If
        Set s = Y_SEKIL(ws, "AKSORA_TOPLU_VURGU")
        If Not s Is Nothing Then s.OnAction = BIRIM_MAKRO("AKSORA_SEBEKE_BUTUN_ILLER")
        Y_YAZ Y_SEKIL(ws, "AKSORA_TOPLU_DURUM"), "Arama, her ilin yukarýdaki tarihli þebeke stoklarýný kullanýr."
        Y_YAZ Y_SEKIL(ws, "AKSORA_ARAMA_SABIT_ACIKLAMA"), "CDP ve EPP depolarý ile ilçe depolarý aranýr (sayaç ve modem hariç); seri numarasýyla da aranabilir."
        On Error Resume Next
        If CStr(ws.Range("A3").Value2) <> "Þebeke Birimi Stoklarý" Then
            ws.Unprotect ""
            ws.Range("A3").Value2 = "Þebeke Birimi Stoklarý"
            ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
        End If
        On Error GoTo 0
    End If
End Sub

Private Sub S_PANEL_TEMIZLE(ByVal ws As Worksheet)
    Dim s As Shape, ad As String, b As Variant
    For Each s In ws.Shapes
        ad = s.Name
        If Left$(ad, 20) = "AKSORA15_KART_DEGER_" Then
            If Right$(ad, 1) = "0" Then Y_YAZ s, "Veri bekleniyor" Else Y_YAZ s, "-"
        End If
        If Left$(ad, 18) = "AKSORA15_KART_LED_" Then s.Fill.ForeColor.RGB = RGB(145, 162, 176)
    Next s
    Set s = Y_SEKIL(ws, "btnBaglantiKontrol")
    If Not s Is Nothing Then
        Y_YAZ s, "ÝHTÝYAÇ BUL"
        s.AlternativeText = vbNullString
        s.OnAction = BIRIM_MAKRO("AKSORA_SEBEKE_IHTIYAC")
    End If
    Y_YAZ Y_SEKIL(ws, "btnMalzemeAraPanel"), "MALZEME ARAMA": Y_BAGLA Y_SEKIL(ws, "btnMalzemeAraPanel"), "S_MALZEME_ARA"
    Y_YAZ Y_SEKIL(ws, "btnTumStok"), "TÜM STOKLARI GÜNCELLE"
    Y_YAZ Y_SEKIL(ws, "btnCDP"), "CDP GÜNCELLE"
    Y_YAZ Y_SEKIL(ws, "btnIlce"), "EPP GÜNCELLE"
    For Each b In Array("btnTumStok", "btnCDP", "btnIlce")
        Set s = Y_SEKIL(ws, CStr(b))
        If Not s Is Nothing Then s.OnAction = BIRIM_MAKRO("AKSORA_SEBEKE_GUNCELLE")
    Next b
    Y_YAZ Y_SEKIL(ws, "btnYuk"), "ÝLÇE DEPO STOKLARI": Y_BAGLA Y_SEKIL(ws, "btnYuk"), "S_ÝLÇE_STOK"
    Set s = Y_SEKIL(ws, "AKSORA15_IL_DEGISTIR")
    If Not s Is Nothing Then s.OnAction = BIRIM_MAKRO("AKSORA_BIRIM_SEBEKE")
    S_HIZLI ws
End Sub

' Hizli erisim: malzeme arama + 8 stok/rapor sayfasi ayni satirda esit aralikla.
Private Sub S_HIZLI(ByVal ws As Worksheet)
    Dim s As Shape, i As Long, ilk As Shape, son As Shape, x0 As Double, x1 As Double, bw As Double, g As Double
    Dim adlar As Variant, hedefler As Variant, yeni As Shape
    Set ilk = Y_SEKIL(ws, "MUSTERI_HIZLI_0"): Set son = Y_SEKIL(ws, "MUSTERI_HIZLI_5")
    If ilk Is Nothing Or son Is Nothing Then Exit Sub
    x0 = ilk.Left: x1 = son.Left + son.Width: g = 6
    For i = 6 To 8
        If Y_SEKIL(ws, "MUSTERI_HIZLI_" & i) Is Nothing Then
            Set yeni = son.Duplicate
            yeni.Name = "MUSTERI_HIZLI_" & i
            yeni.top = son.top
        End If
    Next i
    bw = (x1 - x0 - 8 * g) / 9
    adlar = Array("MALZEME ARAMA", "CDP STOK", "CDP RAPOR", "EPP STOK", "EPP RAPOR", _
        "BÝRLEÞÝK STOK", "BÝRLEÞÝK RAPOR", "ÝLÇE STOK", "ÝLÇE RAPOR")
    hedefler = Array("S_MALZEME_ARA", "S_CDP_STOK", "S_CDP_RAPOR", "S_EPP_STOK", "S_EPP_RAPOR", _
        "S_BÝRLEÞÝK_STOK", "S_BÝRLEÞÝK_RAPOR", "S_ÝLÇE_STOK", "S_ÝLÇE_RAPOR")
    For i = 0 To 8
        Set s = Y_SEKIL(ws, "MUSTERI_HIZLI_" & i)
        If Not s Is Nothing Then
            s.Left = x0 + i * (bw + g): s.Width = bw: s.top = ilk.top: s.Height = ilk.Height
            Y_YAZ s, CStr(adlar(i))
            On Error Resume Next
            s.TextFrame2.WordWrap = msoTrue
            s.TextFrame2.MarginLeft = 2: s.TextFrame2.MarginRight = 2
            On Error GoTo 0
            Y_BAGLA s, CStr(hedefler(i))
        End If
    Next i
    ws.Range("BX25").Value2 = "SP_V1"
End Sub

' Secili ile gore basliklar, kart basliklari, alt bilgi ve panel bandi.
Private Sub S_IL_UYGULA(ByVal kod As String)
    Dim ad As Variant, ws As Worksheet, il As String, s As Shape
    il = Y_IL_ADI(kod)
    For Each ad In S_ADLAR()
        Set ws = AKSORA_SAYFA(CStr(ad))
        If CStr(ws.Range("BX20").Value2) <> kod Then
            ws.Unprotect ""
            Select Case S_TUR(ws.Name)
                Case "PANEL"
                    Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_BASLIK_B"), "CDP DEPOLARI / " & AKSORA_IL_TESIS(kod, "CDP")
                    Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_BASLIK_L"), "EPP DEPOLARI / " & AKSORA_IL_TESIS(kod, "EPP")
                    Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_BASLIK_Q"), "ÝLÇE DEPOLARI (CDP + EPP)"
                    Y_YAZ Y_SEKIL(ws, "AKSORA15_ALT_KURUM"), "ÇORUH ELEKTRÝK DAÐITIM A.Þ. | " & il & " Ýl Müdürlüðü"
                    Y_YAZ Y_SEKIL(ws, "AKSORA15_PANEL_TARIHI"), "Þebeke Birimi  |  Panel kontrolü: " & Format$(Now, "dd.mm.yyyy hh:nn")
                    Set s = Y_SEKIL(ws, "MUSTERI_ANA_SECIM_SERIDI")
                    If Not s Is Nothing Then
                        s.Fill.ForeColor.RGB = RGB(224, 242, 254)
                        Y_YAZ s, il & " Þebeke Birimi"
                        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(12, 45, 79)
                    End If
                    Y_BANNER ws, kod, "AKSORA_SEBEKE_PANEL_BANTLARI.png"
                Case "STOK"
                    Y_YAZ Y_SEKIL(ws, "AKT1_STOK_BASLIK"), Y_BASLIK(ws.Name) & "  |  " & il & " Ýl Müdürlüðü"
                Case "ARAMA"
                Case Else
                    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | " & Y_BASLIK(ws.Name) & "  |  " & il
                    Y_YAZ Y_SEKIL(ws, "AKSORA_RP_ALT"), "AKSORA  |  " & Y_BASLIK(ws.Name) & "  |  " & il & " Ýl Müdürlüðü"
            End Select
            ws.Range("BX20").Value2 = kod
            Y_KORU ws
        End If
    Next ad
End Sub

' Il secim ekranindan giris: sayfalar kurulur, secili ile uyarlanir, yalniz S_ sayfalari gorunur.
Private Sub S_GIRIS(ByVal kod As String)
    Dim ev As Boolean, ad As Variant, k As Worksheet, panel As Worksheet, no As Long, metin As String
    ev = application.EnableEvents
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    mYonlendirme = True
    kod = UCase$(Trim$(kod))
    AKSORA_BEKLE_ILERLE 0.45, "Sayfalar hazýrlanýyor..."
    Y_KUR False, True
    S_IL_UYGULA kod
    AKSORA_BEKLE_ILERLE 0.6, "Ýl stoklarý yükleniyor..."
    S_IL_VERI kod
    AKSORA_BEKLE_ILERLE 0.85, "Ana panel hazýrlanýyor..."
    S_PANEL_YENILE
    S_ARAMA_TARIH
    For Each ad In S_ADLAR()
        AKSORA_SAYFA(CStr(ad)).Visible = xlSheetVisible
    Next ad
    Y_SEKME_SIRASI False, True
    Set panel = AKSORA_SAYFA("S_ANA PANEL")
    panel.Select Replace:=True
    For Each k In ThisWorkbook.Worksheets
        If Not AKSORA_SEBEKE_SAYFA(k) Then
            If k.Visible = xlSheetVisible Then k.Visible = xlSheetVeryHidden
        End If
    Next k
    ' Ihtiyac bul sekmesi sebeke sekmelerinde kalir (il degistirince kaybolmaz).
    AKSORA_SEBEKE_IH_SEKME AKSORA_SAYFA("S_MALZEME_ARA")
    panel.Select Replace:=True
    AKSORA_YATIRIM_GORUNUM panel
Cikis:
    On Error Resume Next
    mYonlendirme = False
    application.EnableEvents = ev: application.ScreenUpdating = True
    If no <> 0 Then MsgBox "Þebeke birimi açýlamadý." & vbCrLf & metin & vbCrLf & "(Hata " & no & ")", vbExclamation, "AKSORA"
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    application.DisplayAlerts = True
    Resume Cikis
End Sub

'---------- Sebeke stoklari ----------
Private Function S_AKTIF_IL() As String
    On Error Resume Next
    S_AKTIF_IL = UCase$(Trim$(CStr(AKSORA_SAYFA("S_ANA PANEL").Range("BX20").Value2)))
    On Error GoTo 0
    If Len(S_AKTIF_IL) = 0 Then S_AKTIF_IL = "ARTVIN"
End Function

Private Function S_ARSIV_SAYFA(ByVal il As String, ByVal olustur As Boolean) As Worksheet
    Dim ad As String
    ad = "_SB_" & UCase$(Trim$(il))
    If olustur Then Set S_ARSIV_SAYFA = Y_KAYIT_SAYFA(ad): Exit Function
    On Error Resume Next
    Set S_ARSIV_SAYFA = ThisWorkbook.Worksheets(ad)
    On Error GoTo 0
End Function

Public Function AKSORA_SEBEKE_ARSIV_SAYFA(ByVal il As String) As Worksheet
    Set AKSORA_SEBEKE_ARSIV_SAYFA = S_ARSIV_SAYFA(il, False)
End Function

' Ilin son sebeke guncellemesi (kayit yoksa 0).
Public Function AKSORA_SEBEKE_IL_SON_TARIH(ByVal il As String) As Date
    Dim ar As Worksheet, v As Variant
    Set ar = S_ARSIV_SAYFA(il, False)
    If ar Is Nothing Then Exit Function
    v = ar.Range("A1").Value
    If Not IsError(v) Then
        If IsDate(v) Then AKSORA_SEBEKE_IL_SON_TARIH = CDate(v)
    End If
End Function

' Sayac / modem: musteri biriminin seri numarali mal gruplari ve sayac / modem tanimlari.
Private Function S_MUSTERI_MALZEMESI(ByVal mg As String, ByVal tanim As String) As Boolean
    Dim t As String
    mg = UCase$(Trim$(mg))
    If mg = "M03550000" Or mg = "M03550100" Or mg = "M03250000" Then S_MUSTERI_MALZEMESI = True: Exit Function
    t = Y_NORM(tanim)
    S_MUSTERI_MALZEMESI = (Left$(t, 6) = "SAYAC " Or InStr(t, "MODEM") > 0)
End Function

' Iki 14 sutunlu listeyi alt alta ekler (sira korunur).
Private Function S_EKLE(ByVal a As Variant, ByVal b As Variant) As Variant
    Dim na As Long, nb As Long, r As Long, c As Long, s() As Variant
    If IsArray(a) Then na = UBound(a, 1)
    If IsArray(b) Then nb = UBound(b, 1)
    If na + nb = 0 Then Exit Function
    ReDim s(1 To na + nb, 1 To 14)
    For r = 1 To na
        For c = 1 To 14: s(r, c) = a(r, c): Next c
    Next r
    For r = 1 To nb
        For c = 1 To 14: s(na + r, c) = b(r, c): Next c
    Next r
    S_EKLE = s
End Function

' MB52 (12 sutun) -> sebeke satirlari (14 sutun): sistemin D depolari + ilce K depolari, sayac / modem haric.
Private Function S_DONUSTUR(ByVal v As Variant, ByVal il As String, ByVal sis As String) As Variant
    Dim a As Variant, r As Long, c As Long, n As Long, s() As Variant
    If sis = "CDP" Then
        a = S_EKLE(Y_DONUSTUR(v, il, 7), Y_DONUSTUR(v, il, 5))
    Else
        a = S_EKLE(Y_DONUSTUR(v, il, 8), Y_DONUSTUR(v, il, 6))
    End If
    If Not IsArray(a) Then Exit Function
    ReDim s(1 To UBound(a, 1), 1 To 14)
    For r = 1 To UBound(a, 1)
        If Not S_MUSTERI_MALZEMESI(CStr(a(r, 4)), CStr(a(r, 6))) Then
            n = n + 1
            For c = 1 To 14: s(n, c) = a(r, c): Next c
        End If
    Next r
    If n = 0 Then Exit Function
    S_DONUSTUR = S_KIRP(s, n)
End Function

Private Function S_KIRP(ByRef a As Variant, ByVal n As Long) As Variant
    Dim s() As Variant, r As Long, c As Long
    If n <= 0 Then Exit Function
    ReDim s(1 To n, 1 To 14)
    For r = 1 To n
        For c = 1 To 14: s(r, c) = a(r, c): Next c
    Next r
    S_KIRP = s
End Function

' Seri numaralari (IQ09) eklenir: seri numarali malzemede her seri bir satir (1 adet, birim deger);
' MB52 miktari seri sayisindan fazlaysa fark seri numarasiz satir olarak kalir. IQ09 alinamazsa liste aynen doner.
Private Function S_SERI_EKLE(ByVal a As Variant, ByVal sis As String, ByVal tesis As String, _
    ByRef adet As Long, ByRef notMetin As String) As Variant
    Dim d As Object, r As Long, i As Long, j As Long, c As Long, k As String, x As Variant, mallar() As String
    Dim ses As Object, msg As String, mesaj As String, iq As Variant, grup As Object, sSeri() As String, sParti() As String
    Dim sKul() As Boolean, sonuc() As Variant, n As Long, m As Long, q As Double, kalan As Double, birim As Double
    Dim parti As String, liste As Collection, tur As Long
    S_SERI_EKLE = a: adet = 0
    If Not IsArray(a) Then Exit Function
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    For r = 1 To UBound(a, 1)
        k = Y_KOD_NORM(a(r, 5))
        If Len(k) > 0 Then d(k) = True
    Next r
    If d.Count = 0 Then Exit Function
    ReDim mallar(0 To d.Count - 1)
    i = 0
    For Each x In d.keys
        mallar(i) = CStr(x): i = i + 1
    Next x
    Set ses = SAP_SESSION_AL(sis, msg)
    If ses Is Nothing Then notMetin = notMetin & sis & ": SAP oturumu yok, seri numaralarý alýnamadý.  ": Exit Function
    iq = AKSORA_SEBEKE_IQ09(ses, tesis, mallar, mesaj)
    If Not IsArray(iq) Then
        If Len(mesaj) > 0 Then notMetin = notMetin & sis & " seri numaralarý alýnamadý: " & mesaj & ".  "
        Exit Function
    End If
    ' depo|malzeme -> seri sira numaralari
    ReDim sSeri(1 To UBound(iq, 1)): ReDim sParti(1 To UBound(iq, 1)): ReDim sKul(1 To UBound(iq, 1))
    Set grup = CreateObject("Scripting.Dictionary"): grup.CompareMode = vbTextCompare
    For i = 1 To UBound(iq, 1)
        sSeri(i) = CStr(iq(i, 3)): sParti(i) = UCase$(Trim$(CStr(iq(i, 4))))
        k = UCase$(Trim$(CStr(iq(i, 1)))) & "|" & Y_KOD_NORM(iq(i, 2))
        If Not grup.Exists(k) Then grup.Add k, New Collection
        grup(k).Add i
    Next i
    n = 0
    For r = 1 To UBound(a, 1)
        k = UCase$(Trim$(CStr(a(r, 2)))) & "|" & Y_KOD_NORM(a(r, 5))
        n = n + 1
        If grup.Exists(k) Then n = n + grup(k).Count
    Next r
    ReDim sonuc(1 To n, 1 To 14)
    For r = 1 To UBound(a, 1)
        k = UCase$(Trim$(CStr(a(r, 2)))) & "|" & Y_KOD_NORM(a(r, 5))
        q = I_SAYI(a(r, 7)): kalan = q
        parti = UCase$(Trim$(CStr(a(r, 9))))
        If grup.Exists(k) And q >= 1 Then
            Set liste = grup(k)
            birim = I_SAYI(a(r, 11)) / q
            ' Once ayni partideki (degerleme) seriler, sonra partisi bos seriler.
            For tur = 1 To 2
                For j = 1 To liste.Count
                    i = CLng(liste(j))
                    If kalan < 0.9995 Then Exit For
                    If Not sKul(i) Then
                        If (tur = 1 And sParti(i) = parti) Or (tur = 2 And Len(sParti(i)) = 0) Then
                            m = m + 1
                            For c = 1 To 14: sonuc(m, c) = a(r, c): Next c
                            sonuc(m, 7) = 1: sonuc(m, 10) = sSeri(i)
                            sonuc(m, 11) = Round(birim, 2): sonuc(m, 12) = Round(birim, 2)
                            sKul(i) = True: kalan = kalan - 1: adet = adet + 1
                        End If
                    End If
                Next j
            Next tur
        End If
        If kalan > 0.0005 Then
            m = m + 1
            For c = 1 To 14: sonuc(m, c) = a(r, c): Next c
            If kalan < q - 0.0005 Then
                sonuc(m, 7) = kalan
                sonuc(m, 11) = Round(I_SAYI(a(r, 11)) * kalan / q, 2)
            End If
        End If
    Next r
    S_SERI_EKLE = S_KIRP(sonuc, m)
End Function

' Ilin satirlari: tesis ve depo turu (ilce = K depolari).
Private Function S_SUZ(ByVal a As Variant, ByVal tesis As String, ByVal ilce As Boolean) As Variant
    Dim r As Long, c As Long, n As Long, s() As Variant
    If Not IsArray(a) Then Exit Function
    ReDim s(1 To UBound(a, 1), 1 To 14)
    For r = 1 To UBound(a, 1)
        If Trim$(CStr(a(r, 1))) = tesis And ((UCase$(Left$(Trim$(CStr(a(r, 2))), 1)) = "K") = ilce) Then
            n = n + 1
            For c = 1 To application.Min(14, UBound(a, 2)): s(n, c) = a(r, c): Next c
        End If
    Next r
    If n = 0 Then Exit Function
    S_SUZ = S_KIRP(s, n)
End Function

' Kayit dort sayfaya: CDP depolari, EPP depolari, CDP + EPP birlesik, ilce depolari (CDP + EPP).
Private Sub S_STOK_YAZ(ByVal il As String, ByVal a As Variant, ByVal tarih As Variant)
    Dim cD As Variant, eD As Variant, cK As Variant, eK As Variant
    cD = S_SUZ(a, AKSORA_IL_TESIS(il, "CDP"), False)
    eD = S_SUZ(a, AKSORA_IL_TESIS(il, "EPP"), False)
    cK = S_SUZ(a, AKSORA_IL_TESIS(il, "CDP"), True)
    eK = S_SUZ(a, AKSORA_IL_TESIS(il, "EPP"), True)
    Y_STOK_YAZ AKSORA_SAYFA("S_CDP_STOK"), cD, il, tarih
    Y_STOK_YAZ AKSORA_SAYFA("S_EPP_STOK"), eD, il, tarih
    AKSORA_BEKLE_NABIZ
    Y_STOK_YAZ AKSORA_SAYFA("S_BÝRLEÞÝK_STOK"), I_BIRLESTIR(cD, eD), il, tarih
    Y_STOK_YAZ AKSORA_SAYFA("S_ÝLÇE_STOK"), I_BIRLESTIR(cK, eK), il, tarih
End Sub

' Il degisince sayfalar o ilin kaydindan yuklenir (kayit yoksa bos).
Private Sub S_IL_VERI(ByVal kod As String)
    Dim ar As Worksheet, a As Variant, tarih As Variant
    If CStr(AKSORA_SAYFA("S_CDP_STOK").Range("BX19").Value2) = kod And _
        CStr(AKSORA_SAYFA("S_ÝLÇE_STOK").Range("BX19").Value2) = kod Then Exit Sub
    Set ar = S_ARSIV_SAYFA(kod, False)
    If Not ar Is Nothing Then
        tarih = ar.Range("A1").Value
        a = AKSORA_PAKET_OKU(ar)
    End If
    S_STOK_YAZ kod, a, tarih
End Sub

Private Sub S_DURUM(ByVal metin As String)
    If Not AKSORA_ADMIN_TOPLU Then AKSORA_BEKLE_ILERLE 0.5, metin
    application.StatusBar = "AKSORA | Þebeke | " & metin
    AKSORA_ADMIN_DURUM metin
    If mYToplu Then Y_TOPLU_DURUM metin, "S_MALZEME_ARA"
    Y_SERIT "Güncelleniyor  •  " & mYSira & metin, 1, "S_ANA PANEL"
    DoEvents
End Sub

' Dugmeye gore kapsam: C = CDP, E = EPP (her biri D depolari + ilce depolari).
Public Sub AKSORA_SEBEKE_GUNCELLE()
    Dim cagiran As String, kapsam As String, bilgi As String, ac As Boolean
    If AKSORA_MESGUL_UYAR(AKSORA_V11_MESGUL Or mYCalisiyor) Then Exit Sub
    On Error Resume Next
    cagiran = CStr(application.Caller)
    On Error GoTo 0
    Select Case cagiran
        Case "btnCDP": kapsam = "C"
        Case "btnIlce": kapsam = "E"
        Case Else: kapsam = "CE"
    End Select
    On Error Resume Next
    If Left$(ActiveSheet.Name, 6) = "S_CDP_" Then kapsam = "C"
    If Left$(ActiveSheet.Name, 6) = "S_EPP_" Then kapsam = "E"
    On Error GoTo 0
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÞEBEKE", Y_IL_ADI(S_AKTIF_IL()) & " þebeke stoklarý SAP'den alýnýyor...", 0.1)
    S_GUNCELLE S_AKTIF_IL(), kapsam, False, bilgi
    If ac Then AKSORA_BEKLE_KAPAT
End Sub

Private Function S_GUNCELLE(ByVal il As String, ByVal kapsam As String, ByVal sessiz As Boolean, ByRef bilgi As String) As Boolean
    Dim v As Variant, aC As Variant, aE As Variant, eski As Variant, a As Variant, b As Variant, mesaj As String, sis As Variant
    Dim tarih As Date, bas As Double, sure As Double, ev As Boolean, sc As Boolean, hesap As XlCalculation
    Dim ekran As Boolean, mesgulOnce As Boolean, hMesaj As String, ar As Worksheet, ws As Worksheet, tesis As String
    Dim nc As Long, ne As Long, nSeri As Long, nS As Long, seriNot As String
    If mYCalisiyor Then Exit Function
    mYCalisiyor = True: bas = Timer
    mesgulOnce = AKSORA_V11_MESGUL
    ev = application.EnableEvents: sc = application.ScreenUpdating: hesap = application.Calculation
    On Error GoTo Hata
    il = UCase$(Trim$(il))
    On Error Resume Next
    Set ws = AKSORA_SAYFA("S_CDP_STOK")
    If Not ws Is Nothing Then ekran = (CStr(ws.Range("BX19").Value2) = il)
    On Error GoTo Hata
    Y_CANLI_BASLAT "S_ANA PANEL", Y_IL_ADI(il) & "  •  SAP baðlantýsý hazýrlanýyor..."
    AKSORA_V11_MESGUL = True
    AKSORA_SAP_OLE_SESSIZ True
    For Each sis In Array("CDP", "EPP")
        If InStr(kapsam, Left$(CStr(sis), 1)) > 0 Then
            tesis = AKSORA_IL_TESIS(il, CStr(sis))
            S_DURUM Y_IL_ADI(il) & " | " & sis & " " & tesis & " depo stoklarý SAP'den alýnýyor (MB52)..."
            mesaj = vbNullString
            v = AKSORA_YATIRIM_MB52(CStr(sis), il, mesaj)
            If Not IsArray(v) Then Err.Raise vbObjectError + 2121, , sis & " " & tesis & ": " & mesaj
            b = S_DONUSTUR(v, il, CStr(sis))
            v = Empty
            ' SAP'den satir gelmediyse ve onceki kayitta o tesisin satirlari varsa bos sonuc kaydedilmez.
            If Not IsArray(b) Then
                Set ar = S_ARSIV_SAYFA(il, False)
                If Not ar Is Nothing Then
                    If IsArray(I_SISTEM_SATIRLARI(AKSORA_PAKET_OKU(ar), tesis)) Then Err.Raise vbObjectError + 2122, , _
                        sis & " " & tesis & ": SAP'den depo satýrý gelmedi; önceki kayýt korundu."
                End If
            End If
            S_DURUM Y_IL_ADI(il) & " | " & sis & " " & tesis & " seri numaralarý SAP'den alýnýyor (IQ09)..."
            nS = 0
            b = S_SERI_EKLE(b, CStr(sis), tesis, nS, seriNot)
            nSeri = nSeri + nS
            If sis = "CDP" Then aC = b Else aE = b
        End If
    Next sis
    S_DURUM Y_IL_ADI(il) & " | Sayfalar yazýlýyor..."
    AKSORA_V11_MESGUL = mesgulOnce
    application.EnableEvents = False: application.Calculation = xlCalculationManual
    application.ScreenUpdating = False
    ' Yalniz bir sistem guncellenince digerinin son kaydi korunur.
    If InStr(kapsam, "C") = 0 Or InStr(kapsam, "E") = 0 Then
        Set ar = S_ARSIV_SAYFA(il, False)
        If Not ar Is Nothing Then eski = AKSORA_PAKET_OKU(ar)
        If InStr(kapsam, "C") = 0 Then aC = I_SISTEM_SATIRLARI(eski, AKSORA_IL_TESIS(il, "CDP"))
        If InStr(kapsam, "E") = 0 Then aE = I_SISTEM_SATIRLARI(eski, AKSORA_IL_TESIS(il, "EPP"))
    End If
    If IsArray(aC) Then nc = UBound(aC, 1)
    If IsArray(aE) Then ne = UBound(aE, 1)
    a = S_EKLE(aC, aE)
    tarih = Now
    Set ar = S_ARSIV_SAYFA(il, True)
    ar.Range("A1").Value = tarih: ar.Range("B1").Value2 = il
    AKSORA_PAKET_YAZ ar, a
    sure = Timer - bas: If sure < 0 Then sure = sure + 86400#
    ThisWorkbook.names.Add Name:="_AKSORA_SEBEKE_SURE_" & il, RefersTo:="=" & Trim$(Str$(Round(sure, 2))), Visible:=False
    If ekran Then
        S_STOK_YAZ il, a, tarih
        S_PANEL_YENILE
        S_ARAMA_TARIH
    End If
    application.Calculation = hesap: application.EnableEvents = ev
    application.ScreenUpdating = sc
    bilgi = Y_IL_ADI(il) & ": güncellendi (" & AKSORA_SAYI_METNI(sure, "0.0") & " sn, " & _
        AKSORA_SAYI_METNI(nSeri, "#,##0") & " seri no)" & IIf(Len(seriNot) > 0, "  " & seriNot, "")
    S_GUNCELLE = True
    If Not mYToplu Then Y_SERIT "Güncelleme tamamlandý  |  " & S_SERIT_METNI(), 2, "S_ANA PANEL"
    If Not mYToplu And Not sessiz Then Y_PANEL_GOSTER "S_ANA PANEL"
    If Not sessiz Then AKSORA_BEKLE_KAPAT
    If Not sessiz Then MsgBox "Þebeke birimi | " & Y_IL_ADI(il) & " güncellendi." & vbCrLf & vbCrLf & _
        "CDP " & AKSORA_IL_TESIS(il, "CDP") & " (depolar + ilçe depolarý): " & AKSORA_SAYI_METNI(nc, "#,##0") & " satýr" & vbCrLf & _
        "EPP " & AKSORA_IL_TESIS(il, "EPP") & " (depolar + ilçe depolarý): " & AKSORA_SAYI_METNI(ne, "#,##0") & " satýr" & vbCrLf & _
        "Seri numaralý malzeme (IQ09): " & AKSORA_SAYI_METNI(nSeri, "#,##0") & vbCrLf & _
        IIf(Len(seriNot) > 0, seriNot & vbCrLf, "") & _
        "Sayaç ve modem alýnmaz." & vbCrLf & _
        "Süre: " & AKSORA_SAYI_METNI(sure, "0.00") & " sn", IIf(Len(seriNot) > 0, vbExclamation, vbInformation), "AKSORA | Þebeke Birimi"
Cikis:
    On Error Resume Next
    AKSORA_SAP_OLE_SESSIZ False
    AKSORA_V11_MESGUL = mesgulOnce
    application.Calculation = hesap: application.EnableEvents = ev: application.ScreenUpdating = sc
    application.StatusBar = False
    mYCalisiyor = False
    Exit Function
Hata:
    hMesaj = "Hata " & CStr(Err.Number) & ": " & Err.Description
    bilgi = Y_IL_ADI(il) & ": güncellenemedi; " & hMesaj
    On Error Resume Next
    application.Calculation = hesap: application.EnableEvents = ev: application.ScreenUpdating = True
    If Not mYToplu Then Y_SERIT "Güncelleme tamamlanamadý  |  " & hMesaj, 3, "S_ANA PANEL"
    If Not sessiz Then AKSORA_BEKLE_KAPAT
    If Not sessiz Then MsgBox "Þebeke stoklarý güncellenemedi." & vbCrLf & hMesaj, vbExclamation, "AKSORA | Þebeke Birimi"
    On Error GoTo 0
    Resume Cikis
End Function

' Bes ilin sebeke stoklari sirayla alinir; ekrandaki il sayfalara, digerleri kendi kaydina yazilir.
Public Sub AKSORA_SEBEKE_BUTUN_ILLER()
    Dim il As Variant, bilgi As String, sonuc As String, adet As Long, bas As Double, sure As Double
    Dim hataMetni As String, metin As String, sc As Boolean, adim As Long, kart As Boolean
    If AKSORA_MESGUL_UYAR(AKSORA_V11_MESGUL Or mYCalisiyor Or mYToplu) Then Exit Sub
    If Not AKSORA_ADMIN_TOPLU Then
        If MsgBox("Beþ ilin (Artvin, Trabzon, Gümüþhane, Giresun, Rize) CDP ve EPP depo stoklarý ile seri numaralarý SAP'den güncellenecek. Devam edilsin mi?", _
            vbYesNo + vbQuestion, "AKSORA | Þebeke Birimi") <> vbYes Then Exit Sub
        kart = AKSORA_BEKLE_AC("AKSORA  |  ÞEBEKE  |  BÜTÜN ÝLLER", "Beþ ilin þebeke stoklarý güncelleniyor...", 0.03)
    End If
    sc = application.ScreenUpdating
    mYToplu = True: bas = Timer
    application.ScreenUpdating = True
    On Error GoTo Hata
    For Each il In Array("ARTVIN", "TRABZON", "GUMUSHANE", "GIRESUN", "RIZE")
        If AKSORA_ADMIN_IPTAL Then sonuc = sonuc & "Durduruldu: kalan iller atlandý." & vbCrLf: Exit For
        bilgi = vbNullString
        adim = adim + 1: mYSira = "Bütün iller " & adim & "/5  •  "
        Y_TOPLU_DURUM Y_IL_ADI(CStr(il)) & " güncelleniyor...", "S_MALZEME_ARA"
        If S_GUNCELLE(CStr(il), "CE", True, bilgi) Then adet = adet + 1
        sonuc = sonuc & bilgi & vbCrLf
    Next il
Bitir:
    On Error Resume Next
    mYToplu = False: mYSira = vbNullString
    sure = Timer - bas: If sure < 0 Then sure = sure + 86400#
    ThisWorkbook.names.Add Name:="_AKSORA_SEBEKE_SON_SURE", RefersTo:="=" & Trim$(Str$(Round(sure, 2))), Visible:=False
    metin = IIf(Len(hataMetni) > 0, "Ýþlem durduruldu. ", "Ýþlem tamamlandý. ") & adet & "/5 il güncellendi." & vbLf & _
        "Geçen süre: " & Format$(CLng(Fix(sure)) \ 60, "00") & ":" & Format$(CLng(Fix(sure)) Mod 60, "00")
    Y_TOPLU_DURUM metin, "S_MALZEME_ARA"
    S_PANEL_YENILE
    S_ARAMA_TARIH
    application.StatusBar = False
    Y_PANEL_GOSTER "S_ANA PANEL"
    application.ScreenUpdating = sc
    On Error GoTo 0
    If kart Then AKSORA_BEKLE_KAPAT
    If AKSORA_ADMIN_TOPLU Then AKSORA_ADMIN_SONUC = AKSORA_ADMIN_SONUC & "ÞEBEKE:" & vbCrLf & sonuc & IIf(Len(hataMetni) > 0, hataMetni & vbCrLf, ""): Exit Sub
    MsgBox "Þebeke birimi | Bütün iller" & vbCrLf & vbCrLf & sonuc & IIf(Len(hataMetni) > 0, vbCrLf & hataMetni & vbCrLf, "") & vbCrLf & _
        "Toplam süre: " & AKSORA_SURE_METNI(sure), IIf(adet = 5, vbInformation, vbExclamation), "AKSORA | Þebeke Birimi"
    Exit Sub
Hata:
    hataMetni = Err.Description
    Resume Bitir
End Sub

'---------- Sebeke ana paneli ----------
Private Function S_SERI_SAY(ByVal ws As Worksheet) As Long
    Dim son As Long, v As Variant, r As Long
    If ws Is Nothing Then Exit Function
    son = AKSORA_M_SON(ws)
    If son < 7 Then Exit Function
    v = ws.Range("J7:J" & son).Value2
    If Not IsArray(v) Then Exit Function
    For r = 1 To UBound(v, 1)
        If Not IsError(v(r, 1)) Then
            If Len(Trim$(CStr(v(r, 1)))) > 0 Then S_SERI_SAY = S_SERI_SAY + 1
        End If
    Next r
End Function

Private Function S_SERIT_METNI() As String
    Dim adlar As Variant, etk As Variant, i As Long, d As Object, satir As Long, deger As Double, tarih As Date
    Dim toplam As Double, metin As String, seri As Long, il As String, t As String, sure As Double
    il = S_AKTIF_IL()
    adlar = Array("S_CDP_STOK", "S_EPP_STOK", "S_ÝLÇE_STOK")
    etk = Array("CDP", "EPP", "Ýlçe")
    For i = 0 To 2
        Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
        satir = 0: deger = 0
        I_OZET AKSORA_SAYFA(CStr(adlar(i))), "", d, satir, deger, tarih
        toplam = toplam + deger
        seri = seri + S_SERI_SAY(AKSORA_SAYFA(CStr(adlar(i))))
        metin = metin & "  |  " & CStr(etk(i)) & " " & AKSORA_SAYI_METNI(satir, "#,##0") & " satýr"
    Next i
    If tarih = 0 Then
        S_SERIT_METNI = "Henüz SAP güncellemesi yapýlmadý  |  CDP " & AKSORA_IL_TESIS(il, "CDP") & " ve EPP " & _
            AKSORA_IL_TESIS(il, "EPP") & " depolarý + ilçe depolarý (K001 - K999)"
        Exit Function
    End If
    If AKSORA_TOPLU_SON_SURE("_AKSORA_SEBEKE_SON_SURE") > 0 Then _
        metin = "  |  Bütün iller " & AKSORA_SURE_METNI(AKSORA_TOPLU_SON_SURE("_AKSORA_SEBEKE_SON_SURE")) & metin
    On Error Resume Next
    t = ThisWorkbook.names("_AKSORA_SEBEKE_SURE_" & il).RefersTo
    On Error GoTo 0
    If Len(t) > 1 Then sure = Val(Mid$(t, 2))
    If sure > 0 Then metin = "  |  Ýl güncelleme süresi " & AKSORA_SURE_METNI(sure) & metin
    S_SERIT_METNI = "Son güncelleme " & Format$(tarih, "dd.mm.yyyy hh:nn") & metin & "  |  Seri numaralý " & _
        AKSORA_SAYI_METNI(seri, "#,##0") & "  |  Toplam stok deðeri " & Y_TL(toplam)
End Function

Private Sub S_PANEL_YENILE()
    Dim ws As Worksheet, i As Long, k As String, d As Object, satir As Long, deger As Double, tarih As Date, adlar As Variant
    Set ws = AKSORA_SAYFA("S_ANA PANEL")
    If ws Is Nothing Then Exit Sub
    ws.Unprotect ""
    If CStr(ws.Range("BX25").Value2) <> "SP_V1" Then S_HIZLI ws
    adlar = Array("S_CDP_STOK", "S_EPP_STOK", "S_ÝLÇE_STOK")
    For i = 0 To 2
        k = Choose(i + 1, "B", "L", "Q")
        Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
        satir = 0: deger = 0: tarih = 0
        I_OZET AKSORA_SAYFA(CStr(adlar(i))), "", d, satir, deger, tarih
        If satir = 0 Then tarih = 0
        If tarih > 0 Then
            Y_KART_TARIH ws, k, tarih
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "1"), Format$(tarih, "dd.mm.yyyy hh:nn")
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "2"), AKSORA_SAYI_METNI(satir, "#,##0")
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "3"), Y_TL(deger)
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "4"), AKSORA_SAYI_METNI(d.Count, "#,##0")
        Else
            Y_KART_DURUM ws, k, "Veri bekleniyor", RGB(145, 162, 176), RGB(29, 78, 216)
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "1"), "-"
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "2"), "-"
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "3"), "-"
            Y_YAZ Y_SEKIL(ws, "AKSORA15_KART_DEGER_" & k & "4"), "-"
        End If
    Next i
    Y_YAZ Y_SEKIL(ws, "AKSORA15_PANEL_TARIHI"), "Þebeke Birimi  |  Panel kontrolü: " & Format$(Now, "dd.mm.yyyy hh:nn")
    Y_KORU ws
    Y_SERIT S_SERIT_METNI(), 0, "S_ANA PANEL"
End Sub

' Arama sayfasindaki il dugmelerinde her ilin son sebeke guncellemesi.
Private Sub S_ARAMA_TARIH()
    Dim ws As Worksheet, s As Shape, kod As String, isim As String, t As Date, korumali As Boolean
    On Error Resume Next
    Set ws = AKSORA_SAYFA("S_MALZEME_ARA")
    If ws Is Nothing Then Exit Sub
    korumali = ws.ProtectContents Or ws.ProtectDrawingObjects
    If korumali Then ws.Unprotect ""
    For Each s In ws.Shapes
        kod = s.AlternativeText: isim = vbNullString
        Select Case kod
            Case "GIRESUN": isim = "GÝRESUN"
            Case "TRABZON": isim = "TRABZON"
            Case "RIZE": isim = "RÝZE"
            Case "GUMUSHANE": isim = "GÜMÜÞHANE"
            Case "ARTVIN": isim = "ARTVÝN"
        End Select
        If Len(isim) > 0 And Left$(s.Name, 10) = "AKSORA_V4_" Then
            t = AKSORA_SEBEKE_IL_SON_TARIH(kod)
            s.TextFrame2.TextRange.Text = isim & vbLf & IIf(t > 0, Format$(t, "dd.mm.yyyy hh:nn"), "Henüz güncellenmedi")
        End If
    Next s
    If korumali Then Y_KORU ws
    On Error GoTo 0
End Sub

