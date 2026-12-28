Attribute VB_Name = "modAKSORA_TASARIM"
Option Explicit
Private Const IRS_SABIT_IMZA As String = "AKSORA_IRS_SABIT_V1"

Private Const etiket As String = "_AKSORA_TASARIM_P1S2R1"
Private Const AKT_PREFIX As String = "AKT1_"
' Excel ciktilarinda AKSORA baslik satirlarinin kilidi (kullanicinin VBA sifresinden bagimsiz).
Private Const T_IMZA_SIFRE As String = "AKS-imza-7c41"
Private mDonusSayfa As String
Private mCalisiyor As Boolean
Private mKurulum As Boolean
Private mExcelAktar As Boolean
Private mAzImza As Object
' Stok sayfasi bandi son cizildigi hal (sayfa -> imza): sayfa gecislerinde degisiklik yoksa yeniden cizilmez (titreme).
Private mV2Imza As Object
' Excel'e aktar: hedef dosya, toplu mod (klasor + tek depo filtresi), kaydedilen dosya.
Private mExcelYol As String
Private mExcelKapat As Boolean
Private mExcelToplu As Boolean
Private mExcelKlasor As String
Private mDepoFiltre As String
Private mExcelSonuc As String
Private mSayimExcel As Boolean
Private mSayimKilit As String
Private mTopluAdlar As Object

Public Function AKSORA_TASARIM_AKTIF() As Boolean
    Dim n As Name, ad As String
    For Each n In ThisWorkbook.names
        ad = n.Name
        If InStrRev(ad, "!") > 0 Then ad = Mid$(ad, InStrRev(ad, "!") + 1)
        If StrComp(ad, etiket, vbTextCompare) = 0 Then
            AKSORA_TASARIM_AKTIF = (n.RefersTo = "=1")
            Exit Function
        End If
    Next n
End Function

Public Sub AKSORA_P1_S2_R1_KUR()
    Dim ws As Worksheet, eski As Worksheet, s As Shape, ad As Variant
    Dim veri As Object, bag As Object, form As Object, fil As Object
    Dim a As Variant, b As Variant, k As Variant, son As Long, r As Long, c As Long
    Dim ev As Boolean, sc As Boolean, yedek As String, Hata As String, adim As String, eNo As Long, kaynak As String
    Dim sayfalar As Variant, veriAlan As String, nn As Name, onceAktif As Boolean
    If AKSORA_V11_MESGUL Or AKSORA_V13_ACILIS Or AKSORA_V13_GECIS Then
        MsgBox "Devam eden iþlem bittikten sonra tasarýmý kurun.", vbInformation, "AKSORA"
        Exit Sub
    End If
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    If Len(ThisWorkbook.Path) = 0 Or ThisWorkbook.ReadOnly Then
        Err.Raise vbObjectError + 9300, , "Önce dosyanýn yazýlabilir .xlsm kopyasýný kaydedin."
    End If
    If Len(Dir$(AKSORA_GORSEL("AKSORA_PANEL_SADE_P1.png"))) = 0 Then
        Err.Raise vbObjectError + 9301, , "AKSORA_PANEL_SADE_P1.png Excel dosyasýnýn yanýnda bulunmalýdýr."
    End If
    adim = "Aktif sayfa / tasarým durumu"
    Set eski = ActiveSheet
    onceAktif = AKSORA_TASARIM_AKTIF()
    sayfalar = Array("ANA PANEL", "CDP_STOK", "EPP_STOK", "STOKLAR", _
        "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK", "CDP_RAPOR", "EPP_RAPOR", _
        "RAPORLAR", "ÝLÇE_RAPORLAR", "YÜKLENÝCÝ_RAPOR")
    Set veri = CreateObject("Scripting.Dictionary")
    Set bag = CreateObject("Scripting.Dictionary")
    Set form = CreateObject("Scripting.Dictionary")
    Set fil = CreateObject("Scripting.Dictionary")
    ' Kurulumdan once butonlar ve veri bellekte birebir kaydedilir.
    For Each ad In sayfalar
        adim = "Sayfa ön kontrolü: " & CStr(ad)
        Set ws = T_Sayfa(CStr(ad))
        If ws Is Nothing Then Err.Raise vbObjectError + 9302, , "Eksik sayfa: " & CStr(ad)
        For Each s In ws.Shapes
            adim = "Buton ön kontrolü: " & ws.Name & " / " & s.Name
            If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
                If Len(s.OnAction) > 0 Then bag(ws.Name & "|" & s.Name) = s.OnAction
            End If
        Next s
        If T_Stok(ws) Then
            son = AKSORA_SON_SATIR(ws, "G")
            If son < 7 Then son = 7
            veriAlan = "A7:L" & son
            adim = "Stok verisini güvenceye alma: " & ws.Name & " / " & veriAlan
            veri(ws.Name & "|" & veriAlan) = ws.Range(veriAlan).Value2
            adim = "KPI ön kontrolü: " & ws.Name
            form(ws.Name) = Array(ws.Range("C3").Formula, ws.Range("C4").Formula, ws.Range("H2").Value2)
            adim = "Filtre ön kontrolü: " & ws.Name
            fil(ws.Name) = T_FiltreImza(ws)
        ElseIf T_Rapor(ws) Then
            adim = "Rapor verisini güvenceye alma: " & ws.Name
            son = AKSORA_SON_SATIR(ws, "A")
            If son < 8 Then son = 8
            veriAlan = "A8:E" & son
            veri(ws.Name & "|" & veriAlan) = ws.Range(veriAlan).Value2
        End If
    Next ad
    application.EnableEvents = False: application.ScreenUpdating = False
    yedek = AKSORA_KAYIT_KLASORU() & application.PathSeparator & "AKSORA_TASARIM_ONCESI_" & _
        Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
    If Len(Dir$(yedek)) > 0 Then Err.Raise vbObjectError + 9303, , "Ayný saniyede ikinci kurulum yapýlmaz."
    adim = "Kurulum öncesi yedek dosyayý kaydetme"
    ThisWorkbook.SaveCopyAs yedek
    mKurulum = True
    adim = "Tasarým durum kaydýný oluþturma"
    ThisWorkbook.names.Add Name:=etiket, RefersTo:="=1", Visible:=False
    For Each ad In sayfalar
        adim = "Tasarýmý uygulama: " & CStr(ad)
        Set ws = T_Sayfa(CStr(ad))
        If T_Rapor(ws) Then
            AKSORA_TASARIM_SAYFA ws, True
            adim = "Rapor grafiði: " & ws.Name
            AKSORA_RAPOR_GRAFIK_YENILE ws.Name
            AKSORA_RAPOR_ALT_YAZI_YERLESTIR ws.Name
            AKSORA_RAPOR_TABLO_BITISI ws.Name
        End If
        AKSORA_TASARIM_SAYFA ws, True
    Next ad
    ' Tum stok ve rapor hucreleri tek tek karsilastirilir; SAP'a baglanilmaz.
    adim = "Kurulum sonrasý veri karþýlaþtýrmasý"
    For Each k In veri.keys
        a = veri(k): Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        b = ws.Range(Split(CStr(k), "|")(1)).Value2
        For r = 1 To UBound(a, 1)
            For c = 1 To UBound(a, 2)
                If Not T_Ayni(a(r, c), b(r, c)) Then
                    Err.Raise vbObjectError + 9304, , "Veri deðiþikliði saptandý: " & ws.Name & ", hücre " & r & "/" & c
                End If
            Next c
        Next r
    Next k
    adim = "Kurulum sonrasý buton karþýlaþtýrmasý"
    For Each k In bag.keys
        Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        Set s = ws.Shapes(Split(CStr(k), "|")(1))
        If s.OnAction <> bag(k) Then Err.Raise vbObjectError + 9305, , "Buton baðlantýsý deðiþti: " & CStr(k)
        If Not s.Visible Then Err.Raise vbObjectError + 9306, , "Ýþlev butonu gizlendi: " & CStr(k)
    Next k
    adim = "Kurulum sonrasý KPI / filtre karþýlaþtýrmasý"
    For Each k In form.keys
        Set ws = ThisWorkbook.Worksheets(CStr(k)): a = form(k)
        If CStr(ws.Range("C3").Formula) <> CStr(a(0)) Or CStr(ws.Range("C4").Formula) <> CStr(a(1)) Then
            Err.Raise vbObjectError + 9307, , "KPI formülü deðiþti: " & ws.Name
        End If
        If Not T_Ayni(ws.Range("H2").Value2, a(2)) Then Err.Raise vbObjectError + 9308, , "Depo seçimi deðiþti."
        If T_FiltreImza(ws) <> fil(k) Then Err.Raise vbObjectError + 9309, , "Filtre deðiþti: " & ws.Name
    Next k
    adim = "ANA PANEL görünümü / ekran sýðdýrma"
    Set ws = T_Sayfa("ANA PANEL")
    ws.Activate
    AKSORA_V13_GORUNUM ws
    mKurulum = False
    application.EnableEvents = ev: application.ScreenUpdating = sc
    MsgBox "P1 / S2 / R1 tasarýmý kuruldu." & vbCrLf & _
        "Stok ve rapor verileri, KPI formülleri, filtre seçimi ve mevcut makro baðlantýlarý deðiþmedi." & vbCrLf & _
        "Kaydetmeden önce buton, depo filtresi ve ekran görünümünü deneyin." & vbCrLf & _
        "Kurulum öncesi kopya: " & yedek, vbInformation, "AKSORA"
    Exit Sub
Hata:
    eNo = Err.Number: kaynak = Err.Source
    Hata = "Adým: " & adim & vbCrLf & "Hata: " & eNo & " / " & Err.Description & vbCrLf & "Kaynak: " & kaynak
    On Error Resume Next
    mKurulum = False: mCalisiyor = False
    If Not onceAktif Then
        For Each nn In ThisWorkbook.names
            If StrComp(Right$(nn.Name, Len(etiket)), etiket, vbTextCompare) = 0 Then
                nn.Delete
                Exit For
            End If
        Next nn
    End If
    If Not eski Is Nothing Then eski.Activate
    application.EnableEvents = ev: application.ScreenUpdating = sc
    On Error GoTo 0
    MsgBox "Tasarým kurulumu tamamlanamadý: " & Hata & vbCrLf & _
        "Bu denemeyi kaydetmeyin. Kurulum öncesi kopyayý açýn." & vbCrLf & yedek, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_TASARIM_SAYFA(ByVal ws As Worksheet, Optional ByVal yenile As Boolean = False)
    Dim p As Variant, koruma As Boolean, ev As Boolean, sc As Boolean
    Dim no As Long, metin As String
    If mCalisiyor Or Not AKSORA_TASARIM_AKTIF() Then Exit Sub
    If ws Is Nothing Then Exit Sub
    If Not (T_Stok(ws) Or T_Rapor(ws) Or ws.Name = "ANA PANEL") Then Exit Sub
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    mCalisiyor = True
    application.EnableEvents = False: application.ScreenUpdating = False
    T_KorumaAc ws, p, koruma
    If ws.Name = "ANA PANEL" Then
        T_Panel ws
    ElseIf T_Stok(ws) Then
        ' Sayfa gecisinde veri / pencere / suzgec degismediyse tasarim yeniden kurulmaz (hucre yazilari titremiyordu).
        If yenile Or Not AKSORA_STOK_V2_GUNCEL(ws) Then T_StokYap ws, yenile
    Else
        T_RaporYap ws
    End If
Cikis:
    On Error Resume Next
    If koruma Then
        Err.Clear
        T_KorumaKapat ws, p
        If Err.Number <> 0 And no = 0 Then no = Err.Number: metin = Err.Description
    End If
    application.EnableEvents = ev: application.ScreenUpdating = sc
    mCalisiyor = False
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "AKSORA_TASARIM_SAYFA", metin
    Exit Sub
Hata:
    no = Err.Number: metin = ws.Name & ": " & Err.Description
    Resume Cikis
End Sub

Public Sub AKSORA_TASARIM_PENCERE(ByVal ws As Worksheet)
    Dim wn As Window
    If Not AKSORA_TASARIM_AKTIF() Or Not T_Stok(ws) Then Exit Sub
    If Not (ActiveWorkbook Is ThisWorkbook) Or Not (ActiveSheet Is ws) Then Exit Sub
    Set wn = ActiveWindow
    If AKSORA_PENCERE_KUCUK(wn) Then Exit Sub
    On Error Resume Next
    ' SplitRow kullanilir; hucre secimini degistirmez.
    With wn
        If Not .FreezePanes Or .SplitRow <> 6 Or .SplitColumn <> 0 Then
            .FreezePanes = False: .SplitRow = 6: .SplitColumn = 0: .FreezePanes = True
        End If
    End With
End Sub

Private Sub T_Panel(ByVal ws As Worksheet)
    Dim s As Shape, eski As Shape, r As Range, f As String, il As String
    Dim y As Double, w As Double, fs As Single, n As String
    Set r = ws.Range("B7:AB27")
    Set eski = T_Sekil(ws, "AKSORA15_TEK_ARKA_PLAN")
    If eski Is Nothing Then Err.Raise vbObjectError + 9310, , "Panelin mevcut arka planý bulunamadý."
    If eski.AlternativeText <> "AKSORA_P1_SADE_V1" Then
        f = AKSORA_GORSEL("AKSORA_PANEL_SADE_P1.png")
        If Len(Dir$(f)) = 0 Then Err.Raise vbObjectError + 9311, , "Sade panel görseli bulunamadý."
        Set s = ws.Shapes.AddPicture(f, msoFalse, msoTrue, r.Left, r.top, r.Width, r.Height)
        s.Name = AKT_PREFIX & "PANEL_GECICI"
        eski.Delete
        s.Name = "AKSORA15_TEK_ARKA_PLAN"
        s.AlternativeText = "AKSORA_P1_SADE_V1"
    Else
        Set s = eski
    End If
    T_Yerlestir s, r.Left, r.top, r.Width, r.Height
    s.ZOrder msoSendToBack
    ' Bes il icin gomulu, tek parca baslik; etiket veya logo parcasi yok.
    Set r = ws.Range("B2:AB5")
    T_PanelTekBanner ws, r
    T_PanelHizala ws
    For Each s In ws.Shapes
        n = LCase$(s.Name)
        If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
        If Len(s.OnAction) > 0 Then
            If n = "btntumstok" Then
                T_Buton s, RGB(0, 110, 94), vbWhite, 14
            ElseIf n = "btnirsaliye" Then
                T_Buton s, RGB(16, 57, 94), vbWhite, 14
            ElseIf Left$(n, 2) = "go" Or InStr(n, "baglanti") > 0 Or InStr(n, "malzeme") > 0 Then
                T_Buton s, RGB(244, 251, 255), RGB(16, 57, 94), 9
            ElseIf n <> "aksora15_il_degistir" Then
                T_Buton s, RGB(16, 57, 94), vbWhite, 10
            End If
            s.ZOrder msoBringToFront
        End If
        End If
    Next s
End Sub

Private Sub T_PanelParca(ByVal ws As Worksheet, ByVal ad As String, ByVal yol As String, _
    ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
    ByVal solOran As Double, ByVal sagOran As Double)
    Dim s As Shape, w0 As Double, h0 As Double
    Set s = T_Sekil(ws, ad)
    If Not s Is Nothing Then
        If s.AlternativeText <> yol Then s.Delete: Set s = Nothing
    End If
    If s Is Nothing Then
        Set s = ws.Shapes.AddPicture(yol, msoFalse, msoTrue, 0, 0, -1, -1)
        s.Name = ad: s.AlternativeText = yol
        w0 = s.Width: h0 = s.Height
        With s.PictureFormat
            If w0 / h0 < 4 Then
                .CropTop = h0 * 225 / 684
                .CropBottom = h0 * 224 / 684
            End If
            .CropLeft = w0 * solOran
            .CropRight = w0 * sagOran
        End With
    End If
    T_Yerlestir s, x, y, w, h
    s.ZOrder msoBringToFront
End Sub

Private Sub T_FiltreOku(ByVal ws As Worksheet)
    Dim i As Long, n As String, s As Shape
    ' Yalniz ekledigimiz deneme oklarini kaldir. Yerel H2 dogrulamasi korunur.
    For i = ws.Shapes.Count To 1 Step -1
        Set s = ws.Shapes(i): n = s.Name
        If n = AKT_PREFIX & "DEPO_OK_ZEMIN" Or n = AKT_PREFIX & "DEPO_OK_UC" Then
            s.Delete
        ElseIf s.Type = msoFormControl Or s.Type = msoOLEControlObject Then
            If UCase$(Replace(n, " ", "")) = "DROPDOWN1" Then s.Visible = msoFalse
        End If
    Next i
End Sub

Private Sub T_StokYap(ByVal ws As Worksheet, ByVal yenile As Boolean)
    Dim w As Double, x As Double, y As Double, h As Double, son As Long, s As Shape
    Dim k As Long, t As String, degerler As Variant, basliklar As Variant, dugmeler As Variant
    Dim sag As Double, bw As Double, adet As Long, ad As String
    Dim depoListe As String, depoKontrol As Object, di As Long
    ' Veri baslangici 7. satirda kalir. Gizlenen 3-5 satirlardaki kaynaklar korunur.
    ' Tablo pencereye tam oturur (son sutun pencere kenarina kadar uzar).
    ' "Uretim Yeri" basligi filtre okunun altinda kesilmesin.
    If ws.Columns(1).ColumnWidth < 15 Then ws.Columns(1).ColumnWidth = 15
    If ws.Columns(6).ColumnWidth < 19 Then ws.Columns(6).ColumnWidth = 19
    If ws.Columns(8).ColumnWidth > 46 Then ws.Columns(8).ColumnWidth = 44
    T_TamGenislik ws, 12
    ws.Rows(1).RowHeight = 32: ws.Rows(2).RowHeight = 46
    ' 5. satir: akilli arama ve depo cipleri bandi (T_StokV2); 3-4 gizli kaynak satirlari.
    ws.Rows("3:4").Hidden = True: ws.Rows(5).Hidden = False: ws.Rows(5).RowHeight = 40: ws.Rows(6).RowHeight = 25
    ws.Range("A1:L2").Interior.Color = RGB(237, 248, 255)
    ws.Range("A2:L2").Borders.LineStyle = xlNone
    ws.Range("A2:L2").Interior.Color = RGB(235, 243, 249)
    ws.Range("A1:L1").Font.Color = RGB(12, 45, 79)
    ws.Range("C2").NumberFormat = "dd.mm.yyyy hh:mm:ss"
    ws.Range("C3").NumberFormat = "0"
    ws.Range("C4").NumberFormat = "#,##0.00 ""TL"""
    ws.Range("C2:C4").Font.Color = RGB(26, 57, 88)
    son = AKSORA_SON_SATIR(ws, "G")
    If son >= 7 Then AKSORA_V13_MIKTAR_BICIMI ws.Range("I7:I" & son)
    T_StokListeBicim ws, son
    With ws.Range("A6:L6")
        .Interior.Color = RGB(26, 75, 120): .Font.Color = vbWhite
        .Font.Name = "Aptos": .Font.Size = 10: .Font.bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .WrapText = False: .ShrinkToFit = True
    End With
    ' Musteri stok sayfasindaki gibi acik basliklar.
    basliklar = Array("Üretim Yeri", "Depo", "Depo Adý", "Mal Grubu", "Mal Grubu Tanýmý", "Deðerleme Türü", _
        "Malzeme", "Malzeme Tanýmý", "Miktar", "Birim", "Deðer (TL)", "Birim Fiyat (TL)")
    For k = 0 To 11
        If CStr(ws.Cells(6, k + 1).Value2) <> CStr(basliklar(k)) Then ws.Cells(6, k + 1).Value2 = basliklar(k)
    Next k
    w = ws.Range("A1:L1").Width: y = ws.Rows(1).top
    Set s = T_Dik(ws, AKT_PREFIX & "STOK_BASLIK_ZEMIN", 0, y, w, 32, RGB(12, 45, 79))
    Set s = T_Yazi(ws, AKT_PREFIX & "STOK_MARKA", "AKSORA", 12, y + 3, 102, 26, 20, vbWhite, True, msoAlignLeft)
    Set s = T_Yazi(ws, AKT_PREFIX & "STOK_SLOGAN", "Stok ve Verimlilik", 118, y + 5, 135, 22, 10, RGB(198, 240, 97), True, msoAlignLeft)
    t = Replace(ws.Name, "_", " ") & "  |  " & T_Il() & " Ýl Müdürlüðü"
    Set s = T_Yazi(ws, AKT_PREFIX & "STOK_BASLIK", t, 260, y + 5, w - 680, 22, 11, vbWhite, True, msoAlignLeft)
    degerler = Array("C2", "C3", "C4")
    basliklar = Array("Son Güncelleme", "Toplam Stok Satýrý", "Toplam Stok Deðeri")
    h = ws.Rows(2).Height: y = ws.Rows(2).top
    ' Kaynak hucreler ve formule bagli canli degerler korunur.
    ' Kesintisiz zemin, kart aralarinda C2 tarihinin sizmasini engeller.
    Set s = T_Dik(ws, AKT_PREFIX & "STOK_KPI_ALT_ZEMIN", 0, y, w, h, RGB(230, 240, 247))
    ' Numara bloklari bu tasarimda kullanilmaz.
    For k = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(k).Name, Len(AKT_PREFIX & "STOK_KPI_NO")) = AKT_PREFIX & "STOK_KPI_NO" Then ws.Shapes(k).Delete
    Next k
    ' Kartlar tablo genisligine esit yayilir (Stoklar: 3 kart, digerleri: 3 kart + depo karti).
    bw = w / IIf(AKFIX_NORMAL(ws.Name) = "STOKLAR", 3, 4)
    For k = 0 To 2
        x = k * bw
        Set s = T_Dik(ws, AKT_PREFIX & "STOK_KPI_ZEMIN_" & k, x + 2, y + 3, bw - 5, h - 6, RGB(232, 243, 252))
        s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.06
        s.Fill.BackColor.RGB = RGB(249, 252, 255)
        s.Fill.TwoColorGradient msoGradientHorizontal, 1
        s.line.Visible = msoTrue: s.line.ForeColor.RGB = RGB(103, 161, 205): s.line.Weight = 1.2
        s.Shadow.Visible = msoFalse
        Set s = T_Dik(ws, AKT_PREFIX & "STOK_KPI_SIMGE_Z_" & k, x + 9, y + 8, 33, 30, RGB(202, 225, 244))
        s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.12
        T_Ikon ws, CStr(k), x + 14, y + 11, RGB(25, 107, 175)
        Set s = T_Yazi(ws, AKT_PREFIX & "STOK_KPI_ETIKET_" & k, CStr(basliklar(k)), _
            x + 51, y + 5, bw - 60, 15, 8.5, RGB(39, 76, 106), True, msoAlignLeft)
        Set s = T_Yazi(ws, AKT_PREFIX & "STOK_KPI_DEGER_" & k, vbNullString, _
            x + 51, y + 23, bw - 60, 17, 10.5, RGB(18, 49, 80), True, msoAlignLeft)
        s.DrawingObject.Formula = "='" & Replace(ws.Name, "'", "''") & "'!" & CStr(degerler(k))
        s.TextFrame.Characters.Font.Color = RGB(18, 49, 80)
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(18, 49, 80)
        s.TextFrame2.TextRange.Font.bold = msoTrue
        s.TextFrame2.TextRange.Font.Size = 10.5
    Next k
    If AKFIX_NORMAL(ws.Name) <> "STOKLAR" Then
        ' Diger KPI kartlariyla ayni sekil, degrade, baslik ve deger duzeni.
        depoListe = ws.Range("H2").Validation.Formula1
        If Left$(depoListe, 1) = "=" Then depoListe = Mid$(depoListe, 2)
        ws.Range("H2").Validation.InCellDropdown = False
        ws.Range("H2").NumberFormat = ";;;"
        ws.Range("G2").Font.Color = RGB(235, 243, 249)
        bw = w / 4: x = 3 * bw
        For k = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(k).Name, Len(AKT_PREFIX & "DEPO_KART_")) = AKT_PREFIX & "DEPO_KART_" Then ws.Shapes(k).Delete
        Next k
        Set s = T_Dik(ws, AKT_PREFIX & "DEPO_KART_ZEMIN", x + 2, y + 3, bw - 5, h - 6, RGB(232, 243, 252))
        s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.06
        s.Fill.BackColor.RGB = RGB(249, 252, 255)
        s.Fill.TwoColorGradient msoGradientHorizontal, 1
        s.line.Visible = msoTrue: s.line.ForeColor.RGB = RGB(103, 161, 205): s.line.Weight = 1.2
        s.Shadow.Visible = msoFalse
        Set s = T_Dik(ws, AKT_PREFIX & "DEPO_KART_SIMGE_Z", x + 9, y + 8, 33, 30, RGB(202, 225, 244))
        s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.12
        ' Depo simgesi: cati ve uc raf, yerel sekillerle cizilir.
        Set s = T_Dik(ws, AKT_PREFIX & "DEPO_KART_SIMGE_GOVDE", x + 16, y + 19, 19, 15, RGB(25, 107, 175))
        Set s = T_Dik(ws, AKT_PREFIX & "DEPO_KART_SIMGE_CATI", x + 14, y + 12, 23, 9, RGB(25, 107, 175))
        s.AutoShapeType = msoShapeIsoscelesTriangle
        For k = 0 To 2
            Set s = T_Dik(ws, AKT_PREFIX & "DEPO_KART_SIMGE_RAF_" & k, x + 19 + k * 5, y + 25, 3, 6, RGB(232, 243, 252))
        Next k
        Set s = T_Yazi(ws, AKT_PREFIX & "DEPO_KART_BASLIK", "DEPO:", x + 51, y + 5, bw - 60, 15, 8.5, RGB(39, 76, 106), True, msoAlignLeft)
        AKSORA_PENCERE_GERI_AC
        Set depoKontrol = ws.Shapes.AddFormControl(xlDropDown, x + 51, y + 23, bw - 60, 17)
        depoKontrol.Name = AKT_PREFIX & "DEPO_KART_LISTE"
        depoKontrol.ControlFormat.ListFillRange = depoListe
        depoKontrol.ControlFormat.LinkedCell = vbNullString
        depoKontrol.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_DEPO_KART_SEC"
        For di = 1 To depoKontrol.ControlFormat.ListCount
            If CStr(depoKontrol.ControlFormat.List(di)) = CStr(ws.Range("H2").Value2) Then
                depoKontrol.ControlFormat.Value = di
                Exit For
            End If
        Next di
        T_DepoListeYukseklik depoKontrol, ws.Name
        depoKontrol.Placement = xlFreeFloating
        If depoKontrol.ControlFormat.ListCount < 1 Then Err.Raise vbObjectError + 9521, , "Depo listesi bos: " & ws.Name
        If Len(CStr(ws.Range("H2").Value2)) > 0 Then
            di = depoKontrol.ControlFormat.Value
            If di < 1 Then Err.Raise vbObjectError + 9522, , "Secili depo listeyle eslesmedi: " & ws.Name
            If CStr(depoKontrol.ControlFormat.List(di)) <> CStr(ws.Range("H2").Value2) Then _
                Err.Raise vbObjectError + 9523, , "Depo secimi dogrulanamadi: " & ws.Name
        End If
        T_FiltreOku ws
    End If
    Set s = T_Sekil(ws, "AKSORA_STOK_SON_SEFFAF_LOGO")
    If Not s Is Nothing Then s.Visible = msoFalse
    Select Case AKFIX_NORMAL(ws.Name)
        Case "CDP_STOK", "EPP_STOK": dugmeler = Array("SAP_STOK_GUNCELLE_BTN")
        Case "STOKLAR": dugmeler = Array("STOKLAR_GUNCELLE_BTN")
        Case "ILCE_STOK": dugmeler = Array("CDP_ILCE_STOK_BTN", "EPP_ILCE_STOK_BTN")
        Case "YUKLENICI_STOK": dugmeler = Array("YUK_EDAS_GUNCELLE_BTN", "YUK_AKSADA_GUNCELLE_BTN")
    End Select
    sag = w - 6
    Set s = T_Sekil(ws, "btnAnaPanelDon")
    If s Is Nothing Then Err.Raise vbObjectError + 9312, , "ANA PANEL butonu eksik."
    T_Yerlestir s, sag - 88, ws.Rows(1).top + 5, 88, 22
    T_Buton s, RGB(16, 57, 94), vbWhite, 9
    s.TextFrame2.TextRange.Text = "ANA PANEL"
    sag = sag - 94: adet = UBound(dugmeler) + 1
    bw = IIf(adet = 1, 170, 140)
    For k = UBound(dugmeler) To 0 Step -1
        ad = CStr(dugmeler(k)): Set s = T_Sekil(ws, ad)
        If s Is Nothing Then Err.Raise vbObjectError + 9313, , "Güncelleme butonu eksik: " & ad
        T_Yerlestir s, sag - bw, ws.Rows(1).top + 5, bw, 22
        T_Buton s, RGB(26, 83, 134), vbWhite, 8
        ' Tum stok sayfasi dugmeleri ayni yoldan: hizli okuma, ayni sayfaya donus, tek ozet.
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_STOK_SAYFA_GUNCELLE"
        sag = sag - bw - 5
    Next k
    ' Sayim ciktisi dugmesi (guncelleme dugmelerinin solunda).
    Set s = T_Sekil(ws, "btnStokCikti")
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 96, 22): s.Name = "btnStokCikti"
    End If
    T_Yerlestir s, sag - 96, ws.Rows(1).top + 5, 96, 22
    T_Buton s, RGB(15, 118, 110), vbWhite, 8
    s.TextFrame2.TextRange.Text = "ÇIKTI AL"
    s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_CIKTI_AL"
    sag = sag - 96 - 5
    Set s = T_ExcelDugme(ws, sag - 110, ws.Rows(1).top + 5, 110, 22)
    sag = sag - 110 - 5
    AKSORA_STOK_AZ ws
    Set s = T_Sekil(ws, AKT_PREFIX & "STOK_BASLIK")
    If sag > 280 Then s.Width = sag - 270 Else s.Visible = msoFalse
    T_StokV2 ws
    ' Ust satirlar disinda gizli veri satirlari ve filtreler degistirilmez.
End Sub

Private Sub T_RaporYap(ByVal ws As Worksheet)
    Dim p As String, s As Shape, r As Range, ad As Variant, alanlar As Variant
    Dim i As Long, x As Double, y As Double, w As Double, h As Double
    Dim kod As String, son As Long, c As Long
    If AKFIX_NORMAL(ws.Name) = "CDP_RAPOR" Then p = "AKSORA_CDP_V1_" Else p = "AKSORA_RP_"
    T_TamGenislik ws, 20
    ws.Rows("1:2").RowHeight = 19: ws.Rows("3:6").RowHeight = 17
    ws.Rows(7).RowHeight = 8: ws.Rows(8).RowHeight = 30
    Set r = ws.Range("A1:T2")
    Set s = T_Dik(ws, AKT_PREFIX & "RAPOR_UST_ZEMIN", r.Left, r.top, r.Width, r.Height, RGB(12, 45, 79))
    Select Case AKFIX_NORMAL(ws.Name)
        Case "CDP_RAPOR": kod = "CDP STOK RAPORU"
        Case "EPP_RAPOR": kod = "EPP STOK RAPORU"
        Case "RAPORLAR": kod = "GENEL STOK RAPORU"
        Case "ILCE_RAPORLAR": kod = "ÝLÇE STOK RAPORU"
        Case "YUKLENICI_RAPOR": kod = "YÜKLENÝCÝ STOK RAPORU"
    End Select
    Set s = T_Yazi(ws, AKT_PREFIX & "RAPOR_BASLIK", "AKSORA | " & kod, _
        r.Left + 16, r.top + 5, r.Width - 155, r.Height - 10, 20, vbWhite, True, msoAlignLeft)
    Set s = T_Sekil(ws, p & "BANNER"): If Not s Is Nothing Then s.Visible = msoFalse
    Set s = T_Sekil(ws, p & "BASLIK"): If Not s Is Nothing Then s.Visible = msoFalse
    Set s = T_Sekil(ws, "btnAnaPanelDon")
    If s Is Nothing Then Err.Raise vbObjectError + 9314, , "Rapor ANA PANEL butonu eksik."
    T_Yerlestir s, r.Left + r.Width - 108, r.top + 7, 96, r.Height - 14
    T_Buton s, RGB(16, 57, 94), vbWhite, 9
    s.TextFrame2.TextRange.Text = "ANA PANEL"
    alanlar = Array("A3:E6", "F3:J6", "K3:Q6")
    For i = 0 To 2
        ad = alanlar(i): Set r = ws.Range(CStr(ad))
        x = r.Left + 3: y = r.top + 3: w = r.Width - 6: h = r.Height - 6
        If i = 2 Then w = ws.Range("T6").Left + ws.Range("T6").Width - x - 3
        Set s = T_Sekil(ws, p & "KART_" & Replace(CStr(ad), ":", "_"))
        If s Is Nothing Then Err.Raise vbObjectError + 9315, , "Mevcut rapor KPI kartý eksik."
        T_Yerlestir s, x, y, w, h
        s.Fill.ForeColor.RGB = RGB(242, 249, 255)
        s.line.ForeColor.RGB = RGB(200, 225, 245): s.line.Weight = 0.8
        Set s = T_Sekil(ws, p & "IKON_" & Replace(CStr(ad), ":", "_"))
        If s Is Nothing Then Set s = T_Sekil(ws, p & "NO_" & Replace(CStr(ad), ":", "_"))
        T_Yerlestir s, x + 8, y + 8, 40, h - 16
        Set s = T_Sekil(ws, p & "ETIKET_" & Replace(CStr(ad), ":", "_"))
        T_Yerlestir s, x + 61, y + 6, w - 69, 19
        s.TextFrame2.TextRange.Font.Size = 10
        Set s = T_Sekil(ws, p & "DEGER_" & Replace(CStr(ad), ":", "_"))
        T_Yerlestir s, x + 61, y + 29, w - 69, h - 32
        s.TextFrame2.TextRange.Font.Size = 13
    Next i
    son = AKSORA_SON_SATIR(ws, "A")
    For i = 9 To son
        If AKFIX_NORMAL(CStr(ws.Cells(i, 1).Value2)) = "TOPLAM" Then son = i: Exit For
    Next i
    If son >= 9 Then
        ws.Rows("9:" & son).RowHeight = 22
        c = IIf(AKFIX_NORMAL(ws.Name) = "ILCE_RAPORLAR" Or AKFIX_NORMAL(ws.Name) = "YUKLENICI_RAPOR", 5, 4)
        With ws.Range(ws.Cells(8, 1), ws.Cells(son, c))
            .Font.Name = "Aptos": .Font.Size = 10: .VerticalAlignment = xlCenter
        End With
    End If
    T_RaporGrafikSinirla ws
    T_RaporLogo ws
    ' Musteri rapor duzeni: tablo basliklari, kartlar tablo ve grafik hizasinda, sag kenara kadar.
    For i = 1 To 5
        Select Case Trim$(CStr(ws.Cells(8, i).Value2))
            Case "Depo yeri": ws.Cells(8, i).Value2 = "Depo"
            Case "Depo yeri tanýmý": ws.Cells(8, i).Value2 = "Depo Adý"
        End Select
    Next i
    AKSORA_RAPOR_HIZALA ws, ws.Range("A1:T1").Width
End Sub

' Son sutun, pencere genisligi tam dolacak kadar genisletilir; zoom tam sayiya ayarlanir.
Private Sub T_TamGenislik(ByVal ws As Worksheet, ByVal sonKol As Long)
    Dim wn As Window, kol As Range, ad As String, taban As Double, w As Double, z As Double, ek As Double, t As String
    On Error GoTo Cikis
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    If Not (ActiveSheet Is ws) Then Exit Sub
    Set wn = ActiveWindow
    If AKSORA_PENCERE_KUCUK(wn) Then Exit Sub
    Set kol = ws.Columns(sonKol)
    ad = "_AKS_TABAN_" & ws.CodeName
    On Error Resume Next
    t = ThisWorkbook.names(ad).RefersTo
    On Error GoTo Cikis
    If Len(t) > 1 Then
        taban = Val(Mid$(t, 2))
    Else
        taban = kol.ColumnWidth
        ThisWorkbook.names.Add Name:=ad, RefersTo:="=" & Trim$(Str$(taban)), Visible:=False
    End If
    If taban <= 0 Then Exit Sub
    If kol.ColumnWidth <> taban Then kol.ColumnWidth = taban
    w = ws.Range(ws.Cells(1, 1), ws.Cells(1, sonKol)).Width
    If w <= 0 Then Exit Sub
    z = Fix((wn.UsableWidth - 1) / w * 100)
    If z < 10 Then z = 10
    If z > 400 Then z = 400
    If wn.Zoom <> z Then wn.Zoom = z
    ek = wn.UsableWidth * 100 / z - w - 1
    If ek > 0.5 And kol.Width > 0 Then
        If kol.ColumnWidth * (kol.Width + ek) / kol.Width < 255 Then kol.ColumnWidth = kol.ColumnWidth * (kol.Width + ek) / kol.Width
    End If
Cikis:
End Sub

Public Sub AKSORA_TASARIM_RAPOR_LOGO(ByVal ws As Worksheet)
    Dim p As Variant, koruma As Boolean, no As Long, metin As String
    On Error GoTo Hata
    T_KorumaAc ws, p, koruma
    T_RaporLogo ws
Cikis:
    On Error Resume Next
    If koruma Then
        Err.Clear
        T_KorumaKapat ws, p
        If Err.Number <> 0 And no = 0 Then no = Err.Number: metin = Err.Description
    End If
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "AKSORA_TASARIM_RAPOR_LOGO", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description: Resume Cikis
End Sub

Private Sub T_RaporLogo(ByVal ws As Worksheet)
    Dim s As Shape, z As Shape, x As Double, y As Double, ad As String
    If AKFIX_NORMAL(ws.Name) = "CDP_RAPOR" Then ad = "AKSORA_CDP_V1_FILIGRAN" Else ad = "AKSORA_RP_FILIGRAN"
    Set s = T_Sekil(ws, ad)
    If s Is Nothing Then Exit Sub
    Set z = T_Sekil(ws, "AKSORA_RP_HALKA_ZEMIN")
    If z Is Nothing Then y = ws.Range("T25").top Else y = z.top + z.Height + 6
    x = ws.Range("T1").Left + ws.Range("T1").Width
    With s
        On Error Resume Next
        .LockAspectRatio = msoFalse
        .ScaleHeight 1, msoTrue: .ScaleWidth 1, msoTrue
        On Error GoTo 0
        .LockAspectRatio = msoTrue: .Width = 58
        If .Height > 58 Then .Height = 58
        .Left = x - .Width - 4: .top = y
        .Placement = xlFreeFloating: .Locked = True: .Visible = msoTrue
        .ZOrder msoBringToFront
    End With
End Sub

Private Function T_Dik(ByVal ws As Worksheet, ByVal ad As String, ByVal x As Double, _
    ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal renk As Long) As Shape
    Dim s As Shape
    Set s = T_Sekil(ws, ad)
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRectangle, x, y, w, h): s.Name = ad
    End If
    T_Yerlestir s, x, y, w, h
    s.Fill.Visible = msoTrue: s.Fill.Solid: s.Fill.ForeColor.RGB = renk
    s.Fill.Transparency = 0: s.line.Visible = msoFalse
    s.ZOrder msoBringToFront
    Set T_Dik = s
End Function

Private Function T_Yazi(ByVal ws As Worksheet, ByVal ad As String, ByVal metin As String, _
    ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
    ByVal fs As Single, ByVal renk As Long, ByVal kalin As Boolean, ByVal hiz As Long) As Shape
    Dim s As Shape
    Set s = T_Sekil(ws, ad)
    If s Is Nothing Then
        Set s = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h): s.Name = ad
    End If
    T_Yerlestir s, x, y, w, h
    s.Fill.Visible = msoFalse: s.line.Visible = msoFalse
    With s.TextFrame2
        .AutoSize = msoAutoSizeNone: .WordWrap = msoFalse
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        If Len(metin) > 0 Then .TextRange.Text = metin
        .TextRange.Font.Name = "Aptos": .TextRange.Font.Size = fs
        .TextRange.Font.bold = IIf(kalin, msoTrue, msoFalse)
        .TextRange.Font.Fill.ForeColor.RGB = renk
        .TextRange.ParagraphFormat.Alignment = hiz
    End With
    s.ZOrder msoBringToFront
    Set T_Yazi = s
End Function

Private Sub T_Yerlestir(ByVal s As Shape, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    If s Is Nothing Then Err.Raise vbObjectError + 9316, , "Tasarým için gereken þekil bulunamadý."
    If w < 1 Or h < 1 Then Err.Raise vbObjectError + 9317, , "Tasarým alaný yetersiz."
    With s
        .LockAspectRatio = msoFalse: .Left = x: .top = y: .Width = w: .Height = h
        .Placement = xlFreeFloating: .Locked = True: .Visible = msoTrue
    End With
End Sub

Private Sub T_Buton(ByVal s As Shape, ByVal dolgu As Long, ByVal yazi As Long, ByVal fs As Single)
    ' OnAction baglantisi asla yazilmaz veya degistirilmez.
    With s
        .Fill.Visible = msoTrue: .Fill.Solid: .Fill.ForeColor.RGB = dolgu
        .Fill.Transparency = 0: .line.Visible = msoTrue
        .line.ForeColor.RGB = RGB(116, 192, 226): .line.Weight = 1
        .Shadow.Visible = msoFalse
        With .TextFrame2
            .MarginLeft = 3: .MarginRight = 3: .MarginTop = 0: .MarginBottom = 0
            .AutoSize = msoAutoSizeNone: .WordWrap = msoTrue
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.Font.Name = "Aptos": .TextRange.Font.Size = fs
            .TextRange.Font.bold = msoTrue: .TextRange.Font.Fill.ForeColor.RGB = yazi
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With
        .Placement = xlFreeFloating: .Visible = msoTrue: .Locked = True
        .ZOrder msoBringToFront
    End With
End Sub

Private Sub T_Ikon(ByVal ws As Worksheet, ByVal kod As String, ByVal x As Double, ByVal y As Double, ByVal renk As Long)
    Dim s As Shape, i As Long, j As Long, ad As String
    ' Excel'in yerel sekilleri; emoji ve sembol yazi tipi kullanilmaz.
    If kod = "0" Then
        Set s = T_Dik(ws, AKT_PREFIX & "IKON_TAKVIM", x, y, 23, 23, renk)
        Set s = T_Dik(ws, AKT_PREFIX & "IKON_TAKVIM_IC", x + 3, y + 7, 17, 13, vbWhite)
        For i = 0 To 2
            For j = 0 To 1
                Set s = T_Dik(ws, AKT_PREFIX & "IKON_TAKVIM_" & i & j, x + 5 + i * 5, y + 10 + j * 5, 3, 3, renk)
            Next j
        Next i
    ElseIf kod = "1" Then
        For i = 0 To 2
            Set s = T_Dik(ws, AKT_PREFIX & "IKON_SATIR_N_" & i, x, y + 3 + i * 7, 4, 4, renk)
            Set s = T_Dik(ws, AKT_PREFIX & "IKON_SATIR_C_" & i, x + 7, y + 3 + i * 7, 17, 4, renk)
        Next i
    Else
        For i = 0 To 2
            ad = AKT_PREFIX & "IKON_PARA_" & i: Set s = T_Sekil(ws, ad)
            If s Is Nothing Then Set s = ws.Shapes.AddShape(msoShapeOval, x, y, 23, 10): s.Name = ad
            T_Yerlestir s, x, y + 11 - i * 5, 23, 10
            s.Fill.ForeColor.RGB = renk: s.line.ForeColor.RGB = vbWhite: s.line.Weight = 0.8
            s.ZOrder msoBringToFront
        Next i
    End If
End Sub

' Alt sayfa dugmeleri (11 adet) B25:T26 boyunca esit dagitilir.
Private Sub T_AltSiraHizala(ByVal ws As Worksheet)
    Dim s As Shape, r As Range, ad As Variant, i As Long, bw As Double
    Set r = ws.Range("B25:T26")
    bw = (r.Width - 10 * 8) / 11
    i = 0
    For Each ad In Array("goStok", "goRapor", "goCDP", "goEPP", "goIlce", "goYuk", "goStokKarsilastir", "goAtilStok", "goSatinalma", "goTransfer", "goSapKontrol")
        Set s = T_Sekil(ws, CStr(ad))
        If Not s Is Nothing Then T_Yerlestir s, r.Left + i * (bw + 8), r.top + 1, bw, r.Height - 2
        i = i + 1
    Next ad
End Sub

' IRSALIYE hizli dugmesi: TUM STOKLARI GUNCELLE ile MALZEME ARAMA arasinda (L15:O18), ayni boyda sabit.
Private Sub T_IrsaliyeSabit(ByVal ws As Worksheet)
    Dim s As Shape, r As Range
    Set s = T_Sekil(ws, "goIrsaliye")
    If Not s Is Nothing Then s.Delete
    Set s = T_Sekil(ws, "btnIrsaliye")
    If s Is Nothing Then
        Set s = T_Sekil(ws, "btnCDP")
        If s Is Nothing Then Exit Sub
        Set s = s.Duplicate
        s.Name = "btnIrsaliye"
    End If
    s.TextFrame2.TextRange.Text = "ÝRSALÝYE"
    s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_IRSALIYE_AC"
    s.AlternativeText = IRS_SABIT_IMZA
    T_Buton s, RGB(16, 57, 94), vbWhite, 14
    Set r = ws.Range("L15:O18")
    T_Yerlestir s, r.Left, r.top + 1, r.Width, r.Height - 2
    Set s = T_Sekil(ws, "btnTumStok")
    If Not s Is Nothing Then
        Set r = ws.Range("G15:J18")
        T_Yerlestir s, r.Left, r.top + 1, r.Width, r.Height - 2
    End If
End Sub

' Acilista bir kez: mevcut dosyadaki ANA PANEL'e IRSALIYE sabit dugmesi kurulur (kuruluysa hemen cikar).
Public Sub AKSORA_IRS_DUGME_SABITLE()
    Dim ws As Worksheet, s As Shape, cizim As Boolean, icerik As Boolean, acildi As Boolean
    On Error GoTo Son
    Set ws = ThisWorkbook.Worksheets("ANA PANEL")
    Set s = T_Sekil(ws, "btnIrsaliye")
    If Not s Is Nothing Then
        If s.AlternativeText = IRS_SABIT_IMZA And T_Sekil(ws, "goIrsaliye") Is Nothing Then Exit Sub
    End If
    ' Koruma makroya acik degilse (UserInterfaceOnly yoksa) gecici acilir, ayni bicimde geri konur.
    cizim = ws.ProtectDrawingObjects: icerik = ws.ProtectContents
    If (cizim Or icerik) And Not ws.ProtectionMode Then ws.Unprotect Password:="": acildi = True
    T_IrsaliyeSabit ws
    T_AltSiraHizala ws
Son:
    On Error Resume Next
    If acildi Then ws.Protect Password:="", DrawingObjects:=cizim, Contents:=icerik, UserInterfaceOnly:=True
End Sub

Private Function T_Sekil(ByVal ws As Worksheet, ByVal ad As String) As Shape
    On Error Resume Next
    Set T_Sekil = ws.Shapes(ad)
    On Error GoTo 0
End Function

Private Function T_Sayfa(ByVal ad As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If AKFIX_NORMAL(ws.Name) = AKFIX_NORMAL(ad) Then Set T_Sayfa = ws: Exit Function
    Next ws
End Function

Private Function T_Stok(ByVal ws As Worksheet) As Boolean
    Select Case AKFIX_NORMAL(ws.Name)
        Case "CDP_STOK", "EPP_STOK", "STOKLAR", "ILCE_STOK", "YUKLENICI_STOK": T_Stok = True
    End Select
End Function

Private Function T_Rapor(ByVal ws As Worksheet) As Boolean
    Select Case AKFIX_NORMAL(ws.Name)
        Case "CDP_RAPOR", "EPP_RAPOR", "RAPORLAR", "ILCE_RAPORLAR", "YUKLENICI_RAPOR": T_Rapor = True
    End Select
End Function

Private Function T_Il() As String
    Select Case AKSORA_CANLI_STOK_IL()
        Case "ARTVIN": T_Il = "Artvin"
        Case "RIZE": T_Il = "Rize"
        Case "TRABZON": T_Il = "Trabzon"
        Case "GUMUSHANE": T_Il = "Gümüþhane"
        Case "GIRESUN": T_Il = "Giresun"
    End Select
End Function

Private Sub T_KorumaAc(ByVal ws As Worksheet, ByRef p As Variant, ByRef var As Boolean)
    With ws.Protection
        p = Array(ws.ProtectDrawingObjects, ws.ProtectContents, ws.ProtectScenarios, ws.EnableSelection, _
            .AllowFormattingCells, .AllowFormattingColumns, .AllowFormattingRows, _
            .AllowInsertingColumns, .AllowInsertingRows, .AllowInsertingHyperlinks, _
            .AllowDeletingColumns, .AllowDeletingRows, .AllowSorting, .AllowFiltering, .AllowUsingPivotTables)
    End With
    var = p(0) Or p(1) Or p(2)
    If var Then ws.Unprotect Password:=""
End Sub

Private Sub T_KorumaKapat(ByVal ws As Worksheet, ByVal p As Variant)
    ws.Protect Password:="", DrawingObjects:=p(0), Contents:=p(1), Scenarios:=p(2), _
        UserInterfaceOnly:=True, AllowFormattingCells:=p(4), AllowFormattingColumns:=p(5), _
        AllowFormattingRows:=p(6), AllowInsertingColumns:=p(7), AllowInsertingRows:=p(8), _
        AllowInsertingHyperlinks:=p(9), AllowDeletingColumns:=p(10), AllowDeletingRows:=p(11), _
        AllowSorting:=p(12), AllowFiltering:=p(13), AllowUsingPivotTables:=p(14)
    ws.EnableSelection = p(3)
End Sub

Private Function T_Ayni(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then
        If IsError(a) And IsError(b) Then T_Ayni = (CStr(a) = CStr(b))
    ElseIf IsEmpty(a) Or IsEmpty(b) Then
        T_Ayni = IsEmpty(a) And IsEmpty(b)
    Else
        If VarType(a) = VarType(b) Then T_Ayni = (a = b)
    End If
End Function

Private Function T_FiltreImza(ByVal ws As Worksheet) As String
    Dim f As Filter, i As Long, v As Variant, k As Variant, t As String
    If Not ws.AutoFilterMode Then T_FiltreImza = "YOK": Exit Function
    t = ws.AutoFilter.Range.Address
    For i = 1 To ws.AutoFilter.Filters.Count
        Set f = ws.AutoFilter.Filters(i)
        If f.On Then
            t = t & "|" & i & ":" & f.Operator
            v = Empty
            On Error Resume Next
            v = f.Criteria1
            On Error GoTo 0
            If IsArray(v) Then
                For Each k In v: t = t & ";" & CStr(k): Next k
            Else
                t = t & ";" & CStr(v)
            End If
            v = Empty
            On Error Resume Next
            v = f.Criteria2
            On Error GoTo 0
            If IsArray(v) Then
                For Each k In v: t = t & ";" & CStr(k): Next k
            ElseIf Not IsEmpty(v) Then
                t = t & ";" & CStr(v)
            End If
        End If
    Next i
    T_FiltreImza = t
End Function



Private Sub T_PanelTekBanner(ByVal ws As Worksheet, ByVal r As Range)
    Dim s As Shape, n As String, f As String, ad As String, il As String, h0 As Double
    il = AKSORA_CANLI_STOK_IL()
    ad = AKT_PREFIX & "PANEL_TEK_" & il & "_20261007"
    For Each s In ws.Shapes
        n = s.Name
        If Left$(n, Len(AKT_PREFIX & "PANEL_")) = AKT_PREFIX & "PANEL_" Then s.Visible = msoFalse
        If Left$(n, 17) = "AKSORA_IL_BANNER_" Then s.Visible = msoFalse
    Next s
    Set s = T_Sekil(ws, ad)
    If s Is Nothing Then
        Set s = AKSORA_MALZEME_BANT_EKLE(ws, il, r.Left, r.top)
        s.Name = ad
    End If
    T_Yerlestir s, r.Left, r.top, r.Width, r.Height
    s.Visible = msoTrue: s.OnAction = "": s.ZOrder msoBringToFront
End Sub

Private Sub T_PanelHizala(ByVal ws As Worksheet)
    Dim s As Shape, r As Range, ad As Variant, i As Long, x As Double, bw As Double
    Dim buton As Variant, alan As Variant
    buton = Array("btnBaglantiKontrol", "btnTumStok", "btnMalzemeAraPanel", "btnCDP", "btnEPP", "btnIlce", "btnYuk", "AKSORA15_IL_DEGISTIR")
    alan = Array("B15:E18", "G15:J18", "Q15:T18", "B20:E21", "G20:J21", "L20:O21", "Q20:T21", "W6:AB6")
    For i = 0 To UBound(buton)
        Set s = T_Sekil(ws, CStr(buton(i)))
        If Not s Is Nothing Then
            Set r = ws.Range(CStr(alan(i)))
            T_Yerlestir s, r.Left, r.top + 1, r.Width, r.Height - 2
        End If
    Next i
    ' ATIL STOK dugmesi: stok karsilastir dugmesinin kopyasi (yoksa bir kez olusturulur).
    Set s = T_Sekil(ws, "goAtilStok")
    If s Is Nothing Then
        Set s = T_Sekil(ws, "goStokKarsilastir")
        If Not s Is Nothing Then
            Set s = s.Duplicate
            s.Name = "goAtilStok"
        End If
    End If
    If Not s Is Nothing Then
        s.TextFrame2.TextRange.Text = "ATIL STOK"
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_ATIL_AC"
    End If
    ' SATINALMA KONTROL dugmesi: ayni yolla (yoksa bir kez olusturulur).
    Set s = T_Sekil(ws, "goSatinalma")
    If s Is Nothing Then
        Set s = T_Sekil(ws, "goStokKarsilastir")
        If Not s Is Nothing Then
            Set s = s.Duplicate
            s.Name = "goSatinalma"
        End If
    End If
    If Not s Is Nothing Then
        s.TextFrame2.TextRange.Text = "SATIN ALMA"
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_SATINALMA_AC"
    End If
    ' KRITIK STOK artik SATIN ALMA sayfasinda: eski dugme kaldirilir.
    Set s = T_Sekil(ws, "goKritikStok")
    If Not s Is Nothing Then s.Delete
    ' TRANSFER LISTESI dugmesi: ayni yolla (yoksa bir kez olusturulur).
    Set s = T_Sekil(ws, "goTransfer")
    If s Is Nothing Then
        Set s = T_Sekil(ws, "goStokKarsilastir")
        If Not s Is Nothing Then
            Set s = s.Duplicate
            s.Name = "goTransfer"
        End If
    End If
    If Not s Is Nothing Then
        s.TextFrame2.TextRange.Text = "TRANSFER LÝSTESÝ"
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_TRANSFER_AC"
    End If
    ' IHTIYAC BUL artik yalniz Sebeke biriminde: Malzeme panelindeki eski dugme kaldirilir.
    Set s = T_Sekil(ws, "goIhtiyac")
    If Not s Is Nothing Then s.Delete
    ' IRSALIYE artik alt sayfa sirasinda degil, ana islem satirinda sabit buyuk dugme.
    T_IrsaliyeSabit ws
    ' SAP KONTROL dugmesi (yoldaki stok, rezervasyon, malzeme verisi).
    Set s = T_Sekil(ws, "goSapKontrol")
    If s Is Nothing Then
        Set s = T_Sekil(ws, "goStokKarsilastir")
        If Not s Is Nothing Then
            Set s = s.Duplicate
            s.Name = "goSapKontrol"
        End If
    End If
    If Not s Is Nothing Then
        s.TextFrame2.TextRange.Text = "SAP KONTROL"
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_SAPK_AC"
    End If
    T_AltSiraHizala ws
    For Each ad In Array("AKSORA15_UST_ZEMIN", "AKSORA15_ALT_ZEMIN", "AKSORA15_TARIH_ZEMIN")
        Set s = T_Sekil(ws, CStr(ad))
        If Not s Is Nothing Then
            Select Case CStr(ad)
                Case "AKSORA15_UST_ZEMIN": Set r = ws.Range("B2:AB5")
                Case "AKSORA15_ALT_ZEMIN": Set r = ws.Range("B28:AB29")
                Case Else: Set r = ws.Range("B30:AB30")
            End Select
            T_Yerlestir s, r.Left, r.top, r.Width, r.Height
        End If
    Next ad
    Set s = T_Sekil(ws, "AKSORA15_IL_DEGISTIR")
    If Not s Is Nothing Then
        Set r = ws.Range("B6:AB6")
        AKSORA_IL_DEGISTIR_STIL s, r.Left, r.top, r.Width, r.Height
    End If
End Sub

Public Sub AKSORA_KAPAK_GENISLIK_UYUM(ByVal ws As Worksheet, ByVal wn As Window)
    Dim s As Shape, r As Range, ad As Variant, genislik As Double, taban As Double
    Dim gap As Double, bw As Double, i As Long, x As Double, y As Double
    If ws.Name <> "KAPAK" Then Exit Sub
    If Not (ActiveSheet Is ws) Then Exit Sub
    Set r = ws.Range("A1:AE39")
    taban = r.Width
    genislik = wn.VisibleRange.Width - wn.VisibleRange.Columns(wn.VisibleRange.Columns.Count).Width - 6
    If genislik < taban Then genislik = taban
    Set s = T_Sekil(ws, "AKSORA_KAPAK_YENI_V6")
    If Not s Is Nothing Then
        T_Yerlestir s, 0, 0, genislik, ws.Rows(23).top
        s.ZOrder msoSendToBack
    End If
    Set s = T_Sekil(ws, "AKSORA_V4_PANEL")
    If Not s Is Nothing Then
        T_Yerlestir s, 0, ws.Rows(23).top, genislik, ws.Range("A23:AE38").Height
        s.ZOrder msoSendToBack
    End If
    ' Tum alt ogeler panelin icinde belirlenen tek yerlesime baglidir.
    y = ws.Rows(23).top + 12
    Set s = T_Sekil(ws, "AKSORA_V4_TITLE")
    If Not s Is Nothing Then T_Yerlestir s, 8, y, genislik - 16, 28
    y = y + 34
    Set s = T_Sekil(ws, "AKSORA_V4_INFO")
    If Not s Is Nothing Then T_Yerlestir s, 8, y, genislik - 16, 20
    y = y + 34
    gap = genislik * 0.015: bw = (genislik * 0.88 - gap * 4) / 5
    x = genislik * 0.06
    For i = 1 To 5
        Set s = T_Sekil(ws, "AKSORA_V4_IL_" & i)
        If Not s Is Nothing Then T_Yerlestir s, x + (i - 1) * (bw + gap), y, bw, 42
    Next i
    y = y + 54
    Set s = T_Sekil(ws, "AKSORA_V4_STATUS")
    If Not s Is Nothing Then T_Yerlestir s, 8, y, genislik - 16, 22
    y = y + 26
    Set s = T_Sekil(ws, "AKSORA_V8_TARIH")
    If Not s Is Nothing Then T_Yerlestir s, 8, y, genislik - 16, 20
    y = y + 30
    Set s = T_Sekil(ws, "AKSORA_V4_ENTER")
    If Not s Is Nothing Then T_Yerlestir s, genislik * 0.32, y, genislik * 0.36, 36
    y = y + 44
    Set s = T_Sekil(ws, "AKSORA_V4_CREDIT")
    If Not s Is Nothing Then T_Yerlestir s, 8, y, genislik - 16, 20

End Sub

Public Function AKSORA_GORSEL_PAKET_UYGULA() As String
    Dim ws As Worksheet, ad As Variant, s As Shape, k As Variant
    Dim veri As Object, bag As Object, form As Object, fil As Object
    Dim son As Long, a As Variant, b As Variant, i As Long, j As Long, il As String
    Dim ev As Boolean, sc As Boolean, hataNo As Long, metin As String, asama As String
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    If ThisWorkbook.ReadOnly Then Err.Raise vbObjectError + 9450, , "Dosya salt okunur."
    If Not AKSORA_TASARIM_AKTIF() Then Err.Raise vbObjectError + 9451, , "Bu paket güncel P1/S2/R1 dosyasý içindir."
    il = AKSORA_CANLI_STOK_IL()
    application.EnableEvents = False: application.ScreenUpdating = False
    Set veri = CreateObject("Scripting.Dictionary")
    Set bag = CreateObject("Scripting.Dictionary")
    Set form = CreateObject("Scripting.Dictionary")
    Set fil = CreateObject("Scripting.Dictionary")
    asama = "Veri ve baðlantý ön kontrolü"
    For Each ws In ThisWorkbook.Worksheets
        If T_Stok(ws) Or T_Rapor(ws) Then
            If T_Stok(ws) Then
                son = AKSORA_SON_SATIR(ws, "G")
                If son < 7 Then son = 7
                veri(ws.Name & "|A7:L" & son) = ws.Range("A7:L" & son).Value2
                form(ws.Name) = Array(ws.Range("C3").Formula, ws.Range("C4").Formula, ws.Range("H2").Value2)
                fil(ws.Name) = T_FiltreImza(ws)
            Else
                son = AKSORA_SON_SATIR(ws, "A")
                If son < 8 Then son = 8
                veri(ws.Name & "|A8:E" & son) = ws.Range("A8:E" & son).Value2
            End If
        ElseIf Left$(ws.Name, 8) = "_AKLIVE_" And Left$(ws.Name, Len("_AKLIVE_" & il & "_")) <> "_AKLIVE_" & il & "_" Then
            son = AKSORA_SON_SATIR(ws, "G")
            If son < 7 Then son = 7
            veri(ws.Name & "|A1:L" & son) = ws.Range("A1:L" & son).Value2
        End If
        If T_Stok(ws) Or T_Rapor(ws) Or ws.Name = "ANA PANEL" Or ws.Name = "KAPAK" Then
            For Each s In ws.Shapes
                If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
                    If s.Name <> "AKT1_DEPO_OK_ZEMIN" And s.Name <> "AKT1_DEPO_OK_UC" And _
                        Left$(s.Name, Len(AKT_PREFIX & "DEPO_KART_")) <> AKT_PREFIX & "DEPO_KART_" Then
                        If Len(s.OnAction) > 0 Then bag(ws.Name & "|" & s.Name) = s.OnAction
                    End If
                End If
            Next s
        End If
    Next ws
    asama = "Görsel düzenleme"
    For Each ad In Array("ANA PANEL", "CDP_STOK", "EPP_STOK", "STOKLAR", "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK")
        AKSORA_TASARIM_SAYFA ThisWorkbook.Worksheets(CStr(ad)), True
    Next ad
    asama = "Aktif ilin arþiv bilgisini tam stok üzerinden eþitleme"
    AKSORA_CANLI_ARSIV_BILGISINI_ONAR
    asama = "Veri ve baðlantý son kontrolü"
    For Each k In veri.keys
        a = veri(k): Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        b = ws.Range(Split(CStr(k), "|")(1)).Value2
        For i = 1 To UBound(a, 1)
            For j = 1 To UBound(a, 2)
                If Not T_Ayni(a(i, j), b(i, j)) Then Err.Raise vbObjectError + 9452, , "Veri deðiþti: " & CStr(k)
            Next j
        Next i
    Next k
    For Each k In form.keys
        Set ws = ThisWorkbook.Worksheets(CStr(k)): a = form(k)
        If CStr(ws.Range("C3").Formula) <> CStr(a(0)) Or CStr(ws.Range("C4").Formula) <> CStr(a(1)) Then _
            Err.Raise vbObjectError + 9453, , "KPI formülü deðiþti: " & ws.Name
        If Not T_Ayni(ws.Range("H2").Value2, a(2)) Then Err.Raise vbObjectError + 9454, , "Depo seçimi deðiþti."
        If T_FiltreImza(ws) <> fil(k) Then Err.Raise vbObjectError + 9455, , "Filtre deðiþti: " & ws.Name
    Next k
    For Each k In bag.keys
        Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        Set s = T_Sekil(ws, Split(CStr(k), "|")(1))
        If s Is Nothing Then Err.Raise vbObjectError + 9456, , "Buton eksildi: " & CStr(k)
        If s.OnAction <> CStr(bag(k)) Then Err.Raise vbObjectError + 9457, , "Makro baðlantýsý deðiþti: " & CStr(k)
    Next k
    If AKSORA_CANLI_STOK_IL() <> il Then Err.Raise vbObjectError + 9458, , "Canlý stok ili deðiþti."
    asama = "Kapak görünümü"
    ThisWorkbook.Worksheets("KAPAK").Activate
    AKSORA_V8_KAPAK_GORUNUM
    application.EnableEvents = ev: application.ScreenUpdating = sc
    AKSORA_GORSEL_PAKET_UYGULA = "AKSORA_OK"
    Exit Function
Hata:
    hataNo = Err.Number: metin = asama & ": " & Err.Description
    application.EnableEvents = ev: application.ScreenUpdating = sc
    Err.Raise hataNo, "AKSORA_GORSEL_PAKET_UYGULA", metin
End Function

Private Sub T_RaporGrafikSinirla(ByVal ws As Worksheet)
    Dim z As Shape, s As Shape, merkez As Shape, co As ChartObject
    Dim eskiX As Double, eskiW As Double, yeniX As Double, yeniW As Double, oran As Double
    Dim cx As Double, cy As Double, pw As Double, ph As Double, ad As String
    ad = AKFIX_NORMAL(ws.Name)
    If ad <> "ILCE_RAPORLAR" And ad <> "YUKLENICI_RAPOR" Then Exit Sub
    Set z = T_Sekil(ws, "AKSORA_RP_HALKA_ZEMIN")
    If z Is Nothing Then Exit Sub
    eskiX = z.Left: eskiW = z.Width
    If eskiW <= 0 Then Exit Sub
    yeniX = ws.Range("G8").Left
    If yeniX < ws.Range("E8").MergeArea.Left + ws.Range("E8").MergeArea.Width + 12 Then _
        yeniX = ws.Range("E8").MergeArea.Left + ws.Range("E8").MergeArea.Width + 12
    yeniW = ws.Range("T8").Left + ws.Range("T8").Width - 6 - yeniX
    If yeniW < 200 Then Err.Raise vbObjectError + 9500, , "Grafik için yeterli boþ alan yok: " & ws.Name
    If Abs(eskiX - yeniX) < 0.1 And Abs(eskiW - yeniW) < 0.1 Then Exit Sub
    oran = yeniW / eskiW
    For Each s In ws.Shapes
        If Left$(s.Name, Len("AKSORA_RP_HALKA_")) = "AKSORA_RP_HALKA_" Then
            s.LockAspectRatio = msoFalse
            s.Left = yeniX + (s.Left - eskiX) * oran
            s.Width = s.Width * oran
            s.Placement = xlFreeFloating
        End If
    Next s
    Set merkez = T_Sekil(ws, "AKSORA_RP_HALKA_MERKEZ")
    If Not merkez Is Nothing Then
        For Each co In ws.ChartObjects
            If co.Name = "AKSORA_RP_HALKA_GRAFIK" Then
                co.Chart.Refresh
                pw = co.Chart.PlotArea.InsideWidth: ph = co.Chart.PlotArea.InsideHeight
                cx = co.Left + co.Chart.PlotArea.InsideLeft + pw / 2
                cy = co.top + co.Chart.PlotArea.InsideTop + ph / 2
                pw = application.Min(pw, ph) * 0.72 * 0.9
                If pw > 0 Then T_Yerlestir merkez, cx - pw / 2, cy - 20, pw, 40
                merkez.ZOrder msoBringToFront
                Exit For
            End If
        Next co
    End If
End Sub

Public Sub AKSORA_GORSEL_SON_DUZELT()
    Dim sonuc As String
    On Error GoTo Hata
    sonuc = AKSORA_GORSEL_SON_UYGULA()
    If sonuc <> "AKSORA_OK" Then Err.Raise vbObjectError + 9501, , "Uygulama doðrulanamadý."
    MsgBox "Kapak, stok kutularý ve iki rapor grafiði düzenlendi." & vbCrLf & _
        "Veriler, filtreler, KPI formülleri ve buton baðlantýlarý doðrulandý." & vbCrLf & _
        "Görünümleri kontrol edip kaydedin.", vbInformation, "AKSORA"
    Exit Sub
Hata:
    MsgBox "Düzeltme tamamlanamadý: " & Err.Description & vbCrLf & _
        "Bu denemeyi kaydetmeden kapatýn.", vbExclamation, "AKSORA"
End Sub

Public Function AKSORA_GORSEL_SON_UYGULA() As String
    Dim kendiGecisKilidi As Boolean
    Dim ws As Worksheet, ad As Variant, s As Shape, k As Variant
    Dim veri As Object, bag As Object, form As Object, fil As Object
    Dim son As Long, a As Variant, b As Variant, i As Long, j As Long, il As String
    Dim ev As Boolean, sc As Boolean, hataNo As Long, metin As String, asama As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Then _
        Err.Raise vbObjectError + 9502, , "Devam eden iþlem bittikten sonra deneyin."
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    If ThisWorkbook.ReadOnly Then Err.Raise vbObjectError + 9450, , "Dosya salt okunur."
    If Not AKSORA_TASARIM_AKTIF() Then Err.Raise vbObjectError + 9451, , "Bu paket güncel P1/S2/R1 dosyasý içindir."
    il = AKSORA_CANLI_STOK_IL()
    AKSORA_V13_GECIS = True: kendiGecisKilidi = True
    application.EnableEvents = False: application.ScreenUpdating = False
    Set veri = CreateObject("Scripting.Dictionary")
    Set bag = CreateObject("Scripting.Dictionary")
    Set form = CreateObject("Scripting.Dictionary")
    Set fil = CreateObject("Scripting.Dictionary")
    asama = "Veri ve baðlantý ön kontrolü"
    For Each ws In ThisWorkbook.Worksheets
        If T_Stok(ws) Or T_Rapor(ws) Then
            If T_Stok(ws) Then
                son = AKSORA_SON_SATIR(ws, "G")
                If son < 7 Then son = 7
                veri(ws.Name & "|A7:L" & son) = ws.Range("A7:L" & son).Value2
                form(ws.Name) = Array(ws.Range("C3").Formula, ws.Range("C4").Formula, ws.Range("H2").Value2)
                fil(ws.Name) = T_FiltreImza(ws)
            Else
                son = AKSORA_SON_SATIR(ws, "A")
                If son < 8 Then son = 8
                veri(ws.Name & "|A8:E" & son) = ws.Range("A8:E" & son).Value2
            End If
        ElseIf Left$(ws.Name, 8) = "_AKLIVE_" And Left$(ws.Name, Len("_AKLIVE_" & il & "_")) <> "_AKLIVE_" & il & "_" Then
            son = AKSORA_SON_SATIR(ws, "G")
            If son < 7 Then son = 7
            veri(ws.Name & "|A1:L" & son) = ws.Range("A1:L" & son).Value2
        End If
        If T_Stok(ws) Or T_Rapor(ws) Or ws.Name = "ANA PANEL" Or ws.Name = "KAPAK" Then
            For Each s In ws.Shapes
                If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
                    If s.Name <> "AKT1_DEPO_OK_ZEMIN" And s.Name <> "AKT1_DEPO_OK_UC" And _
                        Left$(s.Name, Len(AKT_PREFIX & "DEPO_KART_")) <> AKT_PREFIX & "DEPO_KART_" Then
                        If Len(s.OnAction) > 0 Then bag(ws.Name & "|" & s.Name) = s.OnAction
                    End If
                End If
            Next s
        End If
    Next ws
    asama = "Görsel düzenleme"
    For Each ad In Array("ANA PANEL", "CDP_STOK", "EPP_STOK", "STOKLAR", "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK")
        AKSORA_TASARIM_SAYFA ThisWorkbook.Worksheets(CStr(ad))
    Next ad
    asama = "Ýlçe ve yüklenici grafik yerleþimi"
    For Each ad In Array("ÝLÇE_RAPORLAR", "YÜKLENÝCÝ_RAPOR")
        AKSORA_RAPOR_GRAFIK_YENILE CStr(ad)
        AKSORA_TASARIM_SAYFA ThisWorkbook.Worksheets(CStr(ad))
    Next ad
    asama = "Veri ve baðlantý son kontrolü"
    For Each k In veri.keys
        a = veri(k): Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        b = ws.Range(Split(CStr(k), "|")(1)).Value2
        For i = 1 To UBound(a, 1)
            For j = 1 To UBound(a, 2)
                If Not T_Ayni(a(i, j), b(i, j)) Then Err.Raise vbObjectError + 9452, , "Veri deðiþti: " & CStr(k)
            Next j
        Next i
    Next k
    For Each k In form.keys
        Set ws = ThisWorkbook.Worksheets(CStr(k)): a = form(k)
        If CStr(ws.Range("C3").Formula) <> CStr(a(0)) Or CStr(ws.Range("C4").Formula) <> CStr(a(1)) Then _
            Err.Raise vbObjectError + 9453, , "KPI formülü deðiþti: " & ws.Name
        If Not T_Ayni(ws.Range("H2").Value2, a(2)) Then Err.Raise vbObjectError + 9454, , "Depo seçimi deðiþti."
        If T_FiltreImza(ws) <> fil(k) Then Err.Raise vbObjectError + 9455, , "Filtre deðiþti: " & ws.Name
    Next k
    For Each k In bag.keys
        Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        Set s = T_Sekil(ws, Split(CStr(k), "|")(1))
        If s Is Nothing Then Err.Raise vbObjectError + 9456, , "Buton eksildi: " & CStr(k)
        If s.OnAction <> CStr(bag(k)) Then Err.Raise vbObjectError + 9457, , "Makro baðlantýsý deðiþti: " & CStr(k)
    Next k
    If AKSORA_CANLI_STOK_IL() <> il Then Err.Raise vbObjectError + 9458, , "Canlý stok ili deðiþti."
    asama = "Kapak görünümü"
    ThisWorkbook.Worksheets("KAPAK").Activate
    AKSORA_V8_KAPAK_GORUNUM
    application.EnableEvents = ev: application.ScreenUpdating = sc
    AKSORA_V13_GECIS = False
    AKSORA_GORSEL_SON_UYGULA = "AKSORA_OK"
    Exit Function
Hata:
    hataNo = Err.Number: metin = asama & ": " & Err.Description
    application.EnableEvents = ev: application.ScreenUpdating = sc
    If kendiGecisKilidi Then AKSORA_V13_GECIS = False
    Err.Raise hataNo, "AKSORA_GORSEL_SON_UYGULA", metin
End Function

Public Function AKSORA_DORT_KART_UYGULA() As String
    Dim kendiGecisKilidi As Boolean
    Dim ws As Worksheet, ad As Variant, s As Shape, k As Variant
    Dim veri As Object, bag As Object, form As Object, fil As Object
    Dim son As Long, a As Variant, b As Variant, i As Long, j As Long, il As String
    Dim ev As Boolean, sc As Boolean, hataNo As Long, metin As String, asama As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Then _
        Err.Raise vbObjectError + 9502, , "Devam eden iþlem bittikten sonra deneyin."
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    If ThisWorkbook.ReadOnly Then Err.Raise vbObjectError + 9450, , "Dosya salt okunur."
    If Not AKSORA_TASARIM_AKTIF() Then Err.Raise vbObjectError + 9451, , "Bu paket güncel P1/S2/R1 dosyasý içindir."
    il = AKSORA_CANLI_STOK_IL()
    AKSORA_V13_GECIS = True: kendiGecisKilidi = True
    application.EnableEvents = False: application.ScreenUpdating = False
    Set veri = CreateObject("Scripting.Dictionary")
    Set bag = CreateObject("Scripting.Dictionary")
    Set form = CreateObject("Scripting.Dictionary")
    Set fil = CreateObject("Scripting.Dictionary")
    asama = "Veri ve baðlantý ön kontrolü"
    For Each ws In ThisWorkbook.Worksheets
        If T_Stok(ws) Or T_Rapor(ws) Then
            If T_Stok(ws) Then
                son = AKSORA_SON_SATIR(ws, "G")
                If son < 7 Then son = 7
                veri(ws.Name & "|A7:L" & son) = ws.Range("A7:L" & son).Value2
                form(ws.Name) = Array(ws.Range("C3").Formula, ws.Range("C4").Formula, ws.Range("H2").Value2)
                fil(ws.Name) = T_FiltreImza(ws)
            Else
                son = AKSORA_SON_SATIR(ws, "A")
                If son < 8 Then son = 8
                veri(ws.Name & "|A8:E" & son) = ws.Range("A8:E" & son).Value2
            End If
        ElseIf Left$(ws.Name, 8) = "_AKLIVE_" And Left$(ws.Name, Len("_AKLIVE_" & il & "_")) <> "_AKLIVE_" & il & "_" Then
            son = AKSORA_SON_SATIR(ws, "G")
            If son < 7 Then son = 7
            veri(ws.Name & "|A1:L" & son) = ws.Range("A1:L" & son).Value2
        End If
        If T_Stok(ws) Or T_Rapor(ws) Or ws.Name = "ANA PANEL" Or ws.Name = "KAPAK" Then
            For Each s In ws.Shapes
                If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
                    If s.Name <> "AKT1_DEPO_OK_ZEMIN" And s.Name <> "AKT1_DEPO_OK_UC" And _
                        Left$(s.Name, Len(AKT_PREFIX & "DEPO_KART_")) <> AKT_PREFIX & "DEPO_KART_" Then
                        If Len(s.OnAction) > 0 Then bag(ws.Name & "|" & s.Name) = s.OnAction
                    End If
                End If
            Next s
        End If
    Next ws
    asama = "Görsel düzenleme"
    For Each ad In Array("ANA PANEL", "CDP_STOK", "EPP_STOK", "STOKLAR", "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK")
        AKSORA_TASARIM_SAYFA ThisWorkbook.Worksheets(CStr(ad))
    Next ad
    asama = "Veri ve baðlantý son kontrolü"
    For Each k In veri.keys
        a = veri(k): Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        b = ws.Range(Split(CStr(k), "|")(1)).Value2
        For i = 1 To UBound(a, 1)
            For j = 1 To UBound(a, 2)
                If Not T_Ayni(a(i, j), b(i, j)) Then Err.Raise vbObjectError + 9452, , "Veri deðiþti: " & CStr(k)
            Next j
        Next i
    Next k
    For Each k In form.keys
        Set ws = ThisWorkbook.Worksheets(CStr(k)): a = form(k)
        If CStr(ws.Range("C3").Formula) <> CStr(a(0)) Or CStr(ws.Range("C4").Formula) <> CStr(a(1)) Then _
            Err.Raise vbObjectError + 9453, , "KPI formülü deðiþti: " & ws.Name
        If Not T_Ayni(ws.Range("H2").Value2, a(2)) Then Err.Raise vbObjectError + 9454, , "Depo seçimi deðiþti."
        If T_FiltreImza(ws) <> fil(k) Then Err.Raise vbObjectError + 9455, , "Filtre deðiþti: " & ws.Name
    Next k
    For Each k In bag.keys
        Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        Set s = T_Sekil(ws, Split(CStr(k), "|")(1))
        If s Is Nothing Then Err.Raise vbObjectError + 9456, , "Buton eksildi: " & CStr(k)
        If s.OnAction <> CStr(bag(k)) Then Err.Raise vbObjectError + 9457, , "Makro baðlantýsý deðiþti: " & CStr(k)
    Next k
    If AKSORA_CANLI_STOK_IL() <> il Then Err.Raise vbObjectError + 9458, , "Canlý stok ili deðiþti."
    asama = "Kapak görünümü"
    ThisWorkbook.Worksheets("KAPAK").Activate
    AKSORA_V8_KAPAK_GORUNUM
    application.EnableEvents = ev: application.ScreenUpdating = sc
    AKSORA_V13_GECIS = False
    AKSORA_DORT_KART_UYGULA = "AKSORA_OK"
    Exit Function
Hata:
    hataNo = Err.Number: metin = asama & ": " & Err.Description
    application.EnableEvents = ev: application.ScreenUpdating = sc
    If kendiGecisKilidi Then AKSORA_V13_GECIS = False
    Err.Raise hataNo, "AKSORA_DORT_KART_UYGULA", metin
End Function
Public Sub AKSORA_DORT_KART_DUZELT()
    Dim sonuc As String
    On Error GoTo Hata
    sonuc = AKSORA_DORT_KART_UYGULA()
    If sonuc <> "AKSORA_OK" Then Err.Raise vbObjectError + 9510, , "Doðrulama sonucu alýnamadý."
    MsgBox "Stok kartlarý ve miktar biçimleri düzenlendi." & vbCrLf & _
        "Stok deðerleri, KPI formülleri, filtreler ve buton baðlantýlarý doðrulandý." & vbCrLf & _
        "Görünümü kontrol edip kaydedin.", vbInformation, "AKSORA"
    Exit Sub
Hata:
    MsgBox "Düzeltme tamamlanamadý: " & Err.Description & vbCrLf & _
        "Bu denemeyi kaydetmeden kapatýn.", vbExclamation, "AKSORA"
End Sub

Public Function AKSORA_STOK_TEMA_UYGULA() As String
    Dim kendiGecisKilidi As Boolean
    Dim ws As Worksheet, ad As Variant, s As Shape, k As Variant
    Dim veri As Object, bag As Object, form As Object, fil As Object
    Dim son As Long, a As Variant, b As Variant, i As Long, j As Long, il As String
    Dim ev As Boolean, sc As Boolean, hataNo As Long, metin As String, asama As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Then _
        Err.Raise vbObjectError + 9502, , "Devam eden iþlem bittikten sonra deneyin."
    ev = application.EnableEvents: sc = application.ScreenUpdating
    On Error GoTo Hata
    If ThisWorkbook.ReadOnly Then Err.Raise vbObjectError + 9450, , "Dosya salt okunur."
    If Not AKSORA_TASARIM_AKTIF() Then Err.Raise vbObjectError + 9451, , "Bu paket güncel P1/S2/R1 dosyasý içindir."
    il = AKSORA_CANLI_STOK_IL()
    AKSORA_V13_GECIS = True: kendiGecisKilidi = True
    application.EnableEvents = False: application.ScreenUpdating = False
    Set veri = CreateObject("Scripting.Dictionary")
    Set bag = CreateObject("Scripting.Dictionary")
    Set form = CreateObject("Scripting.Dictionary")
    Set fil = CreateObject("Scripting.Dictionary")
    asama = "Veri ve baðlantý ön kontrolü"
    For Each ws In ThisWorkbook.Worksheets
        If T_Stok(ws) Or T_Rapor(ws) Then
            If T_Stok(ws) Then
                son = AKSORA_SON_SATIR(ws, "G")
                If son < 7 Then son = 7
                veri(ws.Name & "|A7:L" & son) = ws.Range("A7:L" & son).Value2
                form(ws.Name) = Array(ws.Range("C3").Formula, ws.Range("C4").Formula, ws.Range("H2").Value2)
                fil(ws.Name) = T_FiltreImza(ws)
            Else
                son = AKSORA_SON_SATIR(ws, "A")
                If son < 8 Then son = 8
                veri(ws.Name & "|A8:E" & son) = ws.Range("A8:E" & son).Value2
            End If
        ElseIf Left$(ws.Name, 8) = "_AKLIVE_" And Left$(ws.Name, Len("_AKLIVE_" & il & "_")) <> "_AKLIVE_" & il & "_" Then
            son = AKSORA_SON_SATIR(ws, "G")
            If son < 7 Then son = 7
            veri(ws.Name & "|A1:L" & son) = ws.Range("A1:L" & son).Value2
        End If
        If T_Stok(ws) Or T_Rapor(ws) Or ws.Name = "ANA PANEL" Or ws.Name = "KAPAK" Then
            For Each s In ws.Shapes
                If s.Type <> msoChart And s.Type <> msoFormControl And s.Type <> msoOLEControlObject Then
                    If s.Name <> "AKT1_DEPO_OK_ZEMIN" And s.Name <> "AKT1_DEPO_OK_UC" And _
                        Left$(s.Name, Len(AKT_PREFIX & "DEPO_KART_")) <> AKT_PREFIX & "DEPO_KART_" Then
                        If Len(s.OnAction) > 0 Then bag(ws.Name & "|" & s.Name) = s.OnAction
                    End If
                End If
            Next s
        End If
    Next ws
    asama = "Görsel düzenleme"
    For Each ad In Array("ANA PANEL", "CDP_STOK", "EPP_STOK", "STOKLAR", "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK")
        AKSORA_TASARIM_SAYFA ThisWorkbook.Worksheets(CStr(ad))
    Next ad
    asama = "Veri ve baðlantý son kontrolü"
    For Each k In veri.keys
        a = veri(k): Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        b = ws.Range(Split(CStr(k), "|")(1)).Value2
        For i = 1 To UBound(a, 1)
            For j = 1 To UBound(a, 2)
                If Not T_Ayni(a(i, j), b(i, j)) Then Err.Raise vbObjectError + 9452, , "Veri deðiþti: " & CStr(k)
            Next j
        Next i
    Next k
    For Each k In form.keys
        Set ws = ThisWorkbook.Worksheets(CStr(k)): a = form(k)
        If CStr(ws.Range("C3").Formula) <> CStr(a(0)) Or CStr(ws.Range("C4").Formula) <> CStr(a(1)) Then _
            Err.Raise vbObjectError + 9453, , "KPI formülü deðiþti: " & ws.Name
        If Not T_Ayni(ws.Range("H2").Value2, a(2)) Then Err.Raise vbObjectError + 9454, , "Depo seçimi deðiþti."
        If T_FiltreImza(ws) <> fil(k) Then Err.Raise vbObjectError + 9455, , "Filtre deðiþti: " & ws.Name
    Next k
    For Each k In bag.keys
        Set ws = ThisWorkbook.Worksheets(Split(CStr(k), "|")(0))
        Set s = T_Sekil(ws, Split(CStr(k), "|")(1))
        If s Is Nothing Then Err.Raise vbObjectError + 9456, , "Buton eksildi: " & CStr(k)
        If s.OnAction <> CStr(bag(k)) Then Err.Raise vbObjectError + 9457, , "Makro baðlantýsý deðiþti: " & CStr(k)
    Next k
    If AKSORA_CANLI_STOK_IL() <> il Then Err.Raise vbObjectError + 9458, , "Canlý stok ili deðiþti."
    asama = "Kapak görünümü"
    ThisWorkbook.Worksheets("KAPAK").Activate
    AKSORA_V8_KAPAK_GORUNUM
    application.EnableEvents = ev: application.ScreenUpdating = sc
    AKSORA_V13_GECIS = False
    AKSORA_STOK_TEMA_UYGULA = "AKSORA_OK"
    Exit Function
Hata:
    hataNo = Err.Number: metin = asama & ": " & Err.Description
    application.EnableEvents = ev: application.ScreenUpdating = sc
    If kendiGecisKilidi Then AKSORA_V13_GECIS = False
    Err.Raise hataNo, "AKSORA_STOK_TEMA_UYGULA", metin
End Function
Public Sub AKSORA_STOK_TEMA_DUZELT()
    Dim sonuc As String
    On Error GoTo Hata
    sonuc = AKSORA_STOK_TEMA_UYGULA()
    If sonuc <> "AKSORA_OK" Then Err.Raise vbObjectError + 9520, , "Doðrulama sonucu alýnamadý."
    MsgBox "Stok KPI tasarýmý ve depo seçimi düzenlendi." & vbCrLf & _
        "Veriler, KPI formülleri, filtreler ve buton baðlantýlarý doðrulandý." & vbCrLf & _
        "Görünümü kontrol edip kaydedin.", vbInformation, "AKSORA"
    Exit Sub
Hata:
    MsgBox "Tasarým uygulanamadý: " & Err.Description & vbCrLf & _
        "Bu denemeyi kaydetmeden kapatýn.", vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_DEPO_KART_SEC()
    Dim ws As Worksheet, secim As Object, ev As Boolean
    Dim no As Long, metin As String
    ev = application.EnableEvents
    On Error GoTo Hata
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Sub
    Set ws = ActiveSheet
    If Not ws.parent Is ThisWorkbook Then Exit Sub
    Set secim = ws.Shapes(CStr(application.Caller)).ControlFormat
    If secim.Value < 1 Then Exit Sub
    application.EnableEvents = False
    ws.Range("H2").Value2 = CStr(secim.List(secim.Value))
    AKFIX_STOK_SECIM ws
    ws.Range("G1").Select
Cikis:
    On Error Resume Next
    application.EnableEvents = ev
    If no <> 0 Then MsgBox "Depo filtresi: " & metin, vbExclamation, "AKSORA"
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    Resume Cikis
End Sub

' ===================== STOK SAYFASI V2 =====================
' Kart satiri (2. satir) gizlenir; son guncelleme ve guncellik isigi ust banda alinir. 5. satirda yazdikca suzen akilli
' arama kutusu ve depo cipleri (TUMU: toplam satir ve deger). Degerleme rozetleri (F) ve deger cubuklari (K).
' Her tasarim uygulamasinda (sayfa acilisi, guncelleme) yeniden kurulur; filtreler korunur.
Private Sub T_StokV2(ByVal ws As Worksheet)
    AKSORA_STOK_V2 ws
End Sub

' Stok sayfasi mi (Malzeme 5 sayfa + Musteri / Yatirim / Ilce stok sayfalari)?
Public Function AKSORA_STOK_V2_SAYFA(ByVal ws As Worksheet) As Boolean
    Dim ad As String
    ad = AKFIX_NORMAL(ws.Name)
    If Left$(ad, 1) = "_" Or ad = "ATIL_STOK" Then Exit Function
    AKSORA_STOK_V2_SAYFA = (Right$(ad, 5) = "_STOK" Or ad = "STOKLAR")
End Function

' Sutun haritasi: Malzeme sayfalari A:L (kod G, tanim H, degerleme F); diger birimler A:N (kod E, tanim F, degerleme I).
Private Sub T_V2Kol(ByVal ws As Worksheet, ByRef kod As Long, ByRef tanim As Long, ByRef deg As Long, ByRef sonKol As Long, ByRef tumKol As Long)
    Dim c As Long
    If T_Stok(ws) Then
        kod = 7: tanim = 8: deg = 6: sonKol = 12: tumKol = 12
    Else
        kod = 5: tanim = 6: deg = 9: tumKol = 14: sonKol = 10
        For c = 14 To 10 Step -1
            If Not ws.Columns(c).Hidden Then sonKol = c: Exit For
        Next c
    End If
End Sub

' Ust banttaki baslik yazisi tarih alanina tasarsa yazi kuculur (ust uste binmez).
Private Sub T_V2BaslikSigdir(ByVal ws As Worksheet, ByVal sinir As Double)
    Dim s As Shape, t As String, alt As Double, k As Long, n As Long, bos As Double
    On Error Resume Next
    alt = ws.Rows(1).top + ws.Rows(1).Height - 2
    For Each s In ws.Shapes
        t = vbNullString: t = s.OnAction: Err.Clear
        If s.Visible = msoTrue And s.top < alt And Len(t) = 0 And s.Left > 150 And s.Left < sinir - 40 And s.Left + s.Width > sinir - 4 _
            And Left$(s.Name, Len(AKT_PREFIX & "STOK_UST")) <> AKT_PREFIX & "STOK_UST" Then
            If s.HasTextFrame Then
                If Len(s.TextFrame2.TextRange.Text) > 0 Then
                    s.TextFrame2.WordWrap = msoFalse
                    s.TextFrame2.AutoSize = msoAutoSizeNone
                    s.Width = sinir - 6 - s.Left
                    bos = s.Width - s.TextFrame2.MarginLeft - s.TextFrame2.MarginRight - 2
                    n = 0
                    Do While s.TextFrame2.TextRange.BoundWidth > bos And n < 16
                        For k = 1 To s.TextFrame2.TextRange.Runs.Count
                            With s.TextFrame2.TextRange.Runs(k).Font
                                If .Size > 7.5 Then .Size = .Size - 0.5
                            End With
                        Next k
                        n = n + 1
                    Loop
                End If
            End If
        End If
        Err.Clear
    Next s
End Sub

Public Function AKSORA_STOK_V2_GUNCEL(ByVal ws As Worksheet) As Boolean
    Dim kod As Long, tanim As Long, deg As Long, sonKol As Long, tumKol As Long, son As Long, w As Double
    On Error GoTo Yok
    If Not AKSORA_STOK_V2_SAYFA(ws) Then Exit Function
    T_V2Kol ws, kod, tanim, deg, sonKol, tumKol
    son = AKSORA_SON_SATIR(ws, kod)
    If son < 7 Then son = 7
    w = ws.Range(ws.Cells(1, 1), ws.Cells(1, sonKol)).Width
    AKSORA_STOK_V2_GUNCEL = T_V2Ayni(ws, T_V2Imza(ws, son, sonKol, w))
Yok:
End Function

Private Function T_V2Imza(ByVal ws As Worksheet, ByVal son As Long, ByVal sonKol As Long, ByVal w As Double) As String
    Dim t As String, s As Shape, top As Double
    On Error Resume Next
    t = son & "|" & sonKol & "|" & CLng(w) & "|" & CStr(ws.Range("C2").Value2)
    t = t & "|W=" & CLng(ThisWorkbook.Windows(1).UsableWidth) & "x" & CLng(ThisWorkbook.Windows(1).UsableHeight)
    top = application.WorksheetFunction.Sum(ws.Range(ws.Cells(7, 11), ws.Cells(son, 11)))
    t = t & "|" & Format$(top, "0.00")
    If ws.AutoFilterMode Then
        If ws.AutoFilter.Filters(3).On Then t = t & "|F3=" & CStr(ws.AutoFilter.Filters(3).Criteria1)
    End If
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_KUTU")
    If Not s Is Nothing Then t = t & "|Q=" & s.AlternativeText
    T_V2Imza = t
End Function

' Bant ekranda ve yerinde mi (baska bir duzen yordami satirlari / sekilleri degistirdiyse yeniden kurulur).
Private Function T_V2Ayni(ByVal ws As Worksheet, ByVal imza As String) As Boolean
    Dim s As Shape
    On Error GoTo Yok
    If mV2Imza Is Nothing Then Exit Function
    If Not mV2Imza.Exists(ws.Name) Then Exit Function
    If CStr(mV2Imza(ws.Name)) <> imza Then Exit Function
    If Not ws.Rows(2).Hidden Or ws.Rows(5).Hidden Then Exit Function
    Set s = ws.Shapes(AKT_PREFIX & "ARA_KUTU")
    If s.Visible <> msoTrue Then Exit Function
    If Abs(s.top - (ws.Rows(5).top + 3)) > 1.5 Then Exit Function
    Set s = ws.Shapes(AKT_PREFIX & "ARA_ZEMIN")
    If Abs(s.Height - ws.Rows(5).Height) > 1.5 Then Exit Function
    T_V2Ayni = True
Yok:
End Function

Public Sub AKSORA_STOK_V2(ByVal ws As Worksheet)
    Dim son As Long, w As Double, s As Shape, yas As Double, fc As Object, i As Long, rr As Range, p As Variant, koruma As Boolean
    Dim metin As String, renk As Long, zemin As Long, y2 As Double, h2 As Double, solX As Double, t As String, gor As Boolean
    Dim kod As Long, tanim As Long, deg As Long, sonKol As Long, tumKol As Long, ev As Boolean, sc As Boolean, imza As String
    If Not AKSORA_STOK_V2_SAYFA(ws) Then Exit Sub
    AKSORA_ARA_KART_KAPAT
    ev = application.EnableEvents: sc = application.ScreenUpdating
    application.EnableEvents = False: application.ScreenUpdating = False
    On Error Resume Next
    T_V2Kol ws, kod, tanim, deg, sonKol, tumKol
    son = AKSORA_SON_SATIR(ws, kod)
    If son < 7 Then son = 7
    w = ws.Range(ws.Cells(1, 1), ws.Cells(1, sonKol)).Width
    ' Veri, suzgec, arama ve yerlesim degismediyse bant yeniden kurulmaz (sayfa gecisinde titreme olmuyor).
    imza = T_V2Imza(ws, son, sonKol, w)
    If T_V2Ayni(ws, imza) Then
        application.EnableEvents = ev: application.ScreenUpdating = sc
        On Error GoTo 0
        Exit Sub
    End If
    T_KorumaAc ws, p, koruma
    ' 1) Kart satiri: ustundeki sekiller ve satir gizlenir (C2:C4, H2 kaynaklari yerinde kalir).
    y2 = ws.Rows(2).top: h2 = ws.Rows(2).Height
    If Not ws.Rows(2).Hidden Then
        For Each s In ws.Shapes
            Err.Clear
            If s.top >= y2 - 1 And s.top < y2 + h2 - 1 Then
                If Err.Number = 0 Then s.Visible = msoFalse
            End If
        Next s
    End If
    For Each s In ws.Shapes
        t = s.Name
        If Left$(t, Len(AKT_PREFIX & "STOK_KPI")) = AKT_PREFIX & "STOK_KPI" Or Left$(t, Len(AKT_PREFIX & "DEPO_KART")) = AKT_PREFIX & "DEPO_KART" _
            Or Left$(t, Len(AKT_PREFIX & "IKON_")) = AKT_PREFIX & "IKON_" Or Left$(t, Len(AKT_PREFIX & "STOK_LED")) = AKT_PREFIX & "STOK_LED" Then s.Visible = msoFalse
    Next s
    ws.Range("H2").Validation.InCellDropdown = False
    Err.Clear
    ws.Rows("2:4").Hidden = True
    ws.Rows(5).Hidden = False
    ' 2) Son guncelleme + isik ust bantta, butonlarin solunda
    Err.Clear
    yas = -1
    If IsDate(ws.Range("C2").Value) Then yas = CDbl(Date) - Int(CDbl(CDate(ws.Range("C2").Value)))
    If yas < 0 Then
        renk = RGB(148, 163, 184): zemin = RGB(71, 85, 105): metin = "VER" & ChrW(304) & " YOK"
    ElseIf yas < 1 Then
        renk = RGB(34, 197, 94): zemin = RGB(21, 128, 61): metin = "G" & ChrW(220) & "NCEL"
    ElseIf yas < 2 Then
        renk = RGB(245, 158, 11): zemin = RGB(180, 83, 9): metin = "1 G" & ChrW(220) & "N " & ChrW(214) & "NCE"
    Else
        renk = RGB(239, 68, 68): zemin = RGB(153, 27, 27): metin = CLng(yas) & " G" & ChrW(220) & "N " & ChrW(214) & "NCE"
    End If
    solX = w
    For Each s In ws.Shapes
        gor = False: t = vbNullString
        gor = (s.Visible = msoTrue And s.top < ws.Rows(1).top + ws.Rows(1).Height - 2 And s.Left > w * 0.4)
        t = s.OnAction
        If gor And Len(t) > 0 And s.Left < solX Then solX = s.Left
        Err.Clear
    Next s
    If IsDate(ws.Range("C2").Value) Then t = "Son g" & ChrW(252) & "ncelleme" & vbLf & Format$(CDate(ws.Range("C2").Value), "dd.mm.yyyy hh:nn") Else t = "Son g" & ChrW(252) & "ncelleme" & vbLf & "-"
    y2 = ws.Rows(1).top + ws.Rows(1).Height / 2
    Set s = T_Yazi(ws, AKT_PREFIX & "STOK_UST_TARIH", t, solX - 222, y2 - 15, 118, 30, 8.5, RGB(207, 227, 243), True, msoAlignRight)
    s.TextFrame2.MarginTop = 0: s.TextFrame2.MarginBottom = 0: s.TextFrame2.VerticalAnchor = msoAnchorMiddle
    s.TextFrame2.TextRange.Paragraphs(1).Font.Size = 7.5: s.TextFrame2.TextRange.Paragraphs(1).Font.bold = msoFalse
    Set s = Nothing
    Set s = T_Sekil(ws, AKT_PREFIX & "STOK_UST_LED")
    If s Is Nothing Then Set s = ws.Shapes.AddShape(msoShapeOval, 0, 0, 10, 10): s.Name = AKT_PREFIX & "STOK_UST_LED"
    T_Yerlestir s, solX - 98, y2 - 5, 10, 10
    s.Fill.Visible = msoTrue: s.Fill.Solid: s.Fill.ForeColor.RGB = renk
    s.line.Visible = msoTrue: s.line.ForeColor.RGB = zemin: s.line.Weight = 1.5
    s.ZOrder msoBringToFront
    Set s = T_Yazi(ws, AKT_PREFIX & "STOK_UST_LED_YAZI", metin, solX - 84, y2 - 11, 78, 22, 8.5, renk, True, msoAlignLeft)
    Set s = Nothing
    T_V2BaslikSigdir ws, solX - 226
    ' 3) Degerleme rozetleri ve deger cubuklari (eski V2 kurallari silinip yeniden eklenir)
    Err.Clear
    Set rr = ws.Range(ws.Cells(7, deg), ws.Cells(son, deg))
    For i = ws.Range(ws.Cells(7, deg), ws.Cells(application.Max(son, 2000), deg)).FormatConditions.Count To 1 Step -1
        Set fc = ws.Range(ws.Cells(7, deg), ws.Cells(application.Max(son, 2000), deg)).FormatConditions(i)
        If fc.Type = xlTextString Then fc.Delete
    Next i
    T_Rozet rr, "YENI", RGB(220, 252, 231), RGB(22, 101, 52)
    T_Rozet rr, "CIKMA", RGB(226, 232, 240), RGB(71, 85, 105)
    T_Rozet rr, "HURDA", RGB(254, 226, 226), RGB(153, 27, 27)
    Err.Clear
    If Not ws.Columns(11).Hidden Then
        Set rr = ws.Range("K7:K" & son)
        For i = ws.Range("K7:K" & application.Max(son, 2000)).FormatConditions.Count To 1 Step -1
            Set fc = ws.Range("K7:K" & application.Max(son, 2000)).FormatConditions(i)
            If fc.Type = xlDatabar Then fc.Delete
        Next i
        If Len(CStr(ws.Cells(7, kod).Value2)) > 0 Then
            Set fc = rr.FormatConditions.AddDatabar
            fc.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
            fc.MaxPoint.Modify newtype:=xlConditionValueAutomaticMax
            fc.BarColor.Color = RGB(94, 196, 180)
            fc.BarFillType = xlDataBarFillGradient
            fc.BarBorder.Type = xlDataBarBorderNone
            fc.ShowValue = True
        End If
    End If
    ' Musteri / yatirim / ilce: depo sutunu bos satirlar (eski kayit) tablonun basinda bos gorunmesin.
    Err.Clear
    If Not T_Stok(ws) And son > 7 Then
        If application.WorksheetFunction.CountBlank(ws.Range(ws.Cells(7, 3), ws.Cells(son, 3))) > 0 Then
            If Not ws.AutoFilterMode Then ws.Range(ws.Cells(6, 1), ws.Cells(son, tumKol)).AutoFilter
            If Len(T_DepoFiltresi(ws)) = 0 Then ws.AutoFilter.Range.AutoFilter Field:=3, Criteria1:="<>"
        End If
    End If
    ' 4) Arama ve depo bandi (5. satir)
    Err.Clear
    T_StokAramaBandi ws
    If koruma Then T_KorumaKapat ws, p
    Err.Clear
    If mV2Imza Is Nothing Then Set mV2Imza = CreateObject("Scripting.Dictionary")
    mV2Imza(ws.Name) = T_V2Imza(ws, son, sonKol, w)
    Err.Clear
    If ActiveSheet Is ws Then
        If ActiveCell.Row < 6 Then ws.Cells(7, 1).Select
    End If
    Err.Clear
    On Error GoTo 0
    application.EnableEvents = ev: application.ScreenUpdating = sc
End Sub

Private Sub T_Rozet(ByVal rr As Range, ByVal anahtar As String, ByVal zemin As Long, ByVal yazi As Long)
    Dim fc As Object
    Set fc = rr.FormatConditions.Add(Type:=xlTextString, String:=anahtar, TextOperator:=xlContains)
    fc.Interior.Color = zemin
    fc.Font.Color = yazi
    fc.Font.bold = True
    fc.StopIfTrue = False
End Sub

' Depo filtresi (Depo Adi, 3. alan) etkinse secili depo adi.
Private Function T_DepoFiltresi(ByVal ws As Worksheet) As String
    Dim c As String
    On Error Resume Next
    If Not ws.AutoFilterMode Then Exit Function
    If Not ws.AutoFilter.Filters(3).On Then Exit Function
    c = CStr(ws.AutoFilter.Filters(3).Criteria1)
    If c = "<>" Then Exit Function
    If Left$(c, 1) = "=" Then c = Mid$(c, 2)
    T_DepoFiltresi = Replace(Replace(Replace(c, "~*", "*"), "~?", "?"), "~~", "~")
End Function

' 5. satir: arama kutusu (yazdikca suzer), temizle, depo cipleri (TUMU + degere gore butun depolar, gerekirse iki satir).
Private Sub T_StokAramaBandi(ByVal ws As Worksheet)
    Dim y As Double, w As Double, s As Shape, sorgu As String, x As Double, sag As Double, cw As Double, x0 As Double
    Dim d As Object, v As Variant, r As Long, k As Variant, adlar() As String, deg() As Double, n As Long, i As Long, j As Long
    Dim tmpS As String, tmpD As Double, sec As String, son As Long, mak As String, kodlar As Object, satir As Long
    Dim top As Double, ob As Object, satirN As Long, cipY As Double, kod As Long, tanim As Long, dgk As Long, sonKol As Long, tumKol As Long
    On Error Resume Next
    T_V2Kol ws, kod, tanim, dgk, sonKol, tumKol
    w = ws.Range(ws.Cells(1, 1), ws.Cells(1, sonKol)).Width
    mak = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    son = AKSORA_SON_SATIR(ws, kod)
    ' Depo toplamlari
    Set d = CreateObject("Scripting.Dictionary"): Set kodlar = CreateObject("Scripting.Dictionary")
    If son >= 7 Then
        v = ws.Range(ws.Cells(7, 1), ws.Cells(son, tumKol)).Value2
        For r = 1 To UBound(v, 1)
            If Not IsError(v(r, 3)) And Not IsError(v(r, 11)) And Not IsError(v(r, kod)) Then
                If Len(Trim$(CStr(v(r, 3)))) > 0 And Len(Trim$(CStr(v(r, kod)))) > 0 Then
                    If IsNumeric(v(r, 11)) Then
                        d(CStr(v(r, 3))) = d(CStr(v(r, 3))) + CDbl(v(r, 11)): top = top + CDbl(v(r, 11))
                    Else
                        d(CStr(v(r, 3))) = d(CStr(v(r, 3))) + 0
                    End If
                    satir = satir + 1
                    If Not kodlar.Exists(CStr(v(r, 3))) And Not IsError(v(r, 2)) Then kodlar(CStr(v(r, 3))) = CStr(v(r, 2))
                End If
            End If
        Next r
    End If
    n = d.Count
    If n > 0 Then
        ReDim adlar(1 To n): ReDim deg(1 To n)
        i = 0
        For Each k In d.keys
            i = i + 1: adlar(i) = CStr(k): deg(i) = d(k)
        Next k
        For i = 1 To n - 1
            For j = i + 1 To n
                If StrComp(kodlar(adlar(j)) & "|" & adlar(j), kodlar(adlar(i)) & "|" & adlar(i), vbTextCompare) < 0 Then
                    tmpD = deg(i): deg(i) = deg(j): deg(j) = tmpD
                    tmpS = adlar(i): adlar(i) = adlar(j): adlar(j) = tmpS
                End If
            Next j
        Next i
    End If
    ' Cip satir sayisi ve 5. satir yuksekligi
    x0 = 352: cw = 118: sag = w - 6
    satirN = 1: x = x0 + 150 + 6
    For i = 1 To n
        If x + cw > sag Then satirN = satirN + 1: x = x0
        x = x + cw + 6
    Next i
    ws.Rows(5).RowHeight = application.Min(409, 8 + satirN * 36)
    y = ws.Rows(5).top
    Set s = T_Dik(ws, AKT_PREFIX & "ARA_ZEMIN", 0, y, w, ws.Rows(5).Height, RGB(248, 251, 254))
    ' Arama kutusu: yuvarlak zemin + yer tutucu yazi + yazilabilir kutu (ActiveX). Kutu kurulamazsa tiklayinca pencere acilir.
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_KUTU")
    If Not s Is Nothing Then sorgu = s.AlternativeText
    Set s = T_Dik(ws, AKT_PREFIX & "ARA_KUTU", 6, y + 3, 300, 38, vbWhite)
    s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.14
    s.line.Visible = msoTrue: s.line.ForeColor.RGB = RGB(30, 99, 168): s.line.Weight = 1.5
    s.AlternativeText = sorgu
    s.TextFrame2.TextRange.Text = ChrW(8981)
    s.TextFrame2.TextRange.Font.Size = 12: s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(100, 116, 139)
    s.TextFrame2.MarginLeft = 9: s.TextFrame2.VerticalAnchor = msoAnchorMiddle
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    s.OnAction = mak & "AKSORA_STOK_ARA"
    Set s = T_Yazi(ws, AKT_PREFIX & "ARA_YER", "Malzeme ara: kod ya da ad (" & ChrW(246) & "r. 6533, 50 kva trafo)", 30, y + 11, 270, 22, 10, RGB(148, 163, 184), False, msoAlignLeft)
    s.OnAction = mak & "AKSORA_STOK_ARA"
    T_AraYerYaz ws, sorgu
    Set ob = Nothing
    Set ob = ws.OLEObjects("AKSORA_ARA_TB")
    If Not ob Is Nothing Then ob.Delete
    Err.Clear
    Set s = T_Dik(ws, AKT_PREFIX & "ARA_TEMIZLE", 312, y + 7, 30, 30, RGB(226, 232, 240))
    s.AutoShapeType = msoShapeRoundedRectangle: s.Adjustments.Item(1) = 0.18
    s.TextFrame2.TextRange.Text = ChrW(215): T_Buton s, RGB(226, 232, 240), RGB(71, 85, 105), 12
    s.line.Visible = msoFalse
    s.OnAction = mak & "AKSORA_STOK_ARA_TEMIZLE"
    s.Visible = IIf(Len(sorgu) > 0, msoTrue, msoFalse)
    ' Depo cipleri
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(AKT_PREFIX & "CIP_")) = AKT_PREFIX & "CIP_" Then ws.Shapes(i).Delete
    Next i
    sec = T_DepoFiltresi(ws)
    cipY = y + 5
    T_Cip ws, "TUMU", "T" & ChrW(220) & "M" & ChrW(220) & "  " & ChrW(8226) & "  " & AKSORA_SAYI_METNI(satir, "#,##0") & " sat" & ChrW(305) & "r", _
        T_KisaTL(top), x0, cipY, 150, (Len(sec) = 0), mak
    x = x0 + 150 + 6
    For i = 1 To n
        If x + cw > sag Then cipY = cipY + 36: x = x0
        T_Cip ws, adlar(i), kodlar(adlar(i)) & " " & Left$(adlar(i), 12), T_KisaTL(deg(i)), x, cipY, cw, (StrComp(sec, adlar(i), vbTextCompare) = 0), mak
        x = x + cw + 6
    Next i
End Sub

'' Arama kutusu odakta: yer tutucu gizlenir, kenar mavi ve kalin (yazi alani ustune acilir). Odak bitince eski hali.
Public Sub AKSORA_STOK_ARA_KUTU(ByVal ws As Worksheet, ByVal aktif As Boolean)
    Dim s As Shape, p As Variant, koruma As Boolean
    On Error Resume Next
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_KUTU")
    If s Is Nothing Then Exit Sub
    T_KorumaAc ws, p, koruma
    ' Kutunun cercevesi hic degismez (tek tip gorunum); yalniz ornek yazi kartin altinda gizlenir.
    If aktif Then
        Set s = T_Sekil(ws, AKT_PREFIX & "ARA_YER")
        If Not s Is Nothing Then s.Visible = msoFalse
    Else
        T_AraYerYaz ws, s.AlternativeText
    End If
    If koruma Then T_KorumaKapat ws, p
End Sub

' Suzgec / bant degisiminden sonra pencere yeniden cizilir (acilan satirlar bos gorunmesin).
Public Sub AKSORA_STOK_EKRAN_TAZELE()
    Dim r As Long, sc As Boolean
    On Error Resume Next
    sc = application.ScreenUpdating
    application.ScreenUpdating = True
    With ActiveWindow
        r = .ScrollRow
        .ScrollRow = r + 1
        .ScrollRow = r
    End With
    DoEvents
    application.ScreenUpdating = sc
End Sub

' Kutudaki yazi: arama yoksa ornekli yer tutucu (gri), varsa aranan metin (koyu).
Private Sub T_AraYerYaz(ByVal ws As Worksheet, ByVal q As String)
    Dim s As Shape
    On Error Resume Next
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_YER")
    If s Is Nothing Then Exit Sub
    s.Visible = msoTrue
    If Len(q) = 0 Then
        s.TextFrame2.TextRange.Text = "Malzeme ara: kod ya da ad (" & ChrW(246) & "r. 6533, 50 kva trafo)"
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(148, 163, 184)
        s.TextFrame2.TextRange.Font.bold = msoFalse
    Else
        s.TextFrame2.TextRange.Text = q
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(15, 23, 42)
        s.TextFrame2.TextRange.Font.bold = msoFalse
    End If
End Sub

Private Sub T_Cip(ByVal ws As Worksheet, ByVal depo As String, ByVal ust As String, ByVal alt As String, ByVal x As Double, _
    ByVal y As Double, ByVal cw As Double, ByVal aktif As Boolean, ByVal mak As String)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, cw, 30)
    s.Name = AKT_PREFIX & "CIP_" & Left$(AKFIX_NORMAL(depo), 30) & "_" & ws.Shapes.Count
    s.Adjustments.Item(1) = 0.5
    s.Placement = xlFreeFloating
    s.Fill.Solid: s.Fill.ForeColor.RGB = IIf(aktif, RGB(12, 45, 79), vbWhite)
    s.line.Visible = msoTrue: s.line.ForeColor.RGB = IIf(aktif, RGB(12, 45, 79), RGB(199, 215, 230)): s.line.Weight = 1
    s.Shadow.Visible = msoFalse
    s.AlternativeText = depo
    With s.TextFrame2
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle: .WordWrap = msoFalse
        .TextRange.Text = ust & vbLf & alt
        .TextRange.Font.Name = "Aptos": .TextRange.Font.Size = 8
        .TextRange.Font.Fill.ForeColor.RGB = IIf(aktif, RGB(188, 211, 232), RGB(100, 116, 139))
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Paragraphs(1).Font.bold = msoTrue
        .TextRange.Paragraphs(1).Font.Size = 8.5
        .TextRange.Paragraphs(1).Font.Fill.ForeColor.RGB = IIf(aktif, vbWhite, RGB(15, 23, 42))
    End With
    s.OnAction = mak & "AKSORA_STOK_DEPO_CIP"
    s.ZOrder msoBringToFront
End Sub

Private Function T_KisaTL(ByVal x As Double) As String
    T_KisaTL = AKSORA_SAYI_METNI(x, "#,##0.00") & " TL"
End Function

' Depo cipi: secilen depoya suzulur (depo listesi H2 ile ayni yol; STOKLAR'da dogrudan). Arama suzgeci korunur.
Public Sub AKSORA_STOK_DEPO_CIP()
    Dim ws As Worksheet, s As Shape, depo As String, p As Variant, koruma As Boolean, d As Shape, i As Long, ev As Boolean, son As Long, hM As String
    On Error GoTo Hata
    Set ws = ActiveSheet
    Set s = ws.Shapes(CStr(application.Caller))
    depo = s.AlternativeText
    ev = application.EnableEvents
    application.EnableEvents = False: application.ScreenUpdating = False
    T_KorumaAc ws, p, koruma
    Dim kod As Long, tanim As Long, deg As Long, sonKol As Long, tumKol As Long
    T_V2Kol ws, kod, tanim, deg, sonKol, tumKol
    son = AKSORA_SON_SATIR(ws, kod)
    If son < 7 Then son = 7
    If AKFIX_NORMAL(ws.Name) = "STOKLAR" Or Not T_Stok(ws) Then
        If Not ws.AutoFilterMode Then ws.Range(ws.Cells(6, 1), ws.Cells(son, tumKol)).AutoFilter
        If depo = "TUMU" Then
            ' Depo sutunu bos satirlar (tablo basinda bos gorunuyordu) gosterilmez.
            ws.AutoFilter.Range.AutoFilter Field:=3, Criteria1:="<>"
        Else
            ws.AutoFilter.Range.AutoFilter Field:=3, Criteria1:="=" & Replace(Replace(Replace(depo, "~", "~~"), "*", "~*"), "?", "~?")
        End If
        ws.Calculate
        If Not T_Stok(ws) Then AKSORA_MUSTERI_BANT ws
    Else
        ws.Range("H2").Value2 = IIf(depo = "TUMU", "T" & ChrW(220) & "M" & ChrW(220), depo)
        AKFIX_STOK_SECIM ws
        Set d = T_Sekil(ws, AKT_PREFIX & "DEPO_KART_LISTE")
        If Not d Is Nothing Then
            For i = 1 To d.ControlFormat.ListCount
                If CStr(d.ControlFormat.List(i)) = CStr(ws.Range("H2").Value2) Then d.ControlFormat.Value = i: Exit For
            Next i
        End If
    End If
    ActiveWindow.ScrollRow = 1
    If koruma Then T_KorumaKapat ws, p
    ' Kart satiri gizli kalir, cipler ve ust bant yeniden cizilir.
    AKSORA_STOK_V2 ws
    application.EnableEvents = ev: application.ScreenUpdating = True
    Exit Sub
Hata:
    hM = Err.Description
    On Error Resume Next
    If koruma Then T_KorumaKapat ws, p
    application.EnableEvents = ev: application.ScreenUpdating = True
    MsgBox "Depo se" & ChrW(231) & "ilemedi: " & hM, vbExclamation, "AKSORA"
End Sub

' Arama kutusuna tiklama: yazilabilir kutu varsa imlec oraya; yoksa (ActiveX kapali) pencere ile arama.
Public Sub AKSORA_STOK_ARA()
    Dim ws As Worksheet, kutu As Shape, q As String
    On Error Resume Next
    Set ws = ActiveSheet
    Set kutu = ws.Shapes(AKT_PREFIX & "ARA_KUTU")
    On Error GoTo 0
    If kutu Is Nothing Then Exit Sub
    AKSORA_ARA_KART_AC kutu, kutu.AlternativeText
End Sub

' Arama kartindaki her harf (frmSplash) buraya gelir.
Public Sub AKSORA_STOK_ARA_YAZ(ByVal q As String)
    On Error Resume Next
    If Not AKSORA_STOK_V2_SAYFA(ActiveSheet) Then Exit Sub
    T_StokAraUygula ActiveSheet, Trim$(q), True
End Sub

Public Sub AKSORA_STOK_ARA_TEMIZLE()
    Dim ob As Object
    On Error Resume Next
    AKSORA_ARA_KART_KAPAT
    Set ob = ActiveSheet.OLEObjects("AKSORA_ARA_TB")
    If Not ob Is Nothing Then ob.Object.Text = vbNullString
    T_StokAraUygula ActiveSheet, vbNullString, False
End Sub

' Yazilabilir kutu her harfte burayi cagirir (sayfa modulu: AKSORA_ARA_TB_Change).
Public Sub AKSORA_STOK_CANLI_ARA(ByVal ws As Worksheet)
    Dim ob As Object
    On Error Resume Next
    Set ob = ws.OLEObjects("AKSORA_ARA_TB")
    If ob Is Nothing Then Exit Sub
    T_StokAraUygula ws, Trim$(CStr(ob.Object.Text)), True
End Sub

' Arama: eslesen satirlarin Malzeme Tanimi degerleriyle 8. alan suzulur (depo filtresiyle birlikte). Kod ya da adin
' bir parcasi (6 -> 6533) ve akilli sozcukler (50 kva trafo) eslesir. canli: her harfte, mesaj yok.
Private Sub T_StokAraUygula(ByVal ws As Worksheet, ByVal q As String, ByVal canli As Boolean)
    Dim son As Long, v As Variant, r As Long, akilli As Variant, desen As String, d As Object, liste() As String, i As Long
    Dim p As Variant, koruma As Boolean, ev As Boolean, k As Variant, tn As String, kod As String, esles As Boolean, hM As String
    Dim s As Shape, sc As Boolean, kc As Long, tc As Long, deg As Long, sonKol As Long, tumKol As Long
    On Error GoTo Hata
    ev = application.EnableEvents: sc = application.ScreenUpdating
    application.EnableEvents = False: application.ScreenUpdating = False
    T_KorumaAc ws, p, koruma
    T_V2Kol ws, kc, tc, deg, sonKol, tumKol
    son = AKSORA_SON_SATIR(ws, kc)
    If son < 7 Then son = 7
    If Not ws.AutoFilterMode Then ws.Range(ws.Cells(6, 1), ws.Cells(son, tumKol)).AutoFilter
    If Len(q) = 0 Then
        ws.AutoFilter.Range.AutoFilter Field:=tc
    Else
        desen = AKSORA_ARAMA_DESEN(q): akilli = AKSORA_AKILLI_HAZIRLA(q)
        Set d = CreateObject("Scripting.Dictionary")
        v = ws.Range(ws.Cells(7, 1), ws.Cells(son, tumKol)).Value2
        For r = 1 To UBound(v, 1)
            If Not IsError(v(r, kc)) And Not IsError(v(r, tc)) Then
                kod = CStr(v(r, kc)): tn = CStr(v(r, tc))
                If Len(kod) > 0 Then
                    esles = (kod Like desen) Or (tn Like desen)
                    If Not esles Then esles = AKSORA_AKILLI_ESLES(kod & " " & tn, akilli)
                    If esles Then d(tn) = True
                End If
            End If
        Next r
        If d.Count = 0 Then
            If Not canli Then
                If koruma Then T_KorumaKapat ws, p
                application.EnableEvents = ev: application.ScreenUpdating = True
                MsgBox "Bu sayfada """ & q & """ ile e" & ChrW(351) & "le" & ChrW(351) & "en malzeme yok.", vbInformation, "AKSORA | STOK ARAMA"
                Exit Sub
            End If
            ws.AutoFilter.Range.AutoFilter Field:=tc, Criteria1:="=" & ChrW(8709) & ChrW(8709)
        Else
            ReDim liste(0 To d.Count - 1)
            For Each k In d.keys: liste(i) = CStr(k): i = i + 1: Next k
            ws.AutoFilter.Range.AutoFilter Field:=tc, Criteria1:=liste, Operator:=xlFilterValues
        End If
    End If
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_KUTU")
    If Not s Is Nothing Then s.AlternativeText = q
    ' Canli aramada kart kutunun ustunde: yer tutucu kart kapaninca yazilir.
    If Not canli Then T_AraYerYaz ws, q
    Set s = T_Sekil(ws, AKT_PREFIX & "ARA_TEMIZLE")
    If Not s Is Nothing Then s.Visible = IIf(Len(q) > 0, msoTrue, msoFalse)
    ws.Calculate
    If Not T_Stok(ws) Then AKSORA_MUSTERI_BANT ws
    If Not canli Then ActiveWindow.ScrollRow = 1
    If koruma Then T_KorumaKapat ws, p
    application.EnableEvents = ev: application.ScreenUpdating = True
    Exit Sub
Hata:
    hM = Err.Description
    On Error Resume Next
    If koruma Then T_KorumaKapat ws, p
    application.EnableEvents = ev: application.ScreenUpdating = True
    If Not canli Then MsgBox "Arama uygulanamad" & ChrW(305) & ": " & hM, vbExclamation, "AKSORA"
End Sub

Private Sub T_StokListeBicim(ByVal ws As Worksheet, ByVal son As Long)
    Dim bitis As Long, alan As Range, veri As Range, fc As Object, hucre As Range
    Dim mavi As Range, r As Long, n As Long, asama As String, no As Long, metin As String
    On Error GoTo Hata
    asama = "Eski serit kurallari"
    Dim i As Long, f As String
    bitis = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If bitis < son Then bitis = son
    If bitis < 7 Then Exit Sub
    Set alan = ws.Range("A7:L" & bitis)
    ' Yalniz eski satir seridi kurallari kaldirilir; diger kosullar korunur.
    ' Kosullar arasinda deger cubugu (Databar) da var: FormatCondition turunde degil (Type mismatch veriyordu).
    For i = alan.FormatConditions.Count To 1 Step -1
        Set fc = alan.FormatConditions(i)
        If fc.Type = xlExpression Then
            f = UCase$(CStr(fc.Formula1))
            If InStr(f, "MOD(") > 0 And InStr(f, "ROW(") > 0 Then fc.Delete
        End If
    Next i
    alan.Interior.Pattern = xlNone
    If bitis > son Then ws.Range("A" & application.Max(7, son + 1) & ":L" & bitis).Borders.LineStyle = xlNone
    If son < 7 Then Exit Sub
    asama = "Satir ve yazi hizalari"
    Set veri = ws.Range("A7:L" & son)
    With veri
        .Font.Name = "Aptos": .Font.Size = 10
        .Font.bold = False: .Font.Color = RGB(18, 49, 80)
        .VerticalAlignment = xlCenter: .HorizontalAlignment = xlLeft
        .IndentLevel = 0: .WrapText = False: .ShrinkToFit = False
        .Interior.Color = vbWhite
    End With
    ws.Rows("7:" & son).RowHeight = 20
    ws.Range("A7:B" & son).HorizontalAlignment = xlCenter
    ws.Range("D7:G" & son).HorizontalAlignment = xlCenter
    ws.Range("C7:C" & son).HorizontalAlignment = xlLeft
    ws.Range("H7:H" & son).HorizontalAlignment = xlLeft
    ws.Range("I7:I" & son).HorizontalAlignment = xlRight
    ws.Range("J7:J" & son).HorizontalAlignment = xlCenter
    asama = "TL bicimi"
    With ws.Range("K7:L" & son)
        .HorizontalAlignment = xlRight
        .NumberFormat = "#,##0.00 ""TL"""
    End With
    For Each hucre In ws.Range("K7:L" & son).Cells
        If VarType(hucre.Value2) = vbString Then
            f = Trim$(CStr(hucre.Value2))
            If Len(f) > 0 And UCase$(Right$(f, 2)) <> "TL" Then _
                hucre.NumberFormat = "#,##0.00 ""TL"";-#,##0.00 ""TL"";0.00 ""TL"";@ ""TL"""
        End If
    Next hucre
    AKSORA_V13_MIKTAR_BICIMI ws.Range("I7:I" & son)
    asama = "Mavi beyaz satirlar"
    For r = 7 To son Step 2
        If Len(CStr(ws.Cells(r, "G").Value2)) > 0 Then
            If mavi Is Nothing Then
                Set mavi = ws.Range("A" & r & ":L" & r)
            Else
                Set mavi = application.Union(mavi, ws.Range("A" & r & ":L" & r))
            End If
            n = n + 1
            If n = 64 Then
                mavi.Interior.Color = RGB(240, 247, 253)
                Set mavi = Nothing: n = 0
            End If
        End If
    Next r
    If Not mavi Is Nothing Then mavi.Interior.Color = RGB(240, 247, 253)
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    Err.Raise no, "T_StokListeBicim", asama & " | " & ws.Name & " | " & metin
End Sub

Private Sub T_DepoListeYukseklik(ByVal kontrol As Object, ByVal sayfaAdi As String)
    Dim istenen As Long, no As Long
    istenen = kontrol.ControlFormat.ListCount
    If istenen < 1 Then Exit Sub
    On Error Resume Next
    kontrol.ControlFormat.DropDownLines = istenen
    no = Err.Number: Err.Clear
    On Error GoTo 0
    If no <> 0 Then
        MsgBox sayfaAdi & ": Excel bu listenin tum satirlarini ayni anda acmayi kabul etmedi." & vbCrLf & _
            "Depolarin tamami listede kalir; kaydirarak secilebilir. Kart ve filtre korunur.", vbInformation, "AKSORA"
    End If
End Sub

' ===================== CIKTI AL (tum AKSORA sayfalari) =====================
' Tur 1: stok sayfalari -> SAP sayim listesi (HURDA ve CIKMA/BEDELSIZ haric), her sayfada kase/imza kutulari.
' Tur 2: arama ve karsilastirma -> ekrandaki tablo (filtreli satirlar), renksiz, gri baslik.
' Tur 3: rapor ve diger sayfalar -> sayfanin kendisi (dugmeler basilmaz).
' Cikti PDF olarak acilir (Excel baski onizlemesi gizli seritte donar).
Private Function T_CiktiTur(ByVal ad As String) As Long
    Dim n As String
    n = AKFIX_NORMAL(ad)
    Select Case n
        Case "CDP_STOK", "EPP_STOK", "STOKLAR", "ILCE_STOK", "YUKLENICI_STOK": T_CiktiTur = 1: Exit Function
        Case "MALZEME_ARA", "STOK_KARSILASTIRMA": T_CiktiTur = 2: Exit Function
        Case "CDP_RAPOR", "EPP_RAPOR", "RAPORLAR", "ILCE_RAPORLAR", "YUKLENICI_RAPOR": T_CiktiTur = 3: Exit Function
    End Select
    If Left$(n, 2) = "M_" Or Left$(n, 2) = "Y_" Or Left$(n, 2) = "I_" Or Left$(n, 2) = "S_" Then
        If Right$(n, 5) = "_STOK" Then
            T_CiktiTur = 1
        ElseIf Right$(n, 11) = "MALZEME_ARA" Or InStr(n, "KARSILASTIRMA") > 0 Then
            T_CiktiTur = 2
        ElseIf InStr(n, "ANA PANEL") = 0 Then
            T_CiktiTur = 3
        End If
    End If
End Function

' Sayfa acilirken CIKTI AL dugmesi (yoksa) kurulur: ANA PANEL dugmesi ve yanindaki dugmelerin solunda.
' Stok sayfalarinda solunda EXCEL'E AKTAR dugmesi de kurulur ve liste A-Z siralanir.
Public Sub AKSORA_CIKTI_DUGME(ByVal ws As Worksheet)
    Dim a As Shape, s As Shape, b As Shape, x As Double, y As Double, t As String, p As Variant, koruma As Boolean
    Dim yerinde As Boolean
    On Error GoTo son
    If T_CiktiTur(ws.Name) = 0 Then Exit Sub
    If T_CiktiTur(ws.Name) = 1 Then AKSORA_STOK_AZ ws
    If T_Stok(ws) Then Exit Sub
    If Not T_Sekil(ws, "btnStokCikti") Is Nothing Then Exit Sub
    Set a = T_Sekil(ws, "btnAnaPanelDon")
    If a Is Nothing Then Exit Sub
    If InStr(AKFIX_NORMAL(ws.Name), "KARSILASTIRMA") > 0 Then
        ' Karsilastirma sayfalarinda ANA PANEL sag panelde; cikti dugmesi altina.
        x = a.Left: y = a.top + a.Height + 6
    Else
        x = a.Left
        For Each b In ws.Shapes
            If b.Visible = msoTrue And b.Name <> a.Name And b.Name <> "btnCiktiAl" And b.Name <> "btnExcelAktar" And _
                b.Name <> "btnTopluAktar" And b.Name <> "btnDemontajAktar" And b.Name <> "btnIsgAktar" Then
                t = vbNullString
                On Error Resume Next
                t = b.OnAction
                On Error GoTo son
                If Len(t) > 0 And Abs(b.top - a.top) < a.Height And b.Left < a.Left And b.Left > a.Left - 800 Then
                    If b.Left < x Then x = b.Left
                End If
            End If
        Next b
        x = x - 6 - application.Max(a.Width, 90): y = a.top
    End If
    Set s = T_Sekil(ws, "btnCiktiAl")
    If Not s Is Nothing Then yerinde = (Abs(s.Left - x) < 1 And Abs(s.top - y) < 1)
    If yerinde And (T_CiktiTur(ws.Name) <> 1 Or Not T_Sekil(ws, "btnExcelAktar") Is Nothing) And _
        (Not T_TopluSayfa(ws.Name) Or Not T_Sekil(ws, "btnTopluAktar") Is Nothing) And _
        (ws.Name <> "I_STOK_KARÞILAÞTIRMA" Or Not T_Sekil(ws, "btnDemontajAktar") Is Nothing) And _
        (ws.Name <> "I_ÝSG_MALZEMELERÝ" Or Not T_Sekil(ws, "btnIsgAktar") Is Nothing) Then Exit Sub
    T_KorumaAc ws, p, koruma
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, application.Max(a.Width, 90), a.Height)
        s.Name = "btnCiktiAl"
        T_Buton s, RGB(15, 118, 110), vbWhite, 8
        s.TextFrame2.TextRange.Text = "ÇIKTI AL"
        s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_CIKTI_AL"
        ' Ekrandaki dugme ve listeler kagida basilmaz.
        On Error Resume Next
        For Each b In ws.Shapes
            t = vbNullString: t = b.OnAction
            If Len(t) > 0 Or b.Type = msoFormControl Then b.DrawingObject.PrintObject = False
        Next b
        On Error GoTo son
    End If
    s.Left = x: s.top = y: s.Width = application.Max(a.Width, 90): s.Height = a.Height
    s.Placement = xlFreeFloating
    If T_CiktiTur(ws.Name) = 1 Then T_ExcelDugme ws, x - 6 - 110, y, 110, a.Height
    If T_TopluSayfa(ws.Name) Then
        T_EkDugme ws, "btnTopluAktar", "TÜM DEPOLARI AKTAR", RGB(21, 87, 52), "AKSORA_EXCEL_TOPLU_AKTAR", _
            x - 12 - 110 - 130, y, 130, a.Height
    End If
    ' Ilce ISG zimmet kontrolu: iki sayfali Excel (CIKTI AL'in solunda).
    If ws.Name = "I_ÝSG_MALZEMELERÝ" Then
        T_EkDugme ws, "btnIsgAktar", "EXCEL'E AKTAR", RGB(33, 115, 70), "AKSORA_ILCE_ISG_AKTAR", x - 6 - 110, y, 110, a.Height
    End If
    ' Ilce stok karsilastirma: demontaj eksikleri her ilce icin ayri Excel (CIKTI AL'in saginda).
    If ws.Name = "I_STOK_KARÞILAÞTIRMA" Then
        T_EkDugme ws, "btnDemontajAktar", "DEMONTAJ EKSÝKLERÝ" & vbLf & "EXCEL'E AKTAR", RGB(185, 28, 28), _
            "AKSORA_ILCE_DEMONTAJ_AKTAR", x + application.Max(a.Width, 90) + 6, y, application.Max(a.Width, 90), a.Height
    End If
    If koruma Then T_KorumaKapat ws, p
son:
End Sub

' Ek dugme (yoksa olusturulur) verilen konuma yerlestirilir; kagida basilmaz.
Private Sub T_EkDugme(ByVal ws As Worksheet, ByVal ad As String, ByVal metin As String, ByVal renk As Long, _
    ByVal makro As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim s As Shape
    Set s = T_Sekil(ws, ad)
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
        s.Name = ad
    End If
    T_Buton s, renk, vbWhite, IIf(InStr(metin, vbLf) > 0, 7, 8)
    s.TextFrame2.TextRange.Text = metin
    On Error Resume Next
    s.TextFrame2.MarginTop = 0: s.TextFrame2.MarginBottom = 0
    s.TextFrame2.MarginLeft = 2: s.TextFrame2.MarginRight = 2
    s.TextFrame2.WordWrap = msoTrue
    On Error GoTo 0
    s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro
    s.Left = x: s.top = y: s.Width = w: s.Height = h
    s.Placement = xlFreeFloating
    On Error Resume Next
    s.DrawingObject.PrintObject = False
    On Error GoTo 0
End Sub

' EXCEL'E AKTAR dugmesi (yoksa olusturulur) verilen konuma yerlestirilir.
Private Function T_ExcelDugme(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double) As Shape
    Dim s As Shape
    Set s = T_Sekil(ws, "btnExcelAktar")
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
        s.Name = "btnExcelAktar"
    End If
    T_Buton s, RGB(33, 115, 70), vbWhite, 8
    s.TextFrame2.TextRange.Text = "EXCEL'E AKTAR"
    s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AKSORA_EXCEL_AKTAR"
    s.Left = x: s.top = y: s.Width = w: s.Height = h
    s.Placement = xlFreeFloating
    On Error Resume Next
    s.DrawingObject.PrintObject = False
    On Error GoTo 0
    Set T_ExcelDugme = s
End Function

' Stok dizisi malzeme adina gore A-Z (Turkce harf sirasi), sonra malzeme kodu, depo ve seri no.
' sutunlar: Array(tanim, malzeme, depo, seri) (0 = yok). Sirali ise ayni dizi doner.
Public Function AKSORA_STOK_DIZI_AZ(ByVal a As Variant, ByVal sutunlar As Variant, Optional ByRef degisti As Boolean) As Variant
    Dim n As Long, k As Long, i As Long, j As Long, anah() As String, idx() As Long, s() As Variant, sirali As Boolean
    degisti = False
    AKSORA_STOK_DIZI_AZ = a
    If Not IsArray(a) Then Exit Function
    n = UBound(a, 1): k = UBound(a, 2)
    If n < 2 Then Exit Function
    ReDim anah(1 To n): ReDim idx(1 To n)
    sirali = True
    For i = 1 To n
        anah(i) = T_AzAnahtar(a, i, sutunlar)
        idx(i) = i
        If (i And 4095) = 0 Then AKSORA_BEKLE_NABIZ
        If i > 1 Then If anah(i) < anah(i - 1) Then sirali = False
    Next i
    If sirali Then Exit Function
    T_AzSirala anah, idx, 1, n
    ReDim s(1 To n, 1 To k)
    For i = 1 To n
        For j = 1 To k
            s(i, j) = a(idx(i), j)
        Next j
    Next i
    degisti = True
    AKSORA_STOK_DIZI_AZ = s
End Function

' Sayfa imzasi: satir sayisi, guncelleme tarihi, il ve ilk / orta / son satirin malzeme ve tanimi.
Private Function T_AzImza(ByVal ws As Worksheet, ByVal son As Long, ByVal cM As Long, ByVal cT As Long) As String
    Dim r As Variant
    On Error Resume Next
    T_AzImza = son & "|" & CStr(ws.Range("C2").Value2) & "|" & CStr(ws.Range("A5").Value2)
    For Each r In Array(7, (7 + son) \ 2, son)
        T_AzImza = T_AzImza & "|" & CStr(ws.Cells(r, cM).Value2) & "|" & CStr(ws.Cells(r, cT).Value2)
    Next r
End Function

' a ByRef: ByVal her satirda tum tabloyu kopyaliyordu (18 bin satirda dakikalar).
Private Function T_AzAnahtar(ByRef a As Variant, ByVal r As Long, ByVal sutunlar As Variant) As String
    Dim i As Long, c As Long, v As Variant, t As String
    For i = 0 To UBound(sutunlar)
        c = sutunlar(i)
        t = vbNullString
        If c > 0 Then
            v = a(r, c)
            If Not IsError(v) Then t = UCase$(Trim$(CStr(v)))
        End If
        If t Like "*[ÇÐÝýÖÞÜ]*" Then
            t = Replace(Replace(Replace(Replace(t, "Ç", "C~"), "Ð", "G~"), "Ý", "I"), "ý", "I")
            t = Replace(Replace(Replace(t, "Ö", "O~"), "Þ", "S~"), "Ü", "U~")
        End If
        T_AzAnahtar = T_AzAnahtar & t & Chr$(1)
    Next i
End Function

Private Sub T_AzSirala(ByRef anah() As String, ByRef idx() As Long, ByVal ilkI As Long, ByVal sonI As Long)
    Dim i As Long, j As Long, p As String, t As String, x As Long
    Do While ilkI < sonI
        i = ilkI: j = sonI: p = anah((ilkI + sonI) \ 2)
        Do While i <= j
            Do While anah(i) < p: i = i + 1: Loop
            Do While anah(j) > p: j = j - 1: Loop
            If i <= j Then
                t = anah(i): anah(i) = anah(j): anah(j) = t
                x = idx(i): idx(i) = idx(j): idx(j) = x
                i = i + 1: j = j - 1
            End If
        Loop
        If j - ilkI < sonI - i Then
            If ilkI < j Then T_AzSirala anah, idx, ilkI, j
            ilkI = i
        Else
            If i < sonI Then T_AzSirala anah, idx, i, sonI
            sonI = j
        End If
    Loop
End Sub

' Stok sayfasindaki liste A-Z siralanir (zaten siraliysa dokunulmaz). Filtre varsa yeniden uygulanir.
Public Sub AKSORA_STOK_AZ(ByVal ws As Worksheet)
    Dim cM As Long, cT As Long, cs As Long, k As Long, son As Long, v As Variant, yeni As Variant, degisti As Boolean
    Dim p As Variant, koruma As Boolean, sc As Boolean, ev As Boolean, durum As Boolean, imza As String
    On Error GoTo son
    If T_CiktiTur(ws.Name) <> 1 Then Exit Sub
    If T_Stok(ws) Then
        cM = 7: cT = 8: cs = 0: k = 12
    Else
        cM = 5: cT = 6: cs = 10: k = 14
    End If
    son = AKSORA_SON_SATIR(ws, cM)
    If son < 8 Then Exit Sub
    ' Buyuk sayfalar (musteri seri no) yazilirken siralanir; sayfa acilisinda bekletilmez.
    If son - 6 > 5000 Then Exit Sub
    ' Ayni oturumda degismemis sayfa yeniden taranmaz (buyuk musteri sayfalarinda gecis hizli kalir).
    If mAzImza Is Nothing Then Set mAzImza = CreateObject("Scripting.Dictionary")
    imza = T_AzImza(ws, son, cM, cT)
    If mAzImza.Exists(ws.Name) Then
        If mAzImza(ws.Name) = imza Then Exit Sub
    End If
    v = ws.Range(ws.Cells(7, 1), ws.Cells(son, k)).Value2
    yeni = AKSORA_STOK_DIZI_AZ(v, Array(cT, cM, 2, cs), degisti)
    If Not degisti Then mAzImza(ws.Name) = imza: Exit Sub
    sc = application.ScreenUpdating: ev = application.EnableEvents: durum = True
    application.ScreenUpdating = False: application.EnableEvents = False
    T_KorumaAc ws, p, koruma
    ws.Range(ws.Cells(7, 1), ws.Cells(son, k)).Value2 = yeni
    If ws.FilterMode Then ws.AutoFilter.ApplyFilter
    If koruma Then T_KorumaKapat ws, p
    application.ScreenUpdating = sc: application.EnableEvents = ev
    mAzImza(ws.Name) = T_AzImza(ws, son, cM, cT)
    Exit Sub
son:
    On Error Resume Next
    If koruma Then T_KorumaKapat ws, p
    If durum Then application.ScreenUpdating = sc: application.EnableEvents = ev
End Sub

' Disaridan (yonetim merkezi vb.) sayfa gorunumu ciktisi.
Public Sub AKSORA_CIKTI_SAYFA(ByVal ws As Worksheet)
    On Error GoTo Hata
    application.ScreenUpdating = False
    T_CiktiGorunum ws
    application.ScreenUpdating = True
    Exit Sub
Hata:
    application.ScreenUpdating = True
    MsgBox "Çýktý hazýrlanamadý." & vbCrLf & vbCrLf & Err.Description, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_STOK_CIKTI()
    AKSORA_CIKTI_AL
End Sub

' Secili depo(lar)in stok listesi yeni bir Excel kitabina: cikti tablosu (imzasiz), A-Z, stok tarihiyle.
Public Sub AKSORA_EXCEL_AKTAR()
    Dim ws As Worksheet, ev As Boolean, no As Long, metin As String
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ws = ActiveSheet
    If T_CiktiTur(ws.Name) <> 1 Then Exit Sub
    ev = application.EnableEvents
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Cursor = xlWait
    mExcelAktar = True: mExcelToplu = False: mExcelKapat = False: mDepoFiltre = vbNullString
    On Error Resume Next
    T_CiktiSayim ws
    no = Err.Number: metin = Err.Description
    mExcelAktar = False: mExcelYol = vbNullString
    application.Cursor = xlDefault
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then
        MsgBox "Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
    ElseIf Len(mExcelSonuc) = 0 Then
        MsgBox "Liste açýldý ancak masaüstüne kaydedilemedi; Farklý Kaydet ile kaydediniz.", vbExclamation, "AKSORA"
    Else
        application.StatusBar = "Masaüstüne kaydedildi: " & mExcelSonuc
    End If
End Sub

' Sayfadaki her depo ayri Excel dosyasina (depo adiyla) masaustunde tek klasore kaydedilir.
Public Sub AKSORA_EXCEL_TOPLU_AKTAR()
    Dim ws As Worksheet, son As Long, v As Variant, i As Long, depolar As Object, k As Variant, kodlar() As String
    Dim ac As Boolean, ev As Boolean, klasor As String, tarihMetin As String, tarih As Variant, ok As Long, bos As Long
    Dim Hata As String, n As Long, j As Long, t As String, no As Long, metin As String, ad As String
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ws = ActiveSheet
    If Not T_TopluSayfa(ws.Name) Then Exit Sub
    son = AKSORA_SON_SATIR(ws, 5)
    If son < 7 Then MsgBox "Aktarýlacak stok bulunamadý.", vbInformation, "AKSORA": Exit Sub
    v = ws.Range(ws.Cells(7, 1), ws.Cells(son, 3)).Value2
    Set depolar = CreateObject("Scripting.Dictionary"): depolar.CompareMode = vbTextCompare
    For i = 1 To UBound(v, 1)
        t = UCase$(T_CiktiMetin(v(i, 2)))
        If Len(t) > 0 And Len(T_CiktiMetin(v(i, 1))) > 0 Then
            If Not depolar.Exists(t) Then depolar(t) = T_CiktiMetin(v(i, 3))
        End If
    Next i
    n = depolar.Count
    If n = 0 Then MsgBox "Aktarýlacak stok bulunamadý.", vbInformation, "AKSORA": Exit Sub
    ReDim kodlar(1 To n)
    For Each k In depolar.keys
        j = j + 1: kodlar(j) = CStr(k)
    Next k
    For i = 1 To n - 1
        For j = i + 1 To n
            If kodlar(j) < kodlar(i) Then t = kodlar(i): kodlar(i) = kodlar(j): kodlar(j) = t
        Next j
    Next i
    tarih = ws.Range("C2").Value
    tarihMetin = Format$(Date, "dd.mm.yyyy")
    If Not IsError(tarih) Then If IsDate(tarih) Then tarihMetin = Format$(CDate(tarih), "dd.mm.yyyy")
    klasor = AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("AKSORA - " & T_IlAdi(ws) & " - " & T_SayfaKisa(ws.Name) & " - " & tarihMetin)
    If MsgBox(n & " depo ayrý ayrý Excel dosyasý olarak (depo adýyla) masaüstündeki þu klasöre kaydedilecek:" & vbCrLf & vbCrLf & _
        klasor & vbCrLf & vbCrLf & "Devam edilsin mi?", vbQuestion + vbYesNo, "AKSORA  |  TÜM DEPOLARI AKTAR") <> vbYes Then Exit Sub
    If Not AKSORA_KLASOR_HAZIRLA(klasor) Then MsgBox "Klasör oluþturulamadý:" & vbCrLf & klasor, vbExclamation, "AKSORA": Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  TÜM DEPOLARI EXCEL'E AKTAR", "Hazýrlanýyor...", 0.03)
    ev = application.EnableEvents
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Cursor = xlWait
    mExcelAktar = True: mExcelToplu = True: mExcelKapat = True: mExcelKlasor = klasor
    Set mTopluAdlar = CreateObject("Scripting.Dictionary")
    On Error GoTo Hata
    For i = 1 To n
        ad = CStr(depolar(kodlar(i)))
        If Len(ad) = 0 Then ad = kodlar(i)
        AKSORA_BEKLE_ILERLE 0.03 + 0.95 * (i - 1) / n, i & " / " & n & "  •  " & ad
        mDepoFiltre = UCase$(kodlar(i))
        On Error Resume Next
        T_CiktiSayim ws
        no = Err.Number: metin = Err.Description
        On Error GoTo Hata
        If no = 0 And Len(mExcelSonuc) > 0 Then
            ok = ok + 1
        ElseIf no = vbObjectError + 9601 Then
            bos = bos + 1
        Else
            Hata = Hata & vbCrLf & ad & ": " & IIf(no = 0, "kaydedilemedi", metin)
        End If
        ThisWorkbook.Activate: ws.Activate
    Next i
Cikis:
    On Error Resume Next
    mExcelAktar = False: mExcelToplu = False: mExcelKapat = False: mExcelKlasor = vbNullString
    mDepoFiltre = vbNullString: mExcelYol = vbNullString: Set mTopluAdlar = Nothing
    ThisWorkbook.Activate: ws.Activate
    UYGULAMA_MODU_AC
    AKSORA_BIRIM_AKTIF_GORUNUM
    AKSORA_UYG_TEKRAR_PLANLA
    application.Cursor = xlDefault
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    If no <> 0 And ok = 0 And bos = 0 And Len(Hata) = 0 Then
        MsgBox "Aktarým yapýlamadý." & vbCrLf & vbCrLf & metin, vbExclamation, "AKSORA"
        Exit Sub
    End If
    MsgBox ok & " depo Excel dosyasý olarak kaydedildi." & _
        IIf(bos > 0, vbCrLf & bos & " depoda aktarýlacak satýr yok (yalnýz hurda / çýkma).", "") & _
        IIf(Len(Hata) > 0, vbCrLf & vbCrLf & "Kaydedilemeyenler:" & Hata, "") & vbCrLf & vbCrLf & "Klasör: " & klasor, _
        IIf(Len(Hata) > 0, vbExclamation, vbInformation), "AKSORA  |  TÜM DEPOLARI AKTAR"
    If ok > 0 Then AKSORA_KLASOR_AC klasor
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    Hata = Hata & vbCrLf & metin
    Resume Cikis
End Sub

' Klasor Windows Gezgini'nde acilir.
Public Sub AKSORA_KLASOR_AC(ByVal klasor As String)
    On Error Resume Next
    Shell "explorer.exe """ & klasor & """", vbNormalFocus
End Sub

Public Sub AKSORA_CIKTI_AL()
    Dim ws As Worksheet, ev As Boolean, sc As Boolean, no As Long, metin As String, cvp As VbMsgBoxResult
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ws = ActiveSheet
    mSayimExcel = False
    If T_CiktiTur(ws.Name) = 1 Then
        cvp = MsgBox("Sayým listesi nasýl hazýrlansýn?" & vbCrLf & vbCrLf & _
            "EVET  =  EXCEL (önerilen)" & vbCrLf & _
            "SAYILAN miktarlarý bilgisayarda girin; FARK kendiliðinden hesaplanýr. Sonra yazdýrýp imzalatýn." & vbCrLf & vbCrLf & _
            "HAYIR  =  PDF" & vbCrLf & "Boþ liste; sahada elle doldurmak için.", _
            vbQuestion + vbYesNoCancel, "AKSORA  |  SAYIM LÝSTESÝ")
        If cvp = vbCancel Then Exit Sub
        mSayimExcel = (cvp = vbYes)
    End If
    ev = application.EnableEvents: sc = application.ScreenUpdating
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Cursor = xlWait
    On Error Resume Next
    Select Case T_CiktiTur(ws.Name)
        Case 1: T_CiktiSayim ws
        Case 2: T_CiktiListe ws
        Case 3: T_CiktiGorunum ws
    End Select
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    application.PrintCommunication = True
    application.Cursor = xlDefault
    application.EnableEvents = ev: application.ScreenUpdating = True
    If mSayimExcel And no = 0 Then
        ' Sayim formu acik kalir (kullanici doldurur); AKSORA'ya donuste ayni sayfa.
        mSayimExcel = False
        If Len(mExcelSonuc) > 0 Then application.StatusBar = "Sayým formu masaüstüne kaydedildi: " & mExcelSonuc
        Exit Sub
    End If
    mSayimExcel = False
    ' Gecici kitap kapaninca (olaylar kapaliyken) AKSORA'nin uygulama modu kendiliginden donmuyordu.
    ThisWorkbook.Activate
    ws.Activate
    UYGULAMA_MODU_AC
    AKSORA_BIRIM_AKTIF_GORUNUM
    On Error GoTo 0
    If no <> 0 Then MsgBox "Çýktý hazýrlanamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

' Stok sayim listesi (kullanicinin SAP sayim formu).
Private Sub T_CiktiSayim(ByVal ws As Worksheet)
    Dim cM As Long, cT As Long, cP As Long, cQ As Long, cB As Long, cs As Long, son As Long, r As Long, n As Long
    Dim kaynak As Variant, veri() As Variant, Cikis() As Variant, gor As Range, ar As Range, i As Long, j As Long, k As Long
    Dim parti As String, mk As Variant, seriVar As Boolean, depo As String, ust As String, tarih As Variant
    Dim adet() As Double, x As Long, tum As Object, sec As Object, kk As Variant, gorV As Variant, gor1 As Boolean
    Dim depoAd As String, tarihMetin As String
    If T_Stok(ws) Then
        cM = 7: cT = 8: cP = 6: cQ = 9: cB = 10: cs = 0
    Else
        cM = 5: cT = 6: cP = 9: cQ = 7: cB = 8: cs = 10
    End If
    son = AKSORA_SON_SATIR(ws, cM)
    ' Gorunur satirlar tek seferde (A-Z siralamada depo filtresi binlerce parca uretir).
    ' Toplu aktarimda filtre yerine tek depo (mDepoFiltre) alinir.
    If son >= 7 And Len(mDepoFiltre) = 0 Then gorV = AKSORA_GORUNUR(ws, 7, son, IIf(T_Stok(ws), 12, 14))
    If son >= 7 And (IsArray(gorV) Or Len(mDepoFiltre) > 0) Then
        kaynak = ws.Range(ws.Cells(7, 1), ws.Cells(son, 12)).Value2
        ' 1 UY, 2 depo yeri tanimi, 3 malzeme, 4 tanim, 5 parti, 6 birim, 7 seri, 8 depo kodu
        ReDim veri(1 To son - 6, 1 To 8): ReDim adet(1 To son - 6)
        For i = 1 To son - 6
            If Len(mDepoFiltre) > 0 Then
                gor1 = (UCase$(T_CiktiMetin(kaynak(i, 2))) = mDepoFiltre)
            Else
                gor1 = (gorV(i) = 1)
            End If
            If gor1 Then
                If Len(T_CiktiMetin(kaynak(i, cM))) > 0 Then
                    parti = T_CiktiMetin(kaynak(i, cP))
                    If T_CiktiDahil(parti, kaynak(i, 4), kaynak(i, cT)) Then
                        n = n + 1
                        veri(n, 1) = T_CiktiMetin(kaynak(i, 1))
                        veri(n, 2) = T_CiktiMetin(kaynak(i, 3))
                        veri(n, 3) = T_CiktiMetin(kaynak(i, cM))
                        veri(n, 4) = T_CiktiMetin(kaynak(i, cT))
                        veri(n, 5) = parti
                        veri(n, 6) = T_CiktiMetin(kaynak(i, cB))
                        veri(n, 8) = T_CiktiMetin(kaynak(i, 2))
                        mk = kaynak(i, cQ)
                        If Not IsError(mk) Then
                            If IsNumeric(mk) And Len(CStr(mk)) > 0 Then adet(n) = CDbl(mk)
                        End If
                        If cs > 0 Then
                            veri(n, 7) = T_CiktiMetin(kaynak(i, cs))
                            If Len(veri(n, 7)) > 0 Then seriVar = True
                        End If
                    End If
                End If
            End If
        Next i
    End If
    If n = 0 Then Err.Raise vbObjectError + 9601, , "Çýktý alýnacak stok satýrý yok (HURDA ve ÇIKMA/BEDELSÝZ partiler alýnmaz; ÇIKMA/BDSZ trafo, hücre, pano ve direk alýnýr)."
    ' Baslikta depo: ciktiya giren depolarin tanimlari; sayfadaki tum depolar ise TUMU.
    Set tum = CreateObject("Scripting.Dictionary"): tum.CompareMode = vbTextCompare
    Set sec = CreateObject("Scripting.Dictionary"): sec.CompareMode = vbTextCompare
    For i = 1 To UBound(kaynak, 1)
        If Len(T_CiktiMetin(kaynak(i, cM))) > 0 Then
            If T_CiktiDahil(T_CiktiMetin(kaynak(i, cP)), kaynak(i, 4), kaynak(i, cT)) Then tum(T_CiktiMetin(kaynak(i, 2))) = True
        End If
    Next i
    For i = 1 To n
        If Not sec.Exists(veri(i, 8)) Then sec(veri(i, 8)) = veri(i, 2)
    Next i
    If sec.Count >= tum.Count And Len(mDepoFiltre) = 0 Then
        depo = "TÜMÜ"
    Else
        depo = vbNullString
        For Each kk In sec.keys
            depo = depo & IIf(Len(depo) > 0, ", ", "") & IIf(Len(CStr(sec(kk))) > 0, CStr(sec(kk)), CStr(kk))
        Next kk
        If Len(depo) > 110 Then depo = Left$(depo, 107) & "..."
    End If
    ' Seri numarali stoklarda (sayac vb.) seri numarasi sutunu eklenir.
    k = IIf(seriVar, 10, 9)
    ReDim Cikis(1 To n, 1 To k)
    For i = 1 To n
        Cikis(i, 1) = veri(i, 1): Cikis(i, 2) = veri(i, 8): Cikis(i, 3) = veri(i, 2)
        Cikis(i, 4) = veri(i, 3): Cikis(i, 5) = veri(i, 4)
        x = 6
        If seriVar Then Cikis(i, 6) = veri(i, 7): x = 7
        Cikis(i, x) = veri(i, 5)
        Cikis(i, x + 1) = T_CiktiMiktar(adet(i), CStr(veri(i, 6)))
    Next i
    ust = T_SayfaBaslik(ws.Name) & "  |  " & Trim$(CStr(ws.Range("A5").Value2)) & "  |  Depo: " & depo
    tarih = ws.Range("C2").Value
    tarihMetin = Format$(Date, "dd.mm.yyyy")
    If Not IsError(tarih) Then
        If IsDate(tarih) Then
            ust = ust & "  |  Stok tarihi: " & Format$(CDate(tarih), "dd.mm.yyyy hh:nn")
            tarihMetin = Format$(CDate(tarih), "dd.mm.yyyy")
        End If
    End If
    If mExcelAktar Then
        ' Dosya adi depo adi: tek aktarimda masaustune "<depo> - <sayfa> - <tarih>", toplu aktarimda klasore "<depo>".
        depoAd = depo
        If depoAd = "TÜMÜ" Then depoAd = T_IlAdi(ws) & " Tüm Depolar"
        If mExcelToplu Then
            depoAd = AKSORA_DOSYA_ADI(depoAd)
            If mTopluAdlar Is Nothing Then Set mTopluAdlar = CreateObject("Scripting.Dictionary")
            If mTopluAdlar.Exists(UCase$(depoAd)) Then depoAd = depoAd & " (" & mDepoFiltre & ")"
            mTopluAdlar(UCase$(depoAd)) = True
            mExcelYol = mExcelKlasor & application.PathSeparator & depoAd & ".xlsx"
        Else
            mExcelYol = AKSORA_MASAUSTU() & application.PathSeparator & _
                AKSORA_DOSYA_ADI(depoAd & " - " & T_SayfaKisa(ws.Name) & " - " & tarihMetin) & ".xlsx"
        End If
        ' Excel: miktar sayi, birim ayri sutun; FARK = SAYILAN - miktar (SAYILAN girilince).
        k = IIf(seriVar, 11, 10)
        ReDim Cikis(1 To n, 1 To k)
        For i = 1 To n
            Cikis(i, 1) = veri(i, 1): Cikis(i, 2) = veri(i, 8): Cikis(i, 3) = veri(i, 2)
            Cikis(i, 4) = veri(i, 3): Cikis(i, 5) = veri(i, 4)
            x = 6
            If seriVar Then Cikis(i, 6) = veri(i, 7): x = 7
            Cikis(i, x) = veri(i, 5)
            Cikis(i, x + 1) = adet(i)
            Cikis(i, x + 2) = veri(i, 6)
        Next i
        If seriVar Then
            T_ExcelYaz Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Seri numarasý", "Parti", _
                "Tahditsiz klnb.", "Birim", "SAYILAN", "FARK"), Cikis, n, Array(11, 8, 18, 13, 46, 18, 9, 14, 8, 14, 12), 8, ust, depo
        Else
            T_ExcelYaz Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Parti", _
                "Tahditsiz klnb.", "Birim", "SAYILAN", "FARK"), Cikis, n, Array(11, 8, 18, 13, 46, 9, 14, 8, 14, 12), 7, ust, depo
        End If
        Exit Sub
    End If
    If mSayimExcel Then
        depoAd = depo
        If depoAd = "TÜMÜ" Then depoAd = T_IlAdi(ws) & " Tüm Depolar"
        mExcelYol = AKSORA_MASAUSTU() & application.PathSeparator & _
            AKSORA_DOSYA_ADI(depoAd & " - SAYIM - " & T_SayfaKisa(ws.Name) & " - " & tarihMetin) & ".xlsx"
        k = IIf(seriVar, 12, 11)
        ReDim Cikis(1 To n, 1 To k)
        For i = 1 To n
            Cikis(i, 1) = veri(i, 1): Cikis(i, 2) = veri(i, 8): Cikis(i, 3) = veri(i, 2)
            Cikis(i, 4) = veri(i, 3): Cikis(i, 5) = veri(i, 4)
            x = 6
            If seriVar Then Cikis(i, 6) = veri(i, 7): x = 7
            Cikis(i, x) = veri(i, 5)
            Cikis(i, x + 1) = adet(i)
            Cikis(i, x + 2) = veri(i, 6)
        Next i
        mExcelKapat = False
        On Error GoTo SayimHata
        If seriVar Then
            T_SayimExcelYaz Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Seri numarasý", "Parti", _
                "Tahditsiz klnb.", "Birim", "SAYILAN", "FARK", "AÇIKLAMA"), Cikis, n, _
                Array(9.89, 7, 14.66, 11, 34, 16, 7.5, 11, 6.5, 14, 12, 14), 8, ust
        Else
            T_SayimExcelYaz Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Parti", _
                "Tahditsiz klnb.", "Birim", "SAYILAN", "FARK", "AÇIKLAMA"), Cikis, n, _
                Array(9.89, 7, 14.66, 11, 40.55, 7.5, 11, 6.5, 15, 13, 22), 7, ust
        End If
        mExcelYol = vbNullString: mSayimKilit = vbNullString
        Exit Sub
    End If
    If seriVar Then
        T_CiktiYaz ws.Name, Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Seri numarasý", "Parti", _
            "Tahditsiz klnb.", "SAYILAN", "FARK"), Cikis, n, Array(9.89, 7, 14.66, 11, 40.55, 16, 7.5, 13.5, 22, 20), _
            Array("@", "@", "@", "@", "@", "@", "@", "@", "@", "@"), _
            Array(xlCenter, xlCenter, xlLeft, xlCenter, xlLeft, xlCenter, xlCenter, xlRight, xlLeft, xlLeft), 24, True, ust, Array(5, 4, 2)
    Else
        T_CiktiYaz ws.Name, Array("Üretim yeri", "Depo", "Depo yeri tanýmý", "Malzeme", "Malzeme kýsa metni", "Parti", _
            "Tahditsiz klnb.", "SAYILAN", "FARK"), Cikis, n, Array(9.89, 7, 14.66, 11, 40.55, 7.5, 13.5, 28, 26), _
            Array("@", "@", "@", "@", "@", "@", "@", "@", "@"), _
            Array(xlCenter, xlCenter, xlLeft, xlCenter, xlLeft, xlCenter, xlRight, xlLeft, xlLeft), 24, True, ust, Array(5, 4, 2)
    End If
    Exit Sub
SayimHata:
    x = Err.Number: depoAd = Err.Description
    mExcelYol = vbNullString: mSayimKilit = vbNullString
    On Error GoTo 0
    Err.Raise x, , depoAd
End Sub

' Excel sayim formu: PDF sayim listesiyle ayni duzen (A4 yatay, baslik, kase/imza bandi, sayfa no) ama
' SAYILAN ve ACIKLAMA bilgisayarda doldurulur; FARK = SAYILAN - stok kendiliginden. Stok sutunlari kilitli.
' 1. satir baslik, 2. satir AKSORA, 3. satir ilerleme ozeti, 4. satir sutun basliklari (her sayfada), 5+ veri.
Private Sub T_SayimExcelYaz(ByVal bas As Variant, ByRef veri() As Variant, ByVal n As Long, ByVal gen As Variant, _
    ByVal mk As Long, ByVal ust As String)
    Dim wb As Workbook, c As Worksheet, k As Long, j As Long, r As Range, alan As Range, son As Long
    Dim rS As Range, rF As Range, rM As Range, fc As FormatCondition, sA As String, fA As String, mA As String
    k = UBound(bas) - LBound(bas) + 1
    son = n + 4
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set c = wb.Worksheets(1)
    On Error Resume Next
    c.Name = "SAYIM"
    On Error GoTo 0
    c.Cells.Font.Name = "Aptos": c.Cells.Font.Size = 10: c.Cells.Font.Color = RGB(0, 0, 0)
    c.Range("A1").Value2 = "SAYIM LÝSTESÝ  |  " & ust
    c.Range("A1").Font.bold = True: c.Range("A1").Font.Size = 12
    c.Range("A2").Value2 = "Hazýrlama: " & Format$(Now, "dd.mm.yyyy hh:nn") & "  |  " & n & " kalem  |  Sarý hücrelere sayýlan miktarý girin  |  AKSORA"
    c.Range("A2").Font.Size = 9: c.Range("A2").Font.Color = RGB(89, 89, 89)
    For j = 1 To k
        c.Columns(j).ColumnWidth = gen(LBound(gen) + j - 1)
        c.Cells(4, j).Value2 = bas(LBound(bas) + j - 1)
        If j < mk Or j = mk + 1 Or j = mk + 4 Then c.Range(c.Cells(5, j), c.Cells(son, j)).NumberFormat = "@"
    Next j
    For j = 1 To n
        If T_SadeSayi(veri(j, 1)) Then veri(j, 1) = CDbl(veri(j, 1))
        If T_SadeSayi(veri(j, 4)) Then veri(j, 4) = CDbl(veri(j, 4))
        If IsNumeric(veri(j, mk)) Then veri(j, mk) = Round(CDbl(veri(j, mk)), 3)
    Next j
    c.Range("A5").Resize(n, k).Value2 = veri
    Set r = c.Range(c.Cells(5, 1), c.Cells(son, k))
    If n > 1 Then
        r.Sort Key1:=r.Columns(5), Order1:=xlAscending, Key2:=r.Columns(4), Order2:=xlAscending, _
            Key3:=r.Columns(2), Order3:=xlAscending, Header:=xlNo, MatchCase:=False, Orientation:=xlTopToBottom
    End If
    Set rM = c.Range(c.Cells(5, mk), c.Cells(son, mk))
    Set rS = c.Range(c.Cells(5, mk + 2), c.Cells(son, mk + 2))
    Set rF = c.Range(c.Cells(5, mk + 3), c.Cells(son, mk + 3))
    mA = rM.Address: sA = rS.Address: fA = rF.Address
    rS.ClearContents
    rF.FormulaR1C1 = "=IF(RC[-1]="""","""",ROUND(RC[-1]-RC[-3],3))"
    ' Miktarlar Genel bicim: tam sayida virgul yok, kusurat varsa virgulle (Excel'e aktar ile ayni).
    ' Kosullu bicim yalniz sabit sayiyla (formul kullanilmaz: Turkce / Ingilizce Excel'de ayni calisir).
    rM.NumberFormat = "General": rS.NumberFormat = "General": rF.NumberFormat = "General"
    Set fc = rF.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="0")
    fc.Font.Color = RGB(192, 0, 0): fc.Font.bold = True
    Set fc = rF.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="0")
    fc.Font.Color = RGB(0, 112, 60): fc.Font.bold = True
    ' Giris hucreleri: ekranda acik sari (baskida siyah-beyaz), yalniz 0 veya pozitif sayi.
    With c.Range(c.Cells(5, mk + 2), c.Cells(son, mk + 2))
        .Interior.Color = RGB(255, 247, 204)
        .Validation.Delete
        .Validation.Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="0"
        .Validation.ErrorTitle = "AKSORA": .Validation.ErrorMessage = "Sayýlan miktar 0 veya pozitif bir sayý olmalýdýr."
        .Validation.InputTitle = "SAYILAN": .Validation.InputMessage = "Depoda sayýlan miktarý girin."
    End With
    c.Range(c.Cells(5, mk + 4), c.Cells(son, mk + 4)).Interior.Color = RGB(255, 251, 230)
    c.Range("A3").Formula = "=""Girilen: ""&COUNT(" & sA & ")&"" / " & n & " kalem   |   Farklý çýkan: ""&SUMPRODUCT((" & sA & "<>"""")*(" & fA & "<>0))&"" kalem"""
    c.Range("A3").Font.Size = 9: c.Range("A3").Font.bold = True: c.Range("A3").Font.Color = RGB(31, 78, 121)
    Set alan = c.Range(c.Cells(4, 1), c.Cells(son, k))
    With alan
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
    End With
    With c.Range(c.Cells(4, 1), c.Cells(4, k))
        .Interior.Color = RGB(217, 217, 217): .Font.bold = True
        .HorizontalAlignment = xlCenter: .WrapText = True
    End With
    c.Rows(4).RowHeight = 30
    c.Range(c.Cells(5, 1), c.Cells(son, 1)).EntireRow.RowHeight = 22
    c.Range(c.Cells(5, 1), c.Cells(son, 4)).HorizontalAlignment = xlCenter
    c.Range(c.Cells(5, 3), c.Cells(son, 3)).HorizontalAlignment = xlLeft
    c.Range(c.Cells(5, mk - 1), c.Cells(son, mk - 1)).HorizontalAlignment = xlCenter
    If mk = 8 Then c.Range(c.Cells(5, 6), c.Cells(son, 6)).HorizontalAlignment = xlCenter
    c.Range(c.Cells(5, mk), c.Cells(son, mk)).HorizontalAlignment = xlRight
    c.Range(c.Cells(5, mk + 1), c.Cells(son, mk + 1)).HorizontalAlignment = xlCenter
    c.Range(c.Cells(5, mk + 2), c.Cells(son, mk + 3)).HorizontalAlignment = xlRight
    c.Range(c.Cells(5, mk + 2), c.Cells(son, mk + 3)).Font.bold = True
    c.Range(c.Cells(5, mk + 4), c.Cells(son, mk + 4)).HorizontalAlignment = xlLeft
    alan.AutoFilter
    ' Kilit (AKSORA imzasiyla birlikte): baslik satirlari, stok sutunlari ve FARK; serbest: SAYILAN, ACIKLAMA.
    mSayimKilit = application.Union(c.Range("A3").Resize(2, k), c.Range(c.Cells(5, 1), c.Cells(son, mk + 1)), rF).Address
    On Error Resume Next
    application.PrintCommunication = False
    With c.PageSetup
        .PrintArea = alan.Address
        .PrintTitleRows = "$4:$4"
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .BlackAndWhite = True
    End With
    T_CiktiSayfa c.PageSetup, ust, True
    application.PrintCommunication = True
    c.PageSetup.LeftFooter = "&""Aptos""&7AKSORA  •  Çýktý: " & Format$(Now, "dd.mm.yyyy hh:nn")
    On Error GoTo 0
    T_ExcelBitir wb, c, 5
    mSayimKilit = vbNullString
    On Error Resume Next
    c.Cells(5, mk + 2).Select
End Sub

Private Function T_CiktiMiktar(ByVal x As Double, ByVal birim As String) As String
    If x = Int(x) Then
        T_CiktiMiktar = AKSORA_SAYI_METNI(x, "#,##0")
    Else
        T_CiktiMiktar = AKSORA_SAYI_METNI(x, "#,##0.###")
    End If
    T_CiktiMiktar = Trim$(T_CiktiMiktar & " " & birim)
End Function

' Arama ve karsilastirma: ekrandaki tablo (filtreli satirlar) aynen, renksiz.
Private Sub T_CiktiListe(ByVal ws As Worksheet)
    Dim hdr As Long, c1 As Long, c2 As Long, son As Long, j As Long, k As Long, n As Long, r As Long, i As Long
    Dim kol() As Long, bas() As Variant, gen() As Variant, fmt() As Variant, hiz() As Variant
    Dim kaynak As Variant, veri() As Variant, gorV As Variant, bos As Boolean, ust As String, kars As Boolean
    kars = (InStr(AKFIX_NORMAL(ws.Name), "KARSILASTIRMA") > 0)
    If ws.AutoFilterMode Then
        hdr = ws.AutoFilter.Range.Row: c1 = ws.AutoFilter.Range.Column
        c2 = c1 + ws.AutoFilter.Range.Columns.Count - 1
    Else
        hdr = IIf(kars, 15, 12): c1 = 1: c2 = 16
    End If
    ReDim kol(1 To c2 - c1 + 1)
    For j = c1 To c2
        If Not ws.Columns(j).Hidden And Len(Trim$(CStr(ws.Cells(hdr, j).Value2))) > 0 Then k = k + 1: kol(k) = j
    Next j
    If k = 0 Then Err.Raise vbObjectError + 9602, , "Tablo bulunamadý."
    For j = 1 To k
        r = AKSORA_SON_SATIR(ws, kol(j))
        If r > son Then son = r
    Next j
    If son > hdr Then gorV = AKSORA_GORUNUR(ws, hdr + 1, son, kol(k))
    If IsArray(gorV) Then
        kaynak = ws.Range(ws.Cells(hdr + 1, 1), ws.Cells(son, kol(k))).Value2
        ReDim veri(1 To son - hdr, 1 To k)
        For i = 1 To son - hdr
            If gorV(i) = 1 Then
                bos = True
                For j = 1 To k
                    If IsError(kaynak(i, kol(j))) Then
                        veri(n + 1, j) = "#HATA"
                    Else
                        veri(n + 1, j) = kaynak(i, kol(j))
                    End If
                    If Len(Trim$(CStr(veri(n + 1, j)))) > 0 Then bos = False
                Next j
                If Not bos Then n = n + 1
            End If
        Next i
    End If
    If n = 0 Then Err.Raise vbObjectError + 9603, , "Çýktý alýnacak satýr yok."
    ReDim bas(0 To k - 1): ReDim gen(0 To k - 1): ReDim fmt(0 To k - 1): ReDim hiz(0 To k - 1)
    For j = 1 To k
        bas(j - 1) = Trim$(CStr(ws.Cells(hdr, kol(j)).Value2))
        gen(j - 1) = ws.Columns(kol(j)).ColumnWidth
        fmt(j - 1) = ws.Cells(hdr + 1, kol(j)).NumberFormat
        If IsNull(fmt(j - 1)) Then fmt(j - 1) = "General"
        ' Ekrandaki secim oku (metin + dolgu + ok) ciktiya tasinmaz.
        If Left$(CStr(fmt(j - 1)), 2) = "@*" Then fmt(j - 1) = "@"
        hiz(j - 1) = ws.Cells(hdr + 1, kol(j)).HorizontalAlignment
        If IsNull(hiz(j - 1)) Then hiz(j - 1) = xlGeneral
    Next j
    ust = Trim$(CStr(ws.Range("A1").Value2))
    If Len(Trim$(CStr(ws.Range("A3").Value2))) > 0 Then ust = ust & "  |  " & Trim$(CStr(ws.Range("A3").Value2))
    If kars Then ust = ust & "  |  " & Trim$(CStr(ws.Range("B6").Value2)) & " - " & Trim$(CStr(ws.Range("I6").Value2))
    T_CiktiYaz ws.Name, bas, veri, n, gen, fmt, hiz, 18, kars, ust
End Sub

' Rapor ve diger sayfalar: sayfanin kendisi tek sayfa genisliginde (dugmeler ve listeler basilmaz).
Private Sub T_CiktiGorunum(ByVal ws As Worksheet)
    Dim s As Shape, sagX As Double, altY As Double, sonK As Long, sonS As Long, j As Long, r As Long, dosya As String
    For Each s In ws.Shapes
        If s.Visible = msoTrue Then
            If s.Name <> "btnCiktiAl" And s.Name <> "btnAnaPanelDon" Then
                If s.Left + s.Width > sagX Then sagX = s.Left + s.Width
                If s.top + s.Height > altY Then altY = s.top + s.Height
            End If
        End If
    Next s
    For j = 1 To 30
        If Not ws.Columns(j).Hidden Then
            If application.WorksheetFunction.CountA(ws.Columns(j)) > 0 Then sonK = j
            If ws.Columns(j).Left < sagX - 1 Then If j > sonK Then sonK = j
            r = AKSORA_SON_SATIR(ws, j)
            If r > sonS And r < 5000 Then sonS = r
        End If
    Next j
    r = 1
    Do While ws.Rows(r).top + ws.Rows(r).Height < altY And r < 5000
        r = r + 1
    Loop
    If r > sonS Then sonS = r
    If sonK < 1 Then sonK = 1
    If sonS < 1 Then sonS = 1
    On Error Resume Next
    application.PrintCommunication = False
    With ws.PageSetup
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(sonS, sonK)).Address
        .PrintTitleRows = vbNullString
        T_CiktiSayfa ws.PageSetup, Trim$(Replace(ws.Name, "_", " ")), False
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .BlackAndWhite = False
    End With
    application.PrintCommunication = True
    On Error GoTo 0
    dosya = T_CiktiDosya(ws.Name)
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=dosya, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=True
End Sub

' Ortak sayfa duzeni: A4 yatay, dar kenar, altta kucuk "Cikti" ve "Sayfa".
' Ortak sayfa duzeni (ilk tasarim): A4 yatay, dar kenar, ust ortada baslik.
' imza = True: alt bilgide kase/imza bandi (kullanicinin cizimi) resim olarak: dikey cizgiler arasinda
' "ILGILI DEPO SORUMLUSU/LARI" ve "KONTROL EDEN SORUMLU/LAR"; solda kucuk Cikti, sagda kucuk Sayfa.
' Alt kenar ilk tasarima yakin tutulur (sayfa basina satir sayisi azalmaz).
Private Sub T_CiktiSayfa(ByVal ps As PageSetup, ByVal ust As String, ByVal imza As Boolean)
    Dim resim As String
    On Error Resume Next
    ps.PaperSize = xlPaperA4
    ps.Orientation = xlLandscape
    ps.LeftMargin = application.CentimetersToPoints(1): ps.RightMargin = application.CentimetersToPoints(1)
    ps.TopMargin = application.CentimetersToPoints(1.6)
    ps.HeaderMargin = application.CentimetersToPoints(0.6)
    ps.CenterHorizontally = True
    ps.CenterHeader = "&""Aptos""&10&B" & Replace(ust, "&", "&&")
    ps.LeftHeader = vbNullString: ps.RightHeader = vbNullString
    ps.LeftFooter = "&""Aptos""&7Çýktý: " & Format$(Now, "dd.mm.yyyy hh:nn")
    ps.RightFooter = "&""Aptos""&7Sayfa &P / &N"
    ps.CenterFooter = vbNullString
    ps.FooterMargin = application.CentimetersToPoints(0.6)
    ps.BottomMargin = application.CentimetersToPoints(1.4)
    If imza Then
        application.PrintCommunication = True
        resim = T_CiktiImzaResmi()
        If Len(resim) > 0 Then
            ps.CenterFooterPicture.Filename = resim
            ps.CenterFooterPicture.LockAspectRatio = msoFalse
            ps.CenterFooterPicture.Width = application.CentimetersToPoints(27.7)
            ps.CenterFooterPicture.Height = application.CentimetersToPoints(1.3)
            ps.CenterFooter = "&G"
            ps.FooterMargin = application.CentimetersToPoints(0.25)
            ps.BottomMargin = application.CentimetersToPoints(1.65)
        End If
    End If
End Sub

' Kase/imza bandi (seffaf zeminli PNG, 27,7 x 1,3 cm, 300 dpi; yazilar Cikti/Sayfa boyutunda) kodun icinde; gecici klasore bir kez yazilir.
Private Function T_CiktiImzaResmi() As String
    Dim s As String, yol As String, b() As Byte, d As Object, e As Object, f As Integer, i As Long, p As String
    On Error GoTo Yok
    yol = Environ$("TEMP")
    If Len(yol) = 0 Then yol = AKSORA_KAYIT_KLASORU()
    yol = yol & application.PathSeparator & "AKSORA_IMZA_BANDI_V3.png"
    If Len(Dir$(yol)) > 0 Then T_CiktiImzaResmi = yol: Exit Function
    ' Resim (base64) kitabin gizli adlarinda (_AKS_IMZA_001...); kod metninde tutulmaz:
    ' buyuk rastgele metin Excel kaydinda modul kaynagini bozuyordu.
    For i = 1 To 999
        p = vbNullString
        On Error Resume Next
        p = ThisWorkbook.names("_AKS_IMZA_" & Format$(i, "000")).RefersTo
        On Error GoTo Yok
        If Len(p) < 4 Then Exit For
        s = s & Mid$(p, 3, Len(p) - 3)
    Next i
    If Len(s) = 0 Then GoTo Yok
    Set d = CreateObject("MSXML2.DOMDocument")
    Set e = d.createElement("b")
    e.DataType = "bin.base64": e.Text = s
    b = e.nodeTypedValue
    f = FreeFile
    Open yol For Binary Access Write As #f
    Put #f, 1, b
    Close #f
    T_CiktiImzaResmi = yol
    Exit Function
Yok:
    On Error Resume Next
    Close #f
End Function

' Gecici (gorunmez) kitapta tablo kurulur ve PDF olarak acilir. Tum sutunlar tek sayfa genisliginde.
Private Sub T_CiktiYaz(ByVal kaynakAd As String, ByVal bas As Variant, ByRef veri() As Variant, ByVal n As Long, _
    ByVal gen As Variant, ByVal fmt As Variant, ByVal hiz As Variant, ByVal satirH As Double, _
    ByVal imza As Boolean, ByVal ust As String, Optional ByVal sira As Variant)
    Dim wb As Workbook, c As Worksheet, k As Long, j As Long, r As Range
    Dim dosya As String, alan As Range, no As Long, metin As String
    k = UBound(bas) - LBound(bas) + 1
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    On Error GoTo Hata
    wb.Windows(1).Visible = False
    Set c = wb.Worksheets(1)
    c.Name = "CIKTI"
    c.Cells.Font.Name = "Aptos": c.Cells.Font.Size = 10: c.Cells.Font.Color = RGB(0, 0, 0)
    For j = 1 To k
        c.Columns(j).ColumnWidth = gen(LBound(gen) + j - 1)
        With c.Range(c.Cells(2, j), c.Cells(n + 1, j))
            .NumberFormat = fmt(LBound(fmt) + j - 1)
            .HorizontalAlignment = hiz(LBound(hiz) + j - 1)
        End With
        c.Cells(1, j).Value2 = bas(LBound(bas) + j - 1)
    Next j
    c.Range("A2").Resize(n, k).Value2 = veri
    ' Sayim listesi malzeme adina gore A-Z (sonra malzeme kodu, depo).
    If Not IsMissing(sira) And n > 1 Then
        Set r = c.Range(c.Cells(2, 1), c.Cells(n + 1, k))
        r.Sort Key1:=r.Columns(sira(0)), Order1:=xlAscending, Key2:=r.Columns(sira(1)), Order2:=xlAscending, _
            Key3:=r.Columns(sira(2)), Order3:=xlAscending, Header:=xlNo, MatchCase:=False, Orientation:=xlTopToBottom
    End If
    Set alan = c.Range(c.Cells(1, 1), c.Cells(n + 1, k))
    With alan
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Font.Color = RGB(0, 0, 0): .Interior.Pattern = xlNone
    End With
    With c.Range(c.Cells(1, 1), c.Cells(1, k))
        .Interior.Color = RGB(217, 217, 217): .Font.bold = True
        .HorizontalAlignment = xlCenter: .WrapText = True
    End With
    c.Rows(1).RowHeight = 30
    c.Range(c.Cells(2, 1), c.Cells(n + 1, 1)).EntireRow.RowHeight = satirH
    application.PrintCommunication = False
    With c.PageSetup
        .PrintArea = alan.Address
        .PrintTitleRows = "$1:$1"
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .BlackAndWhite = True
    End With
    T_CiktiSayfa c.PageSetup, ust, imza
    application.PrintCommunication = True
    dosya = T_CiktiDosya(kaynakAd)
    c.ExportAsFixedFormat Type:=xlTypePDF, Filename:=dosya, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=True
    wb.Close SaveChanges:=False
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    application.PrintCommunication = True
    wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise no, , metin
End Sub

' Yeni (gorunur, kaydedilmemis) kitapta tablo: 1. satir baslik, 2. satir hazirlama tarihi, 4. satir sutun basliklari.
' Satirlar malzeme adina gore A-Z (sonra malzeme kodu, depo). mk = miktar sutunu.
Private Sub T_ExcelYaz(ByVal bas As Variant, ByRef veri() As Variant, ByVal n As Long, ByVal gen As Variant, _
    ByVal mk As Long, ByVal ust As String, ByVal depo As String)
    Dim wb As Workbook, c As Worksheet, k As Long, j As Long, r As Range, alan As Range, ad As String, x As Variant
    k = UBound(bas) - LBound(bas) + 1
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set c = wb.Worksheets(1)
    ad = Left$(depo, 28)
    For Each x In Array("/", "\", ":", "*", "?", "[", "]")
        ad = Replace(ad, CStr(x), "-")
    Next x
    On Error Resume Next
    c.Name = IIf(Len(ad) > 0, ad, "STOK")
    On Error GoTo 0
    c.Cells.Font.Name = "Aptos": c.Cells.Font.Size = 10
    c.Range("A1").Value2 = ust
    c.Range("A1").Font.bold = True: c.Range("A1").Font.Size = 12
    c.Range("A2").Value2 = "Hazýrlama: " & Format$(Now, "dd.mm.yyyy hh:nn") & "  |  " & n & " kalem  |  AKSORA"
    c.Range("A2").Font.Size = 9: c.Range("A2").Font.Color = RGB(89, 89, 89)
    For j = 1 To k
        c.Columns(j).ColumnWidth = gen(LBound(gen) + j - 1)
        c.Cells(4, j).Value2 = bas(LBound(bas) + j - 1)
        ' Uretim yeri ve malzeme kodu: sade rakamlar sayi olarak yazilir (yesil uyari cikmaz); bastaki sifirli
        ' veya uzun kodlar metin kalir (sutun metin bicimli; sayiya donusmez, kod bozulmaz).
        If j < mk Or j = mk + 1 Then
            c.Range(c.Cells(5, j), c.Cells(n + 4, j)).NumberFormat = "@"
        End If
    Next j
    For j = 1 To n
        If T_SadeSayi(veri(j, 1)) Then veri(j, 1) = CDbl(veri(j, 1))
        If T_SadeSayi(veri(j, 4)) Then veri(j, 4) = CDbl(veri(j, 4))
        If IsNumeric(veri(j, mk)) Then veri(j, mk) = Round(CDbl(veri(j, mk)), 3)
    Next j
    c.Range("A5").Resize(n, k).Value2 = veri
    Set r = c.Range(c.Cells(5, 1), c.Cells(n + 4, k))
    If n > 1 Then
        r.Sort Key1:=r.Columns(5), Order1:=xlAscending, Key2:=r.Columns(4), Order2:=xlAscending, _
            Key3:=r.Columns(2), Order3:=xlAscending, Header:=xlNo, MatchCase:=False, Orientation:=xlTopToBottom
    End If
    ' Miktar: binlik ayraci yok; kusurat varsa virgulle (Genel bicim).
    c.Range(c.Cells(5, mk), c.Cells(n + 4, mk)).NumberFormat = "General"
    c.Range(c.Cells(5, mk + 3), c.Cells(n + 4, mk + 3)).FormulaR1C1 = "=IF(RC[-1]="""","""",RC[-1]-RC[-3])"
    c.Range(c.Cells(5, mk + 2), c.Cells(n + 4, mk + 3)).NumberFormat = "General"
    c.Range(c.Cells(5, mk), c.Cells(n + 4, mk)).HorizontalAlignment = xlRight
    Set alan = c.Range(c.Cells(4, 1), c.Cells(n + 4, k))
    With alan
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
    End With
    With c.Range(c.Cells(4, 1), c.Cells(4, k))
        .Interior.Color = RGB(217, 217, 217): .Font.bold = True
        .HorizontalAlignment = xlCenter: .WrapText = True
    End With
    c.Rows(4).RowHeight = 30
    c.Range(c.Cells(5, 1), c.Cells(n + 4, 4)).HorizontalAlignment = xlCenter
    c.Range(c.Cells(5, 3), c.Cells(n + 4, 3)).HorizontalAlignment = xlLeft
    c.Range(c.Cells(5, mk - 1), c.Cells(n + 4, mk - 1)).HorizontalAlignment = xlCenter
    c.Range(c.Cells(5, mk + 1), c.Cells(n + 4, mk + 1)).HorizontalAlignment = xlCenter
    alan.AutoFilter
    On Error Resume Next
    application.PrintCommunication = False
    With c.PageSetup
        .PrintArea = alan.Address
        .PrintTitleRows = "$4:$4"
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
    End With
    T_CiktiSayfa c.PageSetup, ust, False
    application.PrintCommunication = True
    On Error GoTo 0
    T_ExcelBitir wb, c, 5
End Sub

' Yeni kitap: basliklar dondurulur, masaustune / klasore kaydedilir (mExcelYol); toplu aktarimda kapatilir,
' tek aktarimda normal Excel gorunumunde acik kalir.
Private Sub T_ExcelBitir(ByVal wb As Workbook, ByVal c As Worksheet, ByVal ilkSatir As Long)
    T_AksoraImza wb
    wb.Windows(1).Visible = True
    wb.Activate
    c.Activate
    On Error Resume Next
    With wb.Windows(1)
        .DisplayHeadings = True: .DisplayGridlines = True: .DisplayWorkbookTabs = True
        .DisplayHorizontalScrollBar = True: .DisplayVerticalScrollBar = True
        .ScrollRow = 1: .ScrollColumn = 1
        .FreezePanes = False
        c.Cells(ilkSatir, 1).Select
        .FreezePanes = True
        .Zoom = 100
    End With
    On Error GoTo 0
    mExcelSonuc = vbNullString
    If Len(mExcelYol) > 0 Then mExcelSonuc = T_Kaydet(wb, mExcelYol)
    If mExcelKapat Then
        wb.Close SaveChanges:=False
        ' Kitap kapaninca AKSORA penceresi uygulama moduna doner (olaylar kapali olabilir).
        On Error Resume Next
        If ActiveWorkbook Is ThisWorkbook Then UYGULAMA_MODU_AC
        AKSORA_UYG_TEKRAR_PLANLA
        On Error GoTo 0
        Exit Sub
    End If
    ' Yeni kitap normal Excel gorunumunde (serit, formul cubugu, sistem ayraclari); AKSORA penceresine dokunulmaz.
    ' Pencere gecisleri izlenir: AKSORA'ya donulunce uygulama modu yeniden acilir.
    On Error Resume Next
    CallByName ThisWorkbook, "AKSORA_UYG_IZLE", VbMethod
    AKSORA_EXCEL_GORUNUM
    On Error GoTo 0
    application.ScreenUpdating = True
End Sub

' Kitap .xlsx olarak kaydedilir; ayni adli dosya acik / kilitliyse "(2)", "(3)" ... denenir. Donus: kaydedilen yol.
Private Function T_Kaydet(ByVal wb As Workbook, ByVal yol As String) As String
    Dim da As Boolean, i As Long, deneme As String, kok As String
    da = application.DisplayAlerts: application.DisplayAlerts = False
    kok = Left$(yol, Len(yol) - 5)
    deneme = yol
    On Error Resume Next
    For i = 1 To 20
        Err.Clear
        wb.SaveAs Filename:=deneme, FileFormat:=51
        If Err.Number = 0 Then T_Kaydet = deneme: Exit For
        deneme = kok & " (" & (i + 1) & ").xlsx"
    Next i
    On Error GoTo 0
    application.DisplayAlerts = da
End Function

' Kullanicinin masaustu klasoru (OneDrive yonlendirmesi dahil).
Public Function AKSORA_MASAUSTU() As String
    On Error Resume Next
    AKSORA_MASAUSTU = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    If Len(AKSORA_MASAUSTU) = 0 Then AKSORA_MASAUSTU = Environ$("USERPROFILE") & application.PathSeparator & "Desktop"
    If Not CreateObject("Scripting.FileSystemObject").FolderExists(AKSORA_MASAUSTU) Then AKSORA_MASAUSTU = AKSORA_KAYIT_KLASORU()
End Function

' Dosya / klasor adinda kullanilamayan karakterler cikarilir.
Public Function AKSORA_DOSYA_ADI(ByVal s As String) As String
    Dim x As Variant
    For Each x In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbLf, vbCr)
        s = Replace(s, CStr(x), "-")
    Next x
    s = Trim$(s)
    Do While Right$(s, 1) = "." And Len(s) > 0
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 90 Then s = Trim$(Left$(s, 90))
    If Len(s) = 0 Then s = "AKSORA"
    AKSORA_DOSYA_ADI = s
End Function

' Klasor yoksa olusturulur. Donus: basarili mi.
Public Function AKSORA_KLASOR_HAZIRLA(ByVal yol As String) As Boolean
    Dim fso As Object
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(yol) Then fso.CreateFolder yol
    AKSORA_KLASOR_HAZIRLA = fso.FolderExists(yol)
End Function

' Excel'e aktarilan tablo icin genel kitap (demontaj eksikleri vb.): 1. satir baslik, 2. satir bilgi, 4. satir sutunlar.
' bicim: sutun bicimleri ("@", "General", "0", "#,##0.00 ""TL"""); hiza: xlLeft / xlCenter / xlRight; sira: A-Z sutunlari.
' Altin kural: tutar sutunlari her zaman binlik nokta, kurus virgul ve sonda TL (TL'siz tutar bicimi verilse de eklenir).
' Donus: kaydedilen dosya yolu.
Public Function AKSORA_EXCEL_TABLO(ByVal bas As Variant, ByRef veri() As Variant, ByVal n As Long, ByVal gen As Variant, _
    ByVal bicim As Variant, ByVal hiza As Variant, ByVal ust As String, ByVal bilgi As String, ByVal sayfaAd As String, _
    ByVal yol As String, ByVal kapat As Boolean, ByVal sira As Variant) As String
    Dim wb As Workbook
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    AKSORA_EXCEL_SAYFA wb.Worksheets(1), bas, veri, n, gen, bicim, hiza, ust, bilgi, sayfaAd, sira
    mExcelYol = yol: mExcelKapat = kapat
    T_ExcelBitir wb, wb.Worksheets(1), 5
    AKSORA_EXCEL_TABLO = mExcelSonuc
    mExcelYol = vbNullString: mExcelKapat = False
End Function

' Verilen sayfaya Excel tablosu: 1. satir baslik, 2. satir bilgi, 4. satir sutunlar, 5. satirdan veri.
Public Sub AKSORA_EXCEL_SAYFA(ByVal c As Worksheet, ByVal bas As Variant, ByRef veri() As Variant, ByVal n As Long, _
    ByVal gen As Variant, ByVal bicim As Variant, ByVal hiza As Variant, ByVal ust As String, ByVal bilgi As String, _
    ByVal sayfaAd As String, ByVal sira As Variant)
    Dim k As Long, j As Long, r As Range, alan As Range, i As Long
    k = UBound(bas) - LBound(bas) + 1
    On Error Resume Next
    c.Name = Left$(AKSORA_DOSYA_ADI(Replace(Replace(sayfaAd, "[", "("), "]", ")")), 31)
    On Error GoTo 0
    c.Cells.Font.Name = "Aptos": c.Cells.Font.Size = 10
    c.Range("A1").Value2 = ust
    c.Range("A1").Font.bold = True: c.Range("A1").Font.Size = 12
    c.Range("A2").Value2 = "Hazýrlama: " & Format$(Now, "dd.mm.yyyy hh:nn") & "  |  " & n & " kalem" & _
        IIf(Len(bilgi) > 0, "  |  " & bilgi, "") & "  |  AKSORA"
    c.Range("A2").Font.Size = 9: c.Range("A2").Font.Color = RGB(89, 89, 89)
    For j = 1 To k
        c.Columns(j).ColumnWidth = gen(LBound(gen) + j - 1)
        c.Cells(4, j).Value2 = bas(LBound(bas) + j - 1)
        ' "0" (kod) sutunu metin bicimli yazilir; sade rakamlar asagida sayiya cevrilir (bastaki sifir korunur).
        c.Range(c.Cells(5, j), c.Cells(n + 4, j)).NumberFormat = T_ExcelBicim(CStr(bicim(LBound(bicim) + j - 1)))
        c.Range(c.Cells(5, j), c.Cells(n + 4, j)).HorizontalAlignment = hiza(LBound(hiza) + j - 1)
        If bicim(LBound(bicim) + j - 1) <> "@" Then
            For i = 1 To n
                If T_SadeSayi(veri(i, j)) Then veri(i, j) = CDbl(veri(i, j))
            Next i
        End If
    Next j
    c.Range("A5").Resize(n, k).Value2 = veri
    Set r = c.Range(c.Cells(5, 1), c.Cells(n + 4, k))
    If n > 1 And IsArray(sira) Then
        r.Sort Key1:=r.Columns(sira(0)), Order1:=xlAscending, Key2:=r.Columns(sira(1)), Order2:=xlAscending, _
            Key3:=r.Columns(sira(2)), Order3:=xlAscending, Header:=xlNo, MatchCase:=False, Orientation:=xlTopToBottom
    End If
    Set alan = c.Range(c.Cells(4, 1), c.Cells(n + 4, k))
    With alan
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
    End With
    With c.Range(c.Cells(4, 1), c.Cells(4, k))
        .Interior.Color = RGB(217, 217, 217): .Font.bold = True
        .HorizontalAlignment = xlCenter: .WrapText = True
    End With
    c.Rows(4).RowHeight = 30
    alan.AutoFilter
    On Error Resume Next
    application.PrintCommunication = False
    With c.PageSetup
        .PrintArea = alan.Address
        .PrintTitleRows = "$4:$4"
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
    End With
    T_CiktiSayfa c.PageSetup, ust, False
    application.PrintCommunication = True
    On Error GoTo 0
End Sub

' Cok sayfali kitap: her sayfada basliklar dondurulur, ilk sayfa acik kaydedilir (masaustu). Donus: kaydedilen yol.
Public Function AKSORA_EXCEL_BITIR(ByVal wb As Workbook, ByVal yol As String, ByVal kapat As Boolean) As String
    Dim i As Long
    wb.Windows(1).Visible = True
    wb.Activate
    On Error Resume Next
    For i = wb.Worksheets.Count To 2 Step -1
        wb.Worksheets(i).Activate
        With wb.Windows(1)
            .ScrollRow = 1: .ScrollColumn = 1
            .FreezePanes = False
            wb.Worksheets(i).Cells(5, 1).Select
            .FreezePanes = True
            .Zoom = 100
        End With
    Next i
    On Error GoTo 0
    mExcelYol = yol: mExcelKapat = kapat
    T_ExcelBitir wb, wb.Worksheets(1), 5
    AKSORA_EXCEL_BITIR = mExcelSonuc
    mExcelYol = vbNullString: mExcelKapat = False
End Function

' Excel sutun bicimi: kod sutunu ("0") metin yazilir (bastaki sifir korunur); tutar bicimi daima TL ile biter.
Private Function T_ExcelBicim(ByVal b As String) As String
    If b = "0" Then T_ExcelBicim = "@": Exit Function
    If InStr(b, "0.00") > 0 And InStr(b, "TL") = 0 Then b = b & " ""TL"""
    T_ExcelBicim = b
End Function

' Sayfa basligi (cikti / Excel): birim adiyla, "I_" / "M_" / "Y_" onekleri olmadan.
Private Function T_SayfaBaslik(ByVal ad As String) As String
    Select Case Left$(ad, 2)
        Case "I_": T_SayfaBaslik = "ÝLÇE YÖNETÝM  |  " & Replace(Mid$(ad, 3), "_", " ")
        Case "S_": T_SayfaBaslik = "ÞEBEKE  |  " & Replace(Mid$(ad, 3), "_", " ")
        Case "M_": T_SayfaBaslik = "MÜÞTERÝ  |  " & Replace(Mid$(ad, 3), "_", " ")
        Case "Y_": T_SayfaBaslik = "YATIRIM  |  " & Replace(Mid$(ad, 3), "_", " ")
        Case Else: T_SayfaBaslik = Replace(ad, "_", " ")
    End Select
End Function

' Dosya adi icin kisa sayfa adi: "Ýlçe BÝRLEÞÝK STOK", "Müþteri CDP STOK" ...
Private Function T_SayfaKisa(ByVal ad As String) As String
    Select Case Left$(ad, 2)
        Case "I_": T_SayfaKisa = "Ýlçe " & Replace(Mid$(ad, 3), "_", " ")
        Case "S_": T_SayfaKisa = "Þebeke " & Replace(Mid$(ad, 3), "_", " ")
        Case "M_": T_SayfaKisa = "Müþteri " & Replace(Mid$(ad, 3), "_", " ")
        Case "Y_": T_SayfaKisa = "Yatýrým " & Replace(Mid$(ad, 3), "_", " ")
        Case Else: T_SayfaKisa = Replace(ad, "_", " ")
    End Select
End Function

' Il adi (sayfanin A5 hucresi: "Artvin Ýl Müdürlüðü" -> "Artvin").
Private Function T_IlAdi(ByVal ws As Worksheet) As String
    Dim t As String
    t = Trim$(CStr(ws.Range("A5").Value2))
    If InStr(t, " ") > 0 Then t = Left$(t, InStr(t, " ") - 1)
    If Len(t) = 0 Then t = "AKSORA"
    T_IlAdi = t
End Function

' Tum depolari ayri dosyaya aktarma: ilce ve musteri birimlerinin stok sayfalari.
Private Function T_TopluSayfa(ByVal ad As String) As Boolean
    If Right$(ad, 5) <> "_STOK" Then Exit Function
    T_TopluSayfa = (Left$(ad, 2) = "I_" Or Left$(ad, 2) = "M_" Or Left$(ad, 2) = "S_")
End Function

' Yalniz rakamdan olusan, 0 ile baslamayan, 15 haneyi gecmeyen metin sayiya cevrilebilir.
Private Function T_SadeSayi(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Then Exit Function
    s = CStr(v)
    If Len(s) = 0 Or Len(s) > 15 Or Left$(s, 1) = "0" Then Exit Function
    T_SadeSayi = Not (s Like "*[!0-9]*")
End Function

Private Function T_CiktiDosya(ByVal ad As String) As String
    Dim k As String, x As Variant
    k = Environ$("TEMP")
    If Len(k) = 0 Then k = AKSORA_KAYIT_KLASORU()
    ad = AKFIX_NORMAL(ad)
    For Each x In Array(" ", "/", "\", ":", "*", "?", """", "<", ">", "|")
        ad = Replace(ad, CStr(x), "_")
    Next x
    T_CiktiDosya = k & application.PathSeparator & "AKSORA_" & ad & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".pdf"
End Function

Private Function T_CiktiMetin(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    T_CiktiMetin = Trim$(CStr(v))
End Function

' HURDA ve CIKMA/BEDELSIZ (CIKMA/BDSZ) partiler sayima girmez.
' Cikti / Excel'e aktar satiri: HURDA hic alinmaz; CIKMA/BDSZ yalniz trafo, hucre, pano ve direkte alinir.
Private Function T_CiktiDahil(ByVal parti As String, ByVal malGrubu As Variant, ByVal tanim As Variant) As Boolean
    Dim t As String
    If Not T_CiktiDisi(parti) Then T_CiktiDahil = True: Exit Function
    t = UCase$(parti)
    If InStr(t, "HURDA") > 0 Then Exit Function
    T_CiktiDahil = T_CikmaKritik(T_CiktiMetin(malGrubu), T_CiktiMetin(tanim))
End Function

' Trafo (M0340), hucre (M0314), pano (M0327), direk (M0308); mal grubu yoksa tanimin basi.
Private Function T_CikmaKritik(ByVal mg As String, ByVal tn As String) As Boolean
    mg = UCase$(Trim$(mg)): tn = UCase$(Trim$(tn))
    If Left$(tn, 6) = "IPTAL." Then tn = Trim$(Mid$(tn, 7))
    Select Case True
        Case Left$(mg, 5) = "M0340", Left$(mg, 5) = "M0314", Left$(mg, 5) = "M0327", Left$(mg, 5) = "M0308"
            T_CikmaKritik = True
        Case Len(mg) > 0
            T_CikmaKritik = False
        Case Left$(tn, 6) = "TRAFO ", Left$(tn, 6) = "HUCRE ", Left$(tn, 5) = "PANO ", Left$(tn, 6) = "DIREK "
            T_CikmaKritik = True
    End Select
End Function

Private Function T_CiktiDisi(ByVal parti As String) As Boolean
    Dim t As String, x As Variant
    t = UCase$(parti)
    For Each x In Array(" ", "_", "-", ".", "/")
        t = Replace(t, CStr(x), vbNullString)
    Next x
    t = Replace(Replace(t, "Ç", "C"), "Ý", "I")
    T_CiktiDisi = (InStr(t, "HURDA") > 0 Or InStr(t, "CIKMA") > 0 Or InStr(t, "BDSZ") > 0 Or InStr(t, "BEDELSIZ") > 0)
End Function

' AKSORA imzasi (butun Excel'e aktar ciktilari): baslik ve "AKSORA" satiri (1-2) kilitli, sayfa altinda AKSORA,
' dosya ozelliklerinde ve gizli imza sayfasinda uretim kaydi. Veriler serbest: filtre, siralama, bicim, satir ekle/sil calisir.
' Butun AKSORA sayfalarinin ekran goruntusu (katalog / destek icin): her sayfa ekranda gorundugu alanla JPG olarak
' masaustunde tek klasore kaydedilir. Gizli sayfalar gecici gosterilir, sonra eski haline doner; kayit sayfalari (_) alinmaz.
' Calistirma: Alt+F8 > AKSORA_EKRAN_GORUNTULERI.
Public Sub AKSORA_EKRAN_GORUNTULERI()
    Dim ws As Worksheet, bas As Worksheet, klasor As String, n As Long, top As Long, i As Long, j As Long, hata As String
    Dim rg As Range, tmp As Workbook, ch As ChartObject, yol As String, gor As XlSheetVisibility, ev As Boolean, ac As Boolean
    Dim ad() As String, an() As Double, tmpS As String, tmpD As Double, grup As String, k As Long
    If MsgBox("AKSORA'nýn bütün sayfalarýnýn ekran görüntüsü alýnacak (birim birim sýrayla, JPG)." & vbCrLf & _
        "Dosyalar masaüstünde tek klasöre kaydedilir. Devam edilsin mi?", vbQuestion + vbYesNo, "AKSORA | EKRAN GÖRÜNTÜLERÝ") <> vbYes Then Exit Sub
    Set bas = ActiveSheet
    klasor = AKSORA_MASAUSTU() & application.PathSeparator & AKSORA_DOSYA_ADI("AKSORA Ekran Goruntuleri " & Format$(Now, "yyyy-mm-dd hh.nn"))
    If Not AKSORA_KLASOR_HAZIRLA(klasor) Then MsgBox "Klasör oluþturulamadý: " & klasor, vbExclamation, "AKSORA": Exit Sub
    ' Sira: birim secimi, Malzeme, Yatirim, Musteri, Ilce, Admin; her birimde il secimi, ana panel, sonra sekme sirasi.
    For Each ws In ThisWorkbook.Worksheets
        If T_EkranAlinir(ws) Then
            top = top + 1
            ReDim Preserve ad(1 To top): ReDim Preserve an(1 To top)
            ad(top) = ws.Name: an(top) = T_EkranSira(ws.Name) * 1000# + ws.Index
        End If
    Next ws
    If top = 0 Then Exit Sub
    For i = 1 To top - 1
        For j = i + 1 To top
            If an(j) < an(i) Then
                tmpD = an(i): an(i) = an(j): an(j) = tmpD
                tmpS = ad(i): ad(i) = ad(j): ad(j) = tmpS
            End If
        Next j
    Next i
    ev = application.EnableEvents
    application.EnableEvents = False
    ac = AKSORA_BEKLE_AC("AKSORA  |  EKRAN GÖRÜNTÜLERÝ", "Sayfalar hazýrlanýyor...", 0.02)
    Set tmp = Workbooks.Add(xlWBATWorksheet)
    ThisWorkbook.Activate
    For i = 1 To top
        ' Dil bagimsiz sayfa bulma (Turkce I); bulunamayan sayfa atlanir, dongu hata penceresiyle durmaz.
        Set ws = AKSORA_SAYFA(ad(i))
        If ws Is Nothing Then GoTo Sonraki
        ' Grup = birim sirasi (T_EkranSira); listede olmayan grup Null donmez (Sebeke eklenince 94 Invalid use of Null veriyordu).
        k = Int(an(i) / 10000#)
        If k >= 0 And k <= 6 Then
            grup = Choose(k + 1, "0 GIRIS", "1 MALZEME", "2 SEBEKE", "3 YATIRIM", "4 MUSTERI", "5 ILCE", "6 ADMIN")
        Else
            grup = "9 DIGER"
        End If
        If ac Then AKSORA_BEKLE_ILERLE 0.02 + 0.96 * i / top, i & " / " & top & "  •  " & ws.Name
        yol = vbNullString
        On Error Resume Next
        Err.Clear
        gor = ws.Visible
        If gor <> xlSheetVisible Then ws.Visible = xlSheetVisible
        ws.Activate
        application.ScreenUpdating = True
        ' Sayfa acilisindaki duzen (yakinlastirma, rapor bolumlerinin yerlesimi) olay kapali oldugu icin burada calistirilir.
        If Left$(ws.Name, 2) = "Y_" Or Left$(ws.Name, 2) = "I_" Or Left$(ws.Name, 2) = "S_" Then
            AKSORA_YATIRIM_GORUNUM ws
        ElseIf Left$(ws.Name, 2) <> "M_" Then
            AKSORA_EKRAN_SIGDIR ws
        ElseIf AKSORA_STOK_V2_SAYFA(ws) Then
            ' Musteri stok sayfalari ekran goruntusunde de yeni stok gorunumuyle (arama, depo cipleri) alinir.
            AKSORA_STOK_V2 ws
        End If
        Err.Clear
        ' Duzen yordami baska sayfaya gecirdiyse (panel yenileme vb.) sayfaya geri donulur.
        If Not (ActiveSheet Is ws) Then ws.Activate
        DoEvents
        ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
        Set rg = Nothing
        Set rg = T_EkranAlan(ws)
        If rg Is Nothing Then Set rg = ws.Range(ws.Cells(1, 1), ws.Cells(ActiveWindow.VisibleRange.Row + ActiveWindow.VisibleRange.Rows.Count - 1, ActiveWindow.VisibleRange.Column + ActiveWindow.VisibleRange.Columns.Count - 1))
        Err.Clear
        rg.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
        If Err.Number <> 0 Then
            Err.Clear
            Set rg = ws.Range(ws.Cells(1, 1), ws.Cells(ActiveWindow.VisibleRange.Row + ActiveWindow.VisibleRange.Rows.Count - 1, ActiveWindow.VisibleRange.Column + ActiveWindow.VisibleRange.Columns.Count - 1))
            rg.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
        End If
        If Err.Number = 0 Then
            yol = klasor & application.PathSeparator & Format$(i, "000") & " - " & grup & " - " & AKSORA_DOSYA_ADI(ws.Name) & ".jpg"
            tmp.Activate
            Set ch = tmp.Worksheets(1).ChartObjects.Add(0, 0, rg.Width, rg.Height)
            ch.Activate
            ch.Chart.Paste
            ch.Chart.Export Filename:=yol, FilterName:="JPG"
            ch.Delete
            ThisWorkbook.Activate
        End If
        If Err.Number <> 0 Or Len(yol) = 0 Then
            hata = hata & IIf(Len(hata) > 0, ", ", "") & ws.Name
        ElseIf Len(Dir$(yol)) = 0 Then
            hata = hata & IIf(Len(hata) > 0, ", ", "") & ws.Name
        Else
            n = n + 1
        End If
        If gor <> xlSheetVisible Then ws.Visible = gor
        Err.Clear
        On Error GoTo 0
        ' Sayfa duzeni olaylari acmis olabilir: sonraki sayfa olay calistirmadan acilir.
        application.EnableEvents = False
Sonraki:
    Next i
    On Error Resume Next
    application.CutCopyMode = False
    tmp.Close SaveChanges:=False
    ThisWorkbook.Activate
    bas.Activate
    On Error GoTo 0
    application.EnableEvents = ev
    If ac Then AKSORA_BEKLE_KAPAT
    MsgBox n & " sayfanýn ekran görüntüsü kaydedildi:" & vbCrLf & klasor & _
        IIf(Len(hata) > 0, vbCrLf & vbCrLf & "Alýnamayan: " & Left$(hata, 500), ""), vbInformation, "AKSORA | EKRAN GÖRÜNTÜLERÝ"
End Sub

' Ekran goruntusu sirasi: grup x 10 + birim ici sira (il secimi 0, ana panel 1, diger sayfalar 2).
Private Function T_EkranSira(ByVal ad As String) As Long
    Dim g As Long, k As Long
    k = 2
    Select Case True
        Case ad = "BIRIM SECIM": g = 0: k = 0
        Case ad = "ADMIN PANEL": g = 6
        Case ad = "SEBEKE IL SECIM": g = 2: k = 0
        Case ad = "YATIRIM IL SECIM": g = 3: k = 0
        Case ad = "MUSTERI IL SECIM": g = 4: k = 0
        Case ad = "ILCE IL SECIM": g = 5: k = 0
        Case Left$(ad, 2) = "S_": g = 2
        Case AKFIX_NORMAL(ad) = "IHTIYAC_BUL": g = 2
        Case Left$(ad, 2) = "Y_": g = 3
        Case Left$(ad, 2) = "M_": g = 4
        Case Left$(ad, 2) = "I_": g = 5
        Case ad = "KAPAK": g = 1: k = 0
        Case Else: g = 1
    End Select
    If k = 2 And InStr(1, ad, "ANA PANEL", vbTextCompare) > 0 Then k = 1
    T_EkranSira = g * 10 + k
End Function

' Ekran goruntusu alinacak sayfa: kayit sayfalari (_) ve "Islem ekranlari hazirlaniyor" yer tutucu birim sayfalari haric.
Private Function T_EkranAlinir(ByVal ws As Worksheet) As Boolean
    Dim s As Shape
    If Left$(ws.Name, 1) = "_" Then Exit Function
    If ws.Name = "YATIRIM PANEL" Or ws.Name = "MUSTERI PANEL" Then Exit Function
    On Error Resume Next
    Set s = ws.Shapes("PANEL_DURUM")
    On Error GoTo 0
    T_EkranAlinir = (s Is Nothing)
End Function

' Goruntu alani: A1'den ekran genisligine kadar (sagdaki gizli veri sutunlari alinmaz). Stok listeleri ve arama sayfalarinda
' ilk ekran; ADMIN PANEL sonuna kadar (en fazla 400 satir); diger panel, rapor ve analiz sayfalari en fazla 150 satir.
' Korumali sayfada Find calismadigi icin son dolu satir satir satir sayilir; bir seklin hatasi alani bozmaz.
Private Function T_EkranAlan(ByVal ws As Worksheet) As Range
    Dim vr As Range, sonC As Long, sonR As Long, ilkR As Long, s As Shape, r As Long, sinirX As Double, ust As Long, sinir As Long
    Set vr = ActiveWindow.VisibleRange
    sonC = vr.Column + vr.Columns.Count - 1
    sonR = vr.Row + vr.Rows.Count - 1
    ilkR = sonR
    If InStr(1, ws.Name, "_STOK", vbTextCompare) = 0 And ws.Name <> "STOKLAR" And InStr(1, ws.Name, "MALZEME_ARA", vbTextCompare) = 0 Then
        If ws.Name = "ADMIN PANEL" Then sinir = 400 Else sinir = 150
        On Error Resume Next
        ust = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        If ust > sinir Then ust = sinir
        For r = ust To sonR + 1 Step -1
            If application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, sonC))) > 0 Then sonR = r: Exit For
        Next r
        sinirX = ws.Cells(1, sonC + 1).Left
        For Each s In ws.Shapes
            r = 0
            If s.Visible And s.Left < sinirX Then r = s.BottomRightCell.Row
            If r > sonR Then sonR = r
        Next s
        Err.Clear
        On Error GoTo 0
        If sonR > sinir Then sonR = application.Max(sinir, ilkR)
    End If
    Set T_EkranAlan = ws.Range(ws.Cells(1, 1), ws.Cells(sonR, sonC))
End Function

' Diger birimlerin Excel ciktilari icin ayni AKSORA imzasi.
Public Sub AKSORA_IMZA_UYGULA(ByVal wb As Workbook)
    T_AksoraImza wb
End Sub

Private Sub T_AksoraImza(ByVal wb As Workbook)
    Dim ws As Worksheet, im As Worksheet, kim As String, no As String, metin As String, pc As Boolean
    On Error Resume Next
    kim = Environ$("USERNAME"): If Len(kim) = 0 Then kim = application.UserName
    Randomize
    no = Format$(Now, "yyyymmddhhnnss") & "-" & Format$(Int(Rnd() * 900000) + 100000, "000000")
    metin = "Bu dosya AKSORA ile üretilmiþtir. Tarih: " & Format$(Now, "dd.mm.yyyy hh:nn") & "  •  Kullanýcý: " & kim & "  •  Ýmza: " & no
    pc = application.PrintCommunication
    application.PrintCommunication = True
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            If Len(CStr(ws.Range("A1").Value2)) > 0 Then
                If InStr(1, CStr(ws.Range("A2").Value2), "AKSORA", vbTextCompare) = 0 Then
                    If Len(CStr(ws.Range("A2").Value2)) = 0 Then ws.Range("A2").Value2 = "AKSORA" Else ws.Range("A2").Value2 = CStr(ws.Range("A2").Value2) & "  |  AKSORA"
                End If
                ws.Range("A2").Value2 = Replace(CStr(ws.Range("A2").Value2), "|  AKSORA", "|  AKSORA ile hazýrlanmýþtýr")
                If InStr(1, ws.PageSetup.CenterFooter, "&G", vbTextCompare) = 0 Then
                    ws.PageSetup.CenterFooter = "&8AKSORA ile hazýrlanmýþtýr"
                End If
                ws.Unprotect T_IMZA_SIFRE
                ws.Cells.Locked = False
                ws.Rows("1:2").Locked = True
                If Len(mSayimKilit) > 0 And ws.Name = "SAYIM" Then ws.Range(mSayimKilit).Locked = True
                ws.Protect Password:=T_IMZA_SIFRE, DrawingObjects:=False, Contents:=True, Scenarios:=False, _
                    AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True, AllowInsertingRows:=True, _
                    AllowInsertingColumns:=True, AllowDeletingRows:=True, AllowDeletingColumns:=False, AllowSorting:=True, _
                    AllowFiltering:=True, AllowUsingPivotTables:=True
                ws.EnableSelection = xlNoRestrictions
            End If
        End If
    Next ws
    application.PrintCommunication = pc
    wb.BuiltinDocumentProperties("Author").Value = "AKSORA"
    wb.BuiltinDocumentProperties("Company").Value = "AKSORA"
    wb.BuiltinDocumentProperties("Comments").Value = metin
    wb.CustomDocumentProperties("AKSORA_IMZA").Delete
    wb.CustomDocumentProperties.Add Name:="AKSORA_IMZA", LinkToContent:=False, Type:=msoPropertyTypeString, Value:=no & " | " & kim
    Set im = Nothing
    Set im = wb.Worksheets("AKSORA_IMZA")
    If im Is Nothing Then
        Set im = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        im.Name = "AKSORA_IMZA"
    End If
    im.Range("A1").Value2 = metin
    im.Range("A2").Value2 = "Kaynak: " & ThisWorkbook.Name
    im.Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

' Excel'e aktar sonrasi AKSORA'ya donuste kullanici ayni sayfada kalir (aktarim sirasinda etkin sayfa degisse bile).
Public Sub AKSORA_DONUS_KAYDET(Optional ByVal zorla As Boolean = False)
    On Error Resume Next
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Sub
    If zorla Or Len(mDonusSayfa) = 0 Then mDonusSayfa = ActiveSheet.Name
End Sub

Public Sub AKSORA_DONUS_UYGULA()
    Dim ws As Worksheet, ev As Boolean, ad As String
    If Len(mDonusSayfa) = 0 Then Exit Sub
    ad = mDonusSayfa: mDonusSayfa = vbNullString
    On Error Resume Next
    If Not (ActiveWorkbook Is ThisWorkbook) Then mDonusSayfa = ad: Exit Sub
    If ActiveSheet.Name = ad Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(ad)
    If ws Is Nothing Then Exit Sub
    If ws.Visible <> xlSheetVisible Then Exit Sub
    ev = application.EnableEvents
    application.EnableEvents = False
    ws.Activate
    application.EnableEvents = ev
    AKSORA_BIRIM_AKTIF_GORUNUM
End Sub
