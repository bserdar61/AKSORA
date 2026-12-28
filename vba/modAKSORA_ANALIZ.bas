Attribute VB_Name = "modAKSORA_ANALIZ"
Option Explicit

' Malzeme Stok birimi analizleri: ATIL STOK, SATINALMA KONTROLU, KRITIK STOK (modAKSORA_BIRIM'den ayrildi; buyuk modul riski).
' Ortak yardimcilar (Y_*, ADM_*, I_* ) modAKSORA_BIRIM'de Public.
Private Const ADM As String = "ADMIN PANEL"
Private Const SA_KAYIT As String = "_SATINALMA"
Private Const SA_SAYFA As String = "SATINALMA_KONTROL"
Private Const SA_ETIKET As String = "AKSORA_SATINALMA_V1"
Private Const KS_SAYFA As String = "KRITIK_STOK"
Private Const KS_ETIKET As String = "AKSORA_KRITIK_V1"
Private Const ATIL_SAYFA As String = "ATIL_STOK"
Private Const ATIL_KAYIT As String = "_ATIL"
Private Const ATIL_ETIKET As String = "AKSORA_ATIL_V1"
Private Declare PtrSafe Function ADMW_CoRegisterMessageFilter Lib "ole32" Alias "CoRegisterMessageFilter" (ByVal lFilterIn As LongPtr, ByRef lPreviousFilter As LongPtr) As Long
' Analiz onbellegi: ayni islem icinde (sayfa / Excel / Yonetim Merkezi) stok ve atil hesabi bir kez yapilir.
' Yalniz AN_ONB_AC .. AN_ONB_KAPAT arasinda ve en fazla 120 sn gecerli (hata ile acik kalsa da bayat veri kullanilmaz).
Private mOnbDerinlik As Long
Private mOnbZaman As Double
Private mOnbTum As Object
Private mOnbHes As Collection
Private mOnbBilgi As Variant
' SAP kullanici tarih bicimi: oturum Id -> "DMY." / "MDY/" / ... ; ATIL_TARIH okuma sirasi (bos: gun-ay).
Private mSapTarih As Object
Private mTarihSira As String
Private Const AN_ESKI_GUN As Long = 7
Private Const TR_SAYFA As String = "TRANSFER_LISTESI"
Private mAdmIsler As Collection
Private Const TR_ETIKET As String = "AKSORA_TRANSFER_V1"
Private Const IH_SAYFA As String = "ÝHTÝYAÇ_BUL"
Private Const IH_ETIKET As String = "AKSORA_IHTIYAC_V1"
Private Const IH_SATIR1 As Long = 13
Private Const IH_KALEM As Long = 20
Private Const IH_MAKS_MALZEME As Long = 25
Private Const IH_MAKS_DETAY As Long = 80
Private Const SK_SAYFA As String = "SAP_KONTROL"
Private Const SK_ETIKET As String = "AKSORA_SAPK_V1"
Private Const SK_YOLDA As String = "_SAPK_YOLDA"
Private Const SK_REZERV As String = "_SAPK_REZERV"
Private Const IR_SAYFA As String = "IRSALIYE"
Private Const IR_ETIKET As String = "AKSORA_IRS_V1"
Private mSkRezerv As Variant
Private Declare PtrSafe Function ATIL_OpenClipboard Lib "user32" Alias "OpenClipboard" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ATIL_EmptyClipboard Lib "user32" Alias "EmptyClipboard" () As Long
Private Declare PtrSafe Function ATIL_CloseClipboard Lib "user32" Alias "CloseClipboard" () As Long
Private Declare PtrSafe Function ATIL_SetClipboardData Lib "user32" Alias "SetClipboardData" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function ATIL_GlobalAlloc Lib "kernel32" Alias "GlobalAlloc" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function ATIL_GlobalLock Lib "kernel32" Alias "GlobalLock" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function ATIL_GlobalUnlock Lib "kernel32" Alias "GlobalUnlock" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function ATIL_GlobalFree Lib "kernel32" Alias "GlobalFree" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub ATIL_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal hedef As LongPtr, ByVal kaynak As LongPtr, ByVal adet As LongPtr)
Private Declare PtrSafe Sub ATIL_Sleep Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
Private mAtilKart As Boolean
Private mAtilBas As Double
Private mAtilSon As Double
Private mAtilMetin As String
Private mAtilYuk As Object
Private mAtilEski As Boolean

'==========================================================
' ATIL STOK (Malzeme Stok Birimi)
' Atil (uretim yeri bazinda): eldeki stok FIFO ile girislere dagitilir (en yeni giris once kalir);
' 24 aydan eski giristen kalan kisim ATIL, 21-24 ay "3 AY KALDI", 18-21 ay "6 AY KALDI".
' Giris: 101/105/501/561 ve uretim yerleri arasi transferin alan tarafi (iptalleriyle). Ayni uretim yerindeki
' depo transferi (311) yasi sifirlamaz; yuklenici sarfi stogu azaltir, kalan eski stok atil kalir.
' Kapsam: illerin CDP ve EPP D001-D999, K001-K999 ve yuklenici depolari (uretim yeri toplami);
'         HURDA ve CIKMA/BDSZ partiler haric.
' SAP (MB51, /ATIL duzeni) arada bir okunur; sayac SAP'siz isler. Sonraki stok verilerinde artis yeni giris katmani olur.
' _ATIL (ATIL2): 1. satir etiket / okuma tarihleri (D1 CDP, E1 EPP), 2. satir basliklar, 3. satirdan:
'   sistem | UY | malzeme | girisler (yyyymmdd=miktar;...) | 24-60 ay onceki son giris | son 6 ay sarf | son sarf |
'   SAP okumasindaki stok | son karsilastirilan stok | son karsilastirilan stok verisinin tarihi
'==========================================================
Private Function ATIL_IL_BUYUK(ByVal il As String) As String
    Select Case il
        Case "ARTVIN": ATIL_IL_BUYUK = "ARTVÝN"
        Case "GUMUSHANE": ATIL_IL_BUYUK = "GÜMÜÞHANE"
        Case "GIRESUN": ATIL_IL_BUYUK = "GÝRESUN"
        Case "RIZE": ATIL_IL_BUYUK = "RÝZE"
        Case Else: ATIL_IL_BUYUK = il
    End Select
End Function

Private Function ATIL_SISTEM(ByVal uy As String) As String
    Select Case Left$(uy, 3)
        Case "715": ATIL_SISTEM = "CDP"
        Case "705": ATIL_SISTEM = "EPP"
    End Select
End Function

Public Function ATIL_TESIS_IL(ByVal uy As String) As String
    Dim il As Variant
    For Each il In ADM_ILLER()
        If AKSORA_IL_TESIS(CStr(il), "CDP") = uy Or AKSORA_IL_TESIS(CStr(il), "EPP") = uy Then ATIL_TESIS_IL = CStr(il): Exit Function
    Next il
End Function

' D001-D999 ve K001-K999
Private Function ATIL_DEPO_MI(ByVal depo As String) As Boolean
    depo = UCase$(Trim$(depo))
    If Len(depo) <> 4 Then Exit Function
    If Left$(depo, 1) <> "D" And Left$(depo, 1) <> "K" Then Exit Function
    If Not (Mid$(depo, 2) Like "###") Then Exit Function
    ATIL_DEPO_MI = (Mid$(depo, 2) <> "000")
End Function

Private Function ATIL_PARTI_DISI(ByVal parti As String) As Boolean
    Dim t As String
    t = Y_NORM(parti)
    ATIL_PARTI_DISI = (InStr(t, "HURDA") > 0 Or (InStr(t, "CIKMA") > 0 And (InStr(t, "BDSZ") > 0 Or InStr(t, "BEDELSIZ") > 0)))
End Function

Private Function ATIL_KATEGORI(ByVal mg As String, ByVal tn As String) As String
    mg = UCase$(Trim$(mg)): tn = Y_NORM(tn)
    If Left$(tn, 6) = "IPTAL." Then tn = Trim$(Mid$(tn, 7))
    Select Case True
        Case Left$(mg, 5) = "M0316": ATIL_KATEGORI = "KABLO"
        Case Left$(mg, 5) = "M0308": ATIL_KATEGORI = "DÝREK"
        Case Left$(mg, 5) = "M0327": ATIL_KATEGORI = "PANO"
        Case Left$(mg, 5) = "M0314": ATIL_KATEGORI = "HÜCRE"
        Case Left$(mg, 5) = "M0340": ATIL_KATEGORI = "TRAFO"
        Case Len(mg) > 0: ATIL_KATEGORI = "DÝÐER"
        Case Left$(tn, 6) = "KABLO ": ATIL_KATEGORI = "KABLO"
        Case Left$(tn, 6) = "DIREK ": ATIL_KATEGORI = "DÝREK"
        Case Left$(tn, 5) = "PANO ": ATIL_KATEGORI = "PANO"
        Case Left$(tn, 6) = "HUCRE ": ATIL_KATEGORI = "HÜCRE"
        Case Left$(tn, 6) = "TRAFO ": ATIL_KATEGORI = "TRAFO"
        Case Else: ATIL_KATEGORI = "DÝÐER"
    End Select
End Function

Private Function ATIL_GECEN(ByVal bas As Double) As Double
    ATIL_GECEN = Timer - bas
    If ATIL_GECEN < 0 Then ATIL_GECEN = ATIL_GECEN + 86400#
End Function

Private Function ATIL_HUCRE_SAYI(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then ATIL_HUCRE_SAYI = CDbl(v)
End Function

'---------- ATIL STOK: stok verisi ----------
' Ilin kapsamdaki stogu (D/K depolari ve yuklenici depolari; malzeme birimi stok sayfasi ya da il kaydi):
'   UY|malzeme -> Array(0 miktar, 1 deger, 2 birim, 3 tanim, 4 kategori, 5 depolar: depo -> Array(ad, miktar, deger))
' tarih: stok verisinin tarihi (0: veri yok)
Private Function ATIL_STOK_OKU(ByVal il As String, ByRef tarih As Date) As Object
    Dim d As Object, gorulen As Object, kaynaklar As Variant, kx As Variant, sh As Worksheet, canli As Boolean, t As Variant
    Dim v As Variant, son As Long, i As Long, uy As String, depo As String, mal As String, k As String, x As Double, dg As Double
    Dim o As Variant, dp As Object, ka As String, sira As Long, p As Variant, tMin As Date
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set gorulen = CreateObject("Scripting.Dictionary"): gorulen.CompareMode = vbTextCompare
    tarih = 0
    canli = (il = ADM_CANLI_IL(0))
    If canli Then
        kaynaklar = Array("CDP_STOK", "EPP_STOK", "ÝLÇE_STOK", "YÜKLENÝCÝ_STOK")
    Else
        kaynaklar = Array("_AKLIVE_" & il & "_CDP", "_AKLIVE_" & il & "_EPP", "_AKLIVE_" & il & "_ILC", "_AKLIVE_" & il & "_YUK")
    End If
    For Each kx In kaynaklar
        sira = sira + 1
        Set sh = ADM_WS(CStr(kx))
        If Not sh Is Nothing Then
            If canli Then t = sh.Range("C2").Value Else t = sh.Range("A3").Value
            son = AKSORA_SON_SATIR(sh, 7)
            If Not IsError(t) Then
                If IsDate(t) Then
                    If CDate(t) > tarih Then tarih = CDate(t)
                    If son >= 7 Then If tMin = 0 Or CDate(t) < tMin Then tMin = CDate(t)
                End If
            End If
            v = Empty
            If son >= 7 Then v = sh.Range(sh.Cells(7, 1), sh.Cells(son, 14)).Value2
            If IsArray(v) Then
                For i = 1 To UBound(v, 1)
                    If (i And 2047) = 0 Then AKSORA_BEKLE_NABIZ
                    mal = Y_KOD_NORM(v(i, 7))
                    depo = UCase$(I_TEMIZ(v(i, 2)))
                    uy = I_TEMIZ(v(i, 1))
                    If Len(mal) > 0 And (ATIL_DEPO_MI(depo) Or (sira = 4 And Len(depo) > 0)) And Len(ATIL_SISTEM(uy)) > 0 Then
                        If ATIL_TESIS_IL(uy) = il And Not ATIL_PARTI_DISI(I_TEMIZ(v(i, 6))) Then
                            If sira = 4 And Not mAtilYuk Is Nothing Then
                                If Not mAtilYuk.Exists(uy) Then mAtilYuk.Add uy, CreateObject("Scripting.Dictionary")
                                mAtilYuk(uy)(depo) = True
                            End If
                            x = I_SAYI(v(i, 9))
                            ' Ayni satir iki sayfada varsa (eski kayit duzeni) bir kez sayilir.
                            ka = uy & "|" & depo & "|" & mal & "|" & UCase$(I_TEMIZ(v(i, 6)))
                            If gorulen.Exists(ka) Then
                                If gorulen(ka) <> sira Then x = 0
                            Else
                                gorulen.Add ka, sira
                            End If
                            If x > 0 Then
                                dg = I_SAYI(v(i, 11))
                                k = uy & "|" & mal
                                If Not d.Exists(k) Then
                                    Set dp = CreateObject("Scripting.Dictionary"): dp.CompareMode = vbTextCompare
                                    d.Add k, Array(0#, 0#, I_TEMIZ(v(i, 10)), I_TEMIZ(v(i, 8)), ATIL_KATEGORI(I_TEMIZ(v(i, 4)), I_TEMIZ(v(i, 8))), dp)
                                End If
                                o = d(k): o(0) = o(0) + x: o(1) = o(1) + dg: d(k) = o
                                Set dp = o(5)
                                If Not dp.Exists(depo) Then dp.Add depo, Array(I_TEMIZ(v(i, 3)), 0#, 0#)
                                p = dp(depo): p(1) = p(1) + x: p(2) = p(2) + dg: dp(depo) = p
                            End If
                        End If
                    End If
                Next i
            End If
        End If
    Next kx
    ' Ilin stok sayfalari ayri zamanlarda yenilendiyse (yalniz biri guncellendi) karsilastirma yapilmaz:
    ' depolar arasi transfer sahte "yeni giris" katmani olusturup eski atil stogu yeni gosterirdi.
    ' Tarih en eski kaynagin tarihi olur; butun sayfalar yenilenince karsilastirma yapilir.
    If tMin > 0 And tarih - tMin > TimeSerial(1, 0, 0) Then tarih = tMin
    Set ATIL_STOK_OKU = d
End Function

' il -> Array(stok sozlugu, stok tarihi)
Private Function ATIL_TUM_STOK() As Object
    Dim d As Object, il As Variant, t As Date, s As Object
    If AN_ONB_GECERLI() Then
        If Not mOnbTum Is Nothing Then Set ATIL_TUM_STOK = mOnbTum: Exit Function
    End If
    Set d = CreateObject("Scripting.Dictionary")
    Set mAtilYuk = CreateObject("Scripting.Dictionary"): mAtilYuk.CompareMode = vbTextCompare
    For Each il In ADM_ILLER()
        AKSORA_BEKLE_NABIZ
        Set s = ATIL_STOK_OKU(CStr(il), t)
        d.Add CStr(il), Array(s, t)
    Next il
    Set ATIL_TUM_STOK = d
    If AN_ONB_GECERLI() Then Set mOnbTum = d
End Function

'---------- ATIL STOK: kayit ----------
' UY|malzeme -> Array(0 sistem, 1 girisler, 2 eski giris, 3 son 6 ay sarf, 4 son sarf, 5 SAP stogu, 6 son stok, 7 son stok tarihi,
'   8 aylik sarf "yyyymm=miktar;..." (eski kayitta bos), 9 okumada 24 aydan eski stok (-1: eski kural kaydi))
' okuma: Array(CDP okuma tarihi, EPP okuma tarihi) (0: okunmadi). Eski kural kaydi (ATIL1) okunmaz.
Private Function ATIL_KAYIT_OKU(ByRef okuma As Variant) As Object
    Dim d As Object, ws As Worksheet, son As Long, v As Variant, r As Long, k As String
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    okuma = Array(0#, 0#)
    mAtilEski = False
    Set ATIL_KAYIT_OKU = d
    Set ws = ADM_WS(ATIL_KAYIT)
    If ws Is Nothing Then Exit Function
    If CStr(ws.Range("A1").Value2) = "ATIL1" Then mAtilEski = True
    If CStr(ws.Range("A1").Value2) <> "ATIL2" Then Exit Function
    okuma = Array(ATIL_HUCRE_SAYI(ws.Range("D1").Value2), ATIL_HUCRE_SAYI(ws.Range("E1").Value2))
    son = AKSORA_SON_SATIR(ws, 2)
    If son < 3 Then Exit Function
    v = ws.Range("A3:L" & son).Value2
    For r = 1 To UBound(v, 1)
        k = CStr(v(r, 2)) & "|" & CStr(v(r, 3))
        If Len(CStr(v(r, 2))) > 0 And Len(CStr(v(r, 3))) > 0 Then
            ' 9: SAP okumasinda 24 aydan eski (sarfla azalmamis) stok; bos = eski kural kaydi (-1).
            d(k) = Array(CStr(v(r, 1)), CStr(v(r, 4)), ATIL_HUCRE_SAYI(v(r, 5)), ATIL_HUCRE_SAYI(v(r, 6)), ATIL_HUCRE_SAYI(v(r, 7)), _
                ATIL_HUCRE_SAYI(v(r, 8)), ATIL_HUCRE_SAYI(v(r, 9)), ATIL_HUCRE_SAYI(v(r, 10)), CStr(v(r, 11)), _
                IIf(Len(Trim$(CStr(v(r, 12)))) > 0, ATIL_HUCRE_SAYI(v(r, 12)), -1#))
        End If
    Next r
End Function

' Yeni stok verisi gelen illerde: stok onceki miktardan fazlaysa fark yeni giris sayilir (stok tarihiyle katman eklenir);
' azalis FIFO ile en eski stoktan duser. SAP okumasindan sonra stoga giren yeni malzemeler de eklenir. Donus: azalan kalem.
Private Function ATIL_KARSILASTIR(ByVal tum As Object) As Long
    Dim ws As Worksheet, son As Long, v As Variant, r As Long, il As Variant, uy As String, k As Variant, s As Object
    Dim cQ As Double, td As Double, degisti As Boolean, n As Long, var As Object, yeni As Collection, a() As Variant, c As Long
    Dim ok0 As Double, ok1 As Double, sis As String, x As Variant
    Set ws = ADM_WS(ATIL_KAYIT)
    If ws Is Nothing Then Exit Function
    If CStr(ws.Range("A1").Value2) <> "ATIL2" Then Exit Function
    ok0 = ATIL_HUCRE_SAYI(ws.Range("D1").Value2): ok1 = ATIL_HUCRE_SAYI(ws.Range("E1").Value2)
    son = AKSORA_SON_SATIR(ws, 2)
    Set var = CreateObject("Scripting.Dictionary"): var.CompareMode = vbTextCompare
    If son >= 3 Then
        v = ws.Range("A3:J" & son).Value2
        For r = 1 To UBound(v, 1)
            uy = CStr(v(r, 2))
            var(uy & "|" & CStr(v(r, 3))) = True
            il = ATIL_TESIS_IL(uy)
            If Len(il) > 0 And Len(CStr(v(r, 3))) > 0 Then
                If tum.Exists(CStr(il)) Then
                    td = CDbl(tum(CStr(il))(1))
                    If td > 0 And td > ATIL_HUCRE_SAYI(v(r, 10)) + 0.00001 Then
                        Set s = tum(CStr(il))(0)
                        cQ = 0
                        If s.Exists(uy & "|" & CStr(v(r, 3))) Then cQ = s(uy & "|" & CStr(v(r, 3)))(0)
                        If cQ > ATIL_HUCRE_SAYI(v(r, 9)) + 0.0005 Then
                            v(r, 4) = ATIL_KATMAN_EKLE(CStr(v(r, 4)), td, cQ - ATIL_HUCRE_SAYI(v(r, 9)))
                        ElseIf cQ < ATIL_HUCRE_SAYI(v(r, 9)) - 0.0005 Then
                            n = n + 1
                        End If
                        v(r, 9) = cQ: v(r, 10) = td
                        degisti = True
                    End If
                End If
            End If
        Next r
    End If
    ' SAP okumasindan sonra stoga giren malzemeler: tamami yeni giris.
    Set yeni = New Collection
    For Each il In ADM_ILLER()
        If tum.Exists(CStr(il)) Then
            td = CDbl(tum(CStr(il))(1))
            Set s = tum(CStr(il))(0)
            For Each k In s.keys
                uy = Left$(CStr(k), InStr(CStr(k), "|") - 1)
                sis = ATIL_SISTEM(uy)
                If Not var.Exists(CStr(k)) And td > 0 And ((sis = "CDP" And ok0 > 0) Or (sis = "EPP" And ok1 > 0)) Then
                    yeni.Add Array(sis, uy, Mid$(CStr(k), InStr(CStr(k), "|") + 1), ATIL_KATMAN_EKLE(vbNullString, td, s(k)(0)), 0#, 0#, 0#, 0#, s(k)(0), td)
                End If
            Next k
        End If
    Next il
    If degisti Then ws.Range("A3:J" & son).Value2 = v
    If yeni.Count > 0 Then
        ReDim a(1 To yeni.Count, 1 To 10)
        r = 0
        For Each x In yeni
            r = r + 1
            For c = 1 To 10: a(r, c) = x(c - 1): Next c
        Next x
        ws.Range("A" & application.Max(3, son + 1)).Resize(yeni.Count, 10).Value2 = a
        ws.Range("C1").Value2 = application.Max(3, son + 1) + yeni.Count - 3
    End If
    If degisti Or yeni.Count > 0 Then AKSORA_SAP_TESHIS_YAZ "Atýl stok karþýlaþtýrma: " & n & " kalemde stok düþtü, " & yeni.Count & " yeni kalem"
    ATIL_KARSILASTIR = n
End Function

' Malzeme stoklari guncellenince cagrilir (kayit yoksa hicbir sey yapmaz).
Public Sub AKSORA_ATIL_STOK_KONTROL()
    Dim ac As Boolean
    On Error Resume Next
    If ADM_WS(ATIL_KAYIT) Is Nothing Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Stok deðiþimleri atýl kaydýna iþleniyor...", 0.3)
    ATIL_KARSILASTIR ATIL_TUM_STOK()
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
End Sub

Private Sub ATIL_KAYDET(ByVal sonuc As Object, ByVal tum As Object, ByVal oturumlar As Object)
    Dim ws As Worksheet, son As Long, eski As Variant, r As Long, c As Long, n As Long, a() As Variant, il As Variant, sis As Variant
    Dim uy As String, s As Object, k As Variant, o As Variant, td As Double, yazildi As Object, kap As Long, ok As Variant
    Set ws = Y_KAYIT_SAYFA(ATIL_KAYIT)
    ok = Array(0#, 0#)
    If CStr(ws.Range("A1").Value2) = "ATIL2" Then ok = Array(ATIL_HUCRE_SAYI(ws.Range("D1").Value2), ATIL_HUCRE_SAYI(ws.Range("E1").Value2))
    son = AKSORA_SON_SATIR(ws, 2)
    kap = application.Max(son, 3) + sonuc.Count
    For Each il In ADM_ILLER()
        kap = kap + tum(CStr(il))(0).Count
    Next il
    ReDim a(1 To kap, 1 To 12)
    ' Bu okumada sorgulanmayan sistemin satirlari korunur (yalniz yeni kural kaydi).
    If son >= 3 And CStr(ws.Range("A1").Value2) = "ATIL2" Then
        eski = ws.Range("A3:L" & son).Value2
        For r = 1 To UBound(eski, 1)
            If Len(CStr(eski(r, 1))) > 0 And Not oturumlar.Exists(CStr(eski(r, 1))) Then
                n = n + 1
                For c = 1 To 12: a(n, c) = eski(r, c): Next c
            End If
        Next r
    End If
    Set yazildi = CreateObject("Scripting.Dictionary"): yazildi.CompareMode = vbTextCompare
    For Each sis In oturumlar.keys
        For Each il In ADM_ILLER()
            uy = AKSORA_IL_TESIS(CStr(il), CStr(sis))
            Set s = tum(CStr(il))(0): td = CDbl(tum(CStr(il))(1))
            For Each k In s.keys
                If Left$(CStr(k), Len(uy) + 1) = uy & "|" Then
                    n = n + 1
                    a(n, 1) = CStr(sis): a(n, 2) = uy: a(n, 3) = Mid$(CStr(k), Len(uy) + 2)
                    If sonuc.Exists(CStr(k)) Then
                        o = sonuc(CStr(k))
                        a(n, 4) = CStr(o(0)): a(n, 5) = CDbl(o(1)): a(n, 6) = CDbl(o(2)): a(n, 7) = CDbl(o(3))
                        If UBound(o) >= 4 Then a(n, 11) = CStr(o(4))
                        If UBound(o) >= 5 Then a(n, 12) = CDbl(o(5))
                    Else
                        a(n, 4) = vbNullString: a(n, 5) = 0#: a(n, 6) = 0#: a(n, 7) = 0#
                    End If
                    a(n, 8) = s(k)(0): a(n, 9) = s(k)(0): a(n, 10) = td
                    yazildi(CStr(k)) = True
                End If
            Next k
            ' Stogu olmayan ama son 6 ayda sarf eden uretim yeri (transfer onerisi icin talep).
            For Each k In sonuc.keys
                If Left$(CStr(k), Len(uy) + 1) = uy & "|" And Not yazildi.Exists(CStr(k)) Then
                    o = sonuc(CStr(k))
                    n = n + 1
                    a(n, 1) = CStr(sis): a(n, 2) = uy: a(n, 3) = Mid$(CStr(k), Len(uy) + 2)
                    a(n, 4) = CStr(o(0)): a(n, 5) = CDbl(o(1)): a(n, 6) = CDbl(o(2)): a(n, 7) = CDbl(o(3))
                    If UBound(o) >= 4 Then a(n, 11) = CStr(o(4))
                    a(n, 8) = 0#: a(n, 9) = 0#: a(n, 10) = td
                    yazildi(CStr(k)) = True
                End If
            Next k
        Next il
        If CStr(sis) = "CDP" Then ok(0) = CDbl(Now) Else ok(1) = CDbl(Now)
    Next sis
    ws.Cells.Clear
    ws.Range("A:D").NumberFormat = "@": ws.Range("K:K").NumberFormat = "@"
    ws.Range("A1").Value2 = "ATIL2": ws.Range("B1").Value2 = CDbl(Now): ws.Range("C1").Value2 = n
    ws.Range("D1").NumberFormat = "General": ws.Range("D1").Value2 = ok(0): ws.Range("E1").Value2 = ok(1)
    ws.Range("A2:J2").Value2 = Array("Sistem", "ÜY", "Malzeme", "Giriþler (24 ay)", "Eski giriþ", "Son 6 ay sarf", "Son sarf", _
        "SAP stoðu", "Son stok", "Son stok tarihi")
    ws.Range("K2").Value2 = "Aylýk sarf (6 ay)"
    ws.Range("L2").Value2 = "24 aydan eski stok (okuma)"
    If n > 0 Then ws.Range("A3").Resize(n, 12).Value2 = a
End Sub

'---------- ATIL STOK: SAP (MB51) ----------
Private Sub ATIL_PANO_YAZ(ByVal metin As String)
    Dim h As LongPtr, p As LongPtr, boyut As LongPtr, i As Long, acik As Boolean
    application.CutCopyMode = False
    ' Pano baska program (pano yoneticisi, OneDrive, Teams, SAP GUI) tarafindan kisa sure tutulabilir: 20 sn'ye kadar beklenir.
    For i = 1 To 210
        If ATIL_OpenClipboard(0) <> 0 Then acik = True: Exit For
        If i Mod 10 = 0 Then DoEvents: ATIL_SURE_YAZ
        ATIL_Sleep IIf(i <= 20, 50, 100)
    Next i
    If Not acik Then Err.Raise vbObjectError + 2330, , "Pano 20 sn boyunca açýlamadý (baþka bir program kullanýyor). Pano kullanan programlarý (Teams ekran paylaþýmý, pano yöneticisi) kapatýp tekrar deneyin."
    ATIL_EmptyClipboard
    boyut = (Len(metin) + 1) * 2
    h = ATIL_GlobalAlloc(&H2, boyut)
    If h = 0 Then ATIL_CloseClipboard: Err.Raise vbObjectError + 2331, , "Pano için bellek ayrýlamadý."
    p = ATIL_GlobalLock(h)
    If p = 0 Then ATIL_GlobalFree h: ATIL_CloseClipboard: Err.Raise vbObjectError + 2332, , "Pano belleði kilitlenemedi."
    ATIL_CopyMemory p, StrPtr(metin), boyut
    ATIL_GlobalUnlock h
    If ATIL_SetClipboardData(13, h) = 0 Then
        ATIL_GlobalFree h: ATIL_CloseClipboard
        Err.Raise vbObjectError + 2333, , "Malzeme listesi panoya yazýlamadý."
    End If
    ATIL_CloseClipboard
End Sub

Private Sub ATIL_SURE_YAZ(Optional ByVal zorla As Boolean = False)
    Dim sn As Long
    If Not mAtilKart Then Exit Sub
    If Not zorla And Abs(Timer - mAtilSon) < 1 Then Exit Sub
    mAtilSon = Timer
    sn = CLng(Fix(ATIL_GECEN(mAtilBas)))
    On Error Resume Next
    If AKSORA_ADMIN_IPTAL Then mAtilMetin = "Durduruluyor: çalýþan SAP sorgusu bitince duracak..."
    frmSplash.lblDurum.Caption = mAtilMetin & vbLf & "Geçen süre: " & (sn \ 60) & " dk " & Format$(sn Mod 60, "00") & " sn"
    frmSplash.Repaint
    On Error GoTo 0
End Sub

Private Sub ATIL_ADIM(ByVal y As Double, ByVal metin As String)
    application.StatusBar = "AKSORA | Atýl stok | " & metin
    If Len(metin) > 72 Then metin = Left$(metin, 69) & "..."
    If AKSORA_ADMIN_IPTAL Then metin = "Durduruluyor: çalýþan SAP sorgusu bitince duracak..."
    mAtilMetin = metin
    AKSORA_BEKLE_ILERLE y, metin
    ATIL_SURE_YAZ True
End Sub

Private Sub ATIL_BEKLE(ByVal ses As Object)
    Dim b As Double
    b = Timer
    Do While ses.Busy
        If ATIL_GECEN(b) > 1800 Then Err.Raise vbObjectError + 2334, , "SAP 30 dakika içinde yanýt vermedi."
        ATIL_SURE_YAZ
        DoEvents: ATIL_Sleep 50
    Loop
End Sub

Private Function ATIL_SBAR(ByVal ses As Object) As String
    On Error Resume Next
    ATIL_SBAR = ses.FindById("wnd[0]/sbar").Text & " [" & ses.FindById("wnd[0]/sbar").MessageType & "]"
    On Error GoTo 0
End Function

Private Sub ATIL_METIN_TOPLA(ByVal kok As Object, ByRef metin As String, ByVal derinlik As Long)
    Dim i As Long, c As Object, t As String, adet As Long
    If derinlik > 5 Then Exit Sub
    On Error Resume Next
    adet = kok.Children.Count
    For i = 0 To adet - 1
        Set c = Nothing
        Set c = kok.Children(i)
        If Not c Is Nothing Then
            t = vbNullString: t = Trim$(c.Text)
            If Len(t) > 0 And c.Type <> "GuiButton" Then metin = metin & " " & t
            If c.ContainerType Then ATIL_METIN_TOPLA c, metin, derinlik + 1
        End If
    Next i
    On Error GoTo 0
End Sub

' "Kayit yok" bildirimi mi? (yetki ve diger hatalar bos sonuc sayilmaz)
Private Function ATIL_BOS_MESAJ(ByVal t As String) As Boolean
    t = " " & Y_NORM(t) & " "
    If InStr(t, "YETKI") > 0 Or InStr(t, "AUTHORI") > 0 Then Exit Function
    If InStr(t, "BELGE") = 0 And InStr(t, "DOCUMENT") = 0 And InStr(t, "KAYIT") = 0 And InStr(t, "VERI") = 0 And InStr(t, "DATA") = 0 Then Exit Function
    ATIL_BOS_MESAJ = (InStr(t, " YOK") > 0 Or InStr(t, "BULUNAMADI") > 0 Or InStr(t, "BULUNMADI") > 0 Or InStr(t, "NOT FOUND") > 0 Or _
        InStr(t, " NO ") > 0 Or InStr(t, "MEVCUT DEGIL") > 0)
End Function

Private Sub ATIL_COKLU_SIL(ByVal ses As Object)
    Dim sIl As Object, tip As String
    Set sIl = ses.FindById("wnd[1]/tbar[0]/btn[16]", False)
    If sIl Is Nothing Then Err.Raise vbObjectError + 2335, , "SAP çoklu seçim penceresi açýlmadý."
    tip = Y_NORM(sIl.Tooltip)
    If InStr(tip, "DELETE") = 0 And InStr(tip, "SIL") = 0 Then _
        Err.Raise vbObjectError + 2336, , "SAP çoklu seçim temizleme düðmesi doðrulanamadý: " & sIl.Tooltip
    sIl.Press
    ATIL_BEKLE ses
End Sub

' SAP kullanici tarih bicimi (Sistem > Kullanici ayarlari > Kendi verileri > Varsayilanlar) kisiden kisiye degisir.
' Secim ekranindaki tarih alanina gunu 25 olan (gun/ay karismayan) bir tarih yazilip Enter'a basilir; SAP'nin hata
' vermedigi bicim kullanicinin bicimidir. Oturum basina bir kez denenir, teshise yazilir.
Private Function ATIL_SAP_BICIM(ByVal ses As Object, ByVal alanId As String) As String
    Dim a As Variant, f As Object, k As String, tip As String, prob As Date
    On Error Resume Next
    If mSapTarih Is Nothing Then Set mSapTarih = CreateObject("Scripting.Dictionary")
    k = CStr(ses.Id)
    If mSapTarih.Exists(k) Then ATIL_SAP_BICIM = mSapTarih(k): Exit Function
    ATIL_SAP_BICIM = "DMY."
    Set f = ses.FindById(alanId, False)
    If f Is Nothing Then Exit Function
    prob = DateSerial(2024, 1, 25)
    For Each a In Array("DMY.", "MDY/", "MDY-", "YMD.", "YMD/", "YMD-")
        f.Text = ATIL_TARIH_YAZ(prob, CStr(a))
        ses.FindById("wnd[0]").SendVKey 0
        ATIL_BEKLE ses
        If Not ses.FindById("wnd[1]", False) Is Nothing Then ses.FindById("wnd[1]").SendVKey 0: ATIL_BEKLE ses
        tip = vbNullString
        tip = UCase$(CStr(ses.FindById("wnd[0]/sbar").MessageType))
        If tip <> "E" And tip <> "A" Then ATIL_SAP_BICIM = CStr(a): Exit For
        Set f = ses.FindById(alanId, False)
    Next a
    Set f = ses.FindById(alanId, False)
    If Not f Is Nothing Then f.Text = vbNullString
    mSapTarih(k) = ATIL_SAP_BICIM
    AKSORA_SAP_TESHIS_YAZ "SAP tarih biçimi (" & k & "): " & ATIL_SAP_BICIM & " | " & ATIL_TARIH_YAZ(prob, ATIL_SAP_BICIM)
    Err.Clear
End Function

Private Function ATIL_TARIH_YAZ(ByVal d As Date, ByVal bic As String) As String
    Dim g As String, a As String, y As String, s As String
    g = Right$("0" & CStr(Day(d)), 2): a = Right$("0" & CStr(Month(d)), 2): y = CStr(Year(d)): s = Right$(bic, 1)
    If Len(bic) < 4 Then s = "."
    Select Case Left$(bic, 3)
        Case "MDY": ATIL_TARIH_YAZ = a & s & g & s & y
        Case "YMD": ATIL_TARIH_YAZ = y & s & a & s & g
        Case Else: ATIL_TARIH_YAZ = g & s & a & s & y
    End Select
End Function

Private Function ATIL_TARIH(ByVal t As String) As Date
    Dim g As Long, a As Long, y As Long, x As Long
    On Error GoTo Yok
    t = Trim$(t)
    If t Like "##.##.####" Or t Like "##/##/####" Or t Like "##-##-####" Then
        g = CLng(Left$(t, 2)): a = CLng(Mid$(t, 4, 2)): y = CLng(Mid$(t, 7, 4))
        ' SAP kullanicisi ay/gun/yil biciminde ise (MB51 okumasinda tespit edilir) gun ile ay yer degistirir.
        If mTarihSira = "MDY" Then x = g: g = a: a = x
    ElseIf t Like "####-##-##" Or t Like "####.##.##" Or t Like "####/##/##" Then
        y = CLng(Left$(t, 4)): a = CLng(Mid$(t, 6, 2)): g = CLng(Mid$(t, 9, 2))
    ElseIf t Like "########" Then
        y = CLng(Left$(t, 4)): a = CLng(Mid$(t, 5, 2)): g = CLng(Right$(t, 2))
    Else
        Exit Function
    End If
    If y < 1990 Or a < 1 Or a > 12 Or g < 1 Or g > 31 Then Exit Function
    ATIL_TARIH = DateSerial(y, a, g)
    If Month(ATIL_TARIH) <> a Or ATIL_TARIH > Date + 1 Then ATIL_TARIH = 0
Yok:
End Function

Private Function ATIL_SAYI_DENE(ByVal v As Variant, ByRef x As Double) As Boolean
    Dim t As String, eksi As Boolean
    x = 0
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) <> vbString And IsNumeric(v) Then x = CDbl(v): ATIL_SAYI_DENE = True: Exit Function
    t = Replace(Replace(Trim$(CStr(v)), ChrW(160), ""), " ", "")
    If Len(t) = 0 Then Exit Function
    If Right$(t, 1) = "-" Then eksi = True: t = Left$(t, Len(t) - 1)
    If Left$(t, 1) = "-" Then eksi = True: t = Mid$(t, 2)
    Static re As Object
    If re Is Nothing Then Set re = CreateObject("VBScript.RegExp"): re.Pattern = "^[0-9]{1,3}([.][0-9]{3})+$"
    If InStr(t, ",") = 0 Then
        If re.Test(t) Then t = Replace(t, ".", "")
    End If
    If InStr(t, ",") > 0 Then
        If InStrRev(t, ".") > InStrRev(t, ",") Then
            t = Replace(t, ",", "")
        Else
            t = Replace(Replace(t, ".", ""), ",", ".")
        End If
    End If
    If Len(t) = 0 Or t Like "*[!0-9.]*" Or (Len(t) - Len(Replace(t, ".", ""))) > 1 Then Exit Function
    x = Val(t)
    If eksi Then x = -x
    ATIL_SAYI_DENE = True
End Function

' Atil kapsami: D001-D999, K001-K999 ve uretim yerinin yuklenici depolari (yuklenici stok sayfasindan; M### / BO## kaliplari).
Private Function ATIL_KAPSAM_MI(ByVal uy As String, ByVal depo As String) As Boolean
    depo = UCase$(Trim$(depo))
    If Len(depo) = 0 Then Exit Function
    If ATIL_DEPO_MI(depo) Then ATIL_KAPSAM_MI = True: Exit Function
    If depo Like "M###" Or depo Like "BO##" Then ATIL_KAPSAM_MI = True: Exit Function
    If Not mAtilYuk Is Nothing Then
        If mAtilYuk.Exists(uy) Then ATIL_KAPSAM_MI = mAtilYuk(uy).Exists(depo)
    End If
End Function

' MB51 hareket turleri: girisler (iptalleriyle) ve sarflar (iptalleriyle).
Private Function ATIL_GIRIS_TUR() As String()
    ATIL_GIRIS_TUR = Split("101,102,105,106,501,502,561,562,301,302,303,304,305,306", ",")
End Function

' Katman hesabi icin MB51 hareket turleri (butun turler buyuk ilde SAP listesini kaldiramaz): gercek giris ve iptali, sarf / hurda /
' satis ve iptali, uretim yerleri arasi nakil ve nakil siparisi. Ayni uretim yerindeki depo / durum / ozel stok hareketleri (311-350,
' 411-416) ve digerleri okunmaz: uretim yeri toplamini degistirmez ya da sondaki stok esitlemesi karsilar.
Private Function ATIL_HAREKET_TUR() As String()
    ATIL_HAREKET_TUR = Split("101,102,105,106,501,502,561,562,201,202,221,222,241,242,261,262,281,282,291,292," & _
        "551,552,553,554,555,556,601,602,301,302,303,304,305,306,351,352,641,642,643,644,645,646", ",")
End Function

Private Function ATIL_TUR_VAR(ByRef turler() As String, ByVal itu As String) As Boolean
    Dim i As Long
    itu = Trim$(itu)
    For i = LBound(turler) To UBound(turler)
        If turler(i) = itu Then ATIL_TUR_VAR = True: Exit Function
    Next i
End Function

Private Function ATIL_SARF_TUR() As String()
    ATIL_SARF_TUR = Split("201,202,221,222,241,242,261,262,281,282,291,292", ",")
End Function

' Satirin uretim yerine giris katkisi: 101/105/501/561 ve iptalleri isaretiyle; uretim yerleri arasi
' transferde yalniz alan taraf (301/303/305 arti, iptalleri 302/304/306 eksi). 313/315 depo yerleri arasi
' transfer oldugundan giris sayilmaz (yasi sifirlamaz).
Private Function ATIL_GIRIS_KATKI(ByVal itu As String, ByVal q As Double) As Double
    Select Case Trim$(itu)
        Case "101", "102", "105", "106", "501", "502", "561", "562": ATIL_GIRIS_KATKI = q
        Case "301", "303", "305": If q > 0 Then ATIL_GIRIS_KATKI = q
        Case "302", "304", "306": If q < 0 Then ATIL_GIRIS_KATKI = q
    End Select
End Function

' Aylik net sarf "yyyymm=miktar;..." (yalniz artilar).
Private Function ATIL_AY_METIN(ByVal aylar As Object, ByVal mal As String) As String
    Dim d As Object, k As Variant, t As String
    If Not aylar.Exists(mal) Then Exit Function
    Set d = aylar(mal)
    For Each k In d.keys
        If CDbl(d(k)) > 0.0005 Then t = t & IIf(Len(t) > 0, ";", "") & CStr(k) & "=" & Replace(CStr(Round(CDbl(d(k)), 3)), ",", ".")
    Next k
    ATIL_AY_METIN = t
End Function

Private Function ATIL_DS(ByVal d As Object, ByVal k As String) As Double
    If d.Exists(k) Then ATIL_DS = ATIL_HUCRE_SAYI(d(k))
End Function

' Gun gun net girisler "yyyymmdd=miktar;..." (iptal gunu kendinden onceki girislerden duser).
Private Function ATIL_KATMAN_METIN(ByVal katman As Object, ByVal mal As String) As String
    Dim gun As Object, k As Variant, n As Long, a() As String, q() As Double, i As Long, j As Long, ts As String, tq As Double, d As Double, t As String
    If Not katman.Exists(mal) Then Exit Function
    Set gun = katman(mal)
    n = gun.Count
    If n = 0 Then Exit Function
    ReDim a(1 To n): ReDim q(1 To n)
    For Each k In gun.keys
        i = i + 1: a(i) = CStr(k): q(i) = CDbl(gun(k))
    Next k
    For i = 2 To n
        ts = a(i): tq = q(i): j = i - 1
        Do While j >= 1
            If a(j) <= ts Then Exit Do
            a(j + 1) = a(j): q(j + 1) = q(j): j = j - 1
        Loop
        a(j + 1) = ts: q(j + 1) = tq
    Next i
    For i = 1 To n
        If q(i) < 0 Then
            d = -q(i): q(i) = 0
            For j = i - 1 To 1 Step -1
                If d <= 0 Then Exit For
                If q(j) > 0 Then
                    If q(j) >= d Then
                        q(j) = q(j) - d: d = 0
                    Else
                        d = d - q(j): q(j) = 0
                    End If
                End If
            Next j
        End If
    Next i
    For i = 1 To n
        If q(i) > 0.0000001 Then t = t & IIf(Len(t) > 0, ";", "") & a(i) & "=" & Trim$(Str$(Round(q(i), 6)))
    Next i
    ATIL_KATMAN_METIN = t
End Function

' Eldeki stok girislere dagitilir. 24 aydan eski giristen kalan (ya da girisi bulunmayan) kisim ATIL; 21-24 ay 3 AY KALDI;
' 18-21 ay 6 AY KALDI. q(1) 6 ay, q(2) 3 ay, q(3) atil miktari.
' eskiOkuma >= 0 (yeni kural kaydi): katmanlar SAP okumasinda butun hareketlerden kuruldu ("atil yalniz sarfla duser").
'   Stok once okumadaki eski stoga (atil), sonra katmanlara eskiden yeniye dagitilir: iki okuma arasindaki stok azalisi
'   (nedeni bilinmez: nakil de olabilir) atili dusurmez, en yeni katmandan duser. Sonraki SAP okumasi gercek hareketlerle duzeltir.
' eskiOkuma < 0 (eski kayit): stok en yeni giristen baslayarak dagitilir.
Private Function ATIL_YAS(ByVal stok As Double, ByVal girisler As String, ByVal eski As Double, ByRef q() As Double, _
    ByRef gunMetin As String, ByRef girisMetin As String, Optional ByVal eskiOkuma As Double = -1) As Long
    Dim p As Variant, i As Long, j As Long, n As Long, t() As Double, m() As Double, tt As Double, mm As Double, k As Long
    Dim kalan As Double, al As Double, s24 As Double, s21 As Double, s18 As Double, enYeniAtil As Double, enEskiRisk As Double
    ReDim q(0 To 3)
    gunMetin = vbNullString: girisMetin = vbNullString
    s24 = CDbl(DateAdd("m", -24, Date)): s21 = CDbl(DateAdd("m", -21, Date)): s18 = CDbl(DateAdd("m", -18, Date))
    If Len(girisler) > 0 Then
        p = Split(girisler, ";")
        ReDim t(0 To UBound(p)): ReDim m(0 To UBound(p))
        For i = 0 To UBound(p)
            k = InStr(p(i), "=")
            If k = 9 Then
                t(n) = CDbl(DateSerial(Val(Left$(p(i), 4)), Val(Mid$(p(i), 5, 2)), Val(Mid$(p(i), 7, 2))))
                m(n) = Val(Mid$(p(i), k + 1))
                n = n + 1
            End If
        Next i
    End If
    ' en yeni giris once
    For i = 1 To n - 1
        tt = t(i): mm = m(i): j = i - 1
        Do While j >= 0
            If t(j) >= tt Then Exit Do
            t(j + 1) = t(j): m(j + 1) = m(j): j = j - 1
        Loop
        t(j + 1) = tt: m(j + 1) = mm
    Next i
    kalan = stok
    If eskiOkuma >= 0 Then
        ' Okumadaki eski stok once (atil); kalan stok katmanlara eskiden yeniye (dizi yeni -> eski oldugundan tersine cevrilir).
        al = eskiOkuma
        If al > kalan Then al = kalan
        If al > 0.0000001 Then q(3) = q(3) + al: kalan = kalan - al: If eski > enYeniAtil Then enYeniAtil = eski
        For i = 0 To (n \ 2) - 1
            tt = t(i): t(i) = t(n - 1 - i): t(n - 1 - i) = tt
            mm = m(i): m(i) = m(n - 1 - i): m(n - 1 - i) = mm
        Next i
    End If
    For i = 0 To n - 1
        If kalan <= 0.0000001 Then Exit For
        If m(i) > 0 Then
            al = m(i)
            If al > kalan Then al = kalan
            kalan = kalan - al
            If t(i) < s24 Then
                q(3) = q(3) + al
                If t(i) > enYeniAtil Then enYeniAtil = t(i)
            ElseIf t(i) < s21 Then
                q(2) = q(2) + al
                If enEskiRisk = 0 Or t(i) < enEskiRisk Then enEskiRisk = t(i)
            ElseIf t(i) < s18 Then
                q(1) = q(1) + al
                If enEskiRisk = 0 Or t(i) < enEskiRisk Then enEskiRisk = t(i)
            End If
        End If
    Next i
    If kalan > 0.0000001 Then
        q(3) = q(3) + kalan
        If eski > enYeniAtil Then enYeniAtil = eski
    End If
    If q(3) > 0.0000001 Then
        ATIL_YAS = 3
        If enYeniAtil > 0 Then
            gunMetin = Format$(application.Max(0, Date - DateAdd("m", 24, CDate(Int(enYeniAtil)))), "#,##0") & " gündür atýl"
            girisMetin = Format$(CDate(Int(enYeniAtil)), "dd.mm.yyyy")
        Else
            gunMetin = "5+ yýldýr giriþ yok": girisMetin = "5 yýldan eski"
        End If
    ElseIf q(2) > 0.0000001 Or q(1) > 0.0000001 Then
        If q(2) > 0.0000001 Then ATIL_YAS = 2 Else ATIL_YAS = 1
        gunMetin = Format$(DateAdd("m", 24, CDate(Int(enEskiRisk))) - Date, "#,##0") & " gün kaldý"
        girisMetin = Format$(CDate(Int(enEskiRisk)), "dd.mm.yyyy")
    End If
End Function

Private Function ATIL_KATMAN_EKLE(ByVal girisler As String, ByVal tarih As Double, ByVal miktar As Double) As String
    ATIL_KATMAN_EKLE = girisler & IIf(Len(girisler) > 0, ";", "") & Format$(CDate(Int(tarih)), "yyyymmdd") & "=" & Trim$(Str$(Round(miktar, 6)))
End Function

' Coklu secim penceresi: temizlenir, degerler panodan yuklenir, ilk deger kontrol edilir.
Public Sub ATIL_COKLU_PANO(ByVal ses As Object, ByVal alan As String, ByRef degerler() As String)
    Dim b As Object, t As String, ilk As String
    ATIL_PANO_YAZ Join(degerler, vbCrLf)
    ses.FindById("wnd[0]/usr/btn%_" & alan & "_%_APP_%-VALU_PUSH").Press: ATIL_BEKLE ses
    ATIL_COKLU_SIL ses
    On Error Resume Next
    ses.FindById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA").Select
    On Error GoTo 0
    Set b = ses.FindById("wnd[1]/tbar[0]/btn[24]", False)
    If b Is Nothing Then Err.Raise vbObjectError + 2343, , "SAP 'Panodan yükle' düðmesi bulunamadý."
    t = Y_NORM(b.Tooltip)
    If InStr(t, "PANO") = 0 And InStr(t, "CLIPBOARD") = 0 Then Err.Raise vbObjectError + 2344, , "SAP 'Panodan yükle' düðmesi doðrulanamadý: " & b.Tooltip
    b.Press: ATIL_BEKLE ses
    On Error Resume Next
    ses.FindById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA").Select
    ilk = ses.FindById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,0]").Text
    On Error GoTo 0
    If Y_KOD_NORM(ilk) <> Y_KOD_NORM(degerler(LBound(degerler))) Then _
        Err.Raise vbObjectError + 2345, , alan & " listesi SAP'ye aktarýlamadý (ilk deðer '" & ilk & "', beklenen '" & degerler(LBound(degerler)) & "')."
    ses.FindById("wnd[1]/tbar[0]/btn[8]").Press: ATIL_BEKLE ses
End Sub

' MB51 listesi satirlari: Array(malzeme, kayit tarihi, miktar (isaretli), hareket turu, depo, degerleme turu).
' Ayni degerli bos hucreler (ALV siralama gosterimi) bir onceki satirdan tamamlanir; ara toplam ve baska uretim yeri satirlari alinmaz.
Private Sub ATIL_MB51_COZ(ByRef v As Variant, ByVal uy As String, ByVal sat As Collection, ByVal etiket As String)
    Dim r As Long, c As Long, h As Long, cM As Long, cT As Long, cQ As Long, cU As Long, cI As Long, cD As Long, cV As Long
    Dim a As String, t As String, x As Double, son As Long, n As Long, dolu As Long, enIyi As Long
    Dim ham As String, mal As String, tar As Date, uyx As String, itu As String, depo As String, dgr As String, q As Double
    Dim sMal As String, sTar As Date, sUy As String, sItu As String, sDepo As String, sDgr As String, atla As Long, okunan As Long, hb As String
    For r = 1 To application.Min(UBound(v, 1), 40)
        For c = 1 To UBound(v, 2)
            If Y_NORM(CStr(v(r, c))) = "MALZEME" Or Y_NORM(CStr(v(r, c))) = "MATERIAL" Then h = r: cM = c: Exit For
        Next c
        If h > 0 Then Exit For
    Next r
    If h = 0 Then Err.Raise vbObjectError + 2340, , "MB51 listesinde 'Malzeme' sütunu bulunamadý (/ATIL düzenini kontrol edin)."
    hb = vbNullString
    For c = 1 To UBound(v, 2): hb = hb & " | " & CStr(v(h, c)): Next c
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | baþlýk (satýr " & h & ")" & hb
    For c = 1 To UBound(v, 2)
        a = Y_NORM(CStr(v(h, c)))
        If cT = 0 And (InStr(a, "KAYIT") > 0 Or InStr(a, "KYT") > 0 Or InStr(a, "POSTING") > 0) Then cT = c
        If cQ = 0 And (a = "MIKTAR" Or a = "QUANTITY") Then cQ = c
        If cU = 0 And (InStr(a, "URETIM") > 0 Or a = "PLANT" Or a = "UY") Then cU = c
        If cI = 0 And (a = "ITU" Or a = "HTU" Or a = "BWART" Or InStr(a, "HAREKET") > 0 Or InStr(a, "HRK") > 0 Or InStr(a, "MOVEMENT") > 0 Or a = "MVT") Then cI = c
        If cD = 0 And (a = "DPYR" Or InStr(a, "DEPO") > 0 Or a = "SLOC" Or InStr(a, "STOR") > 0) Then cD = c
        If cV = 0 And (InStr(a, "DGRL") > 0 Or InStr(a, "DEGERLEME") > 0 Or InStr(a, "VALUATION") > 0) Then cV = c
    Next c
    If cQ = 0 Then
        For c = 1 To UBound(v, 2)
            a = Y_NORM(CStr(v(h, c)))
            If c <> cM And c <> cT And (InStr(a, "MIK") > 0 Or InStr(a, "MKT") > 0 Or InStr(a, "QUANT") > 0) Then cQ = c: Exit For
        Next c
    End If
    son = application.Min(UBound(v, 1), h + 300)
    If cT = 0 Then
        enIyi = 0
        For c = 1 To UBound(v, 2)
            If c <> cM Then
                n = 0: dolu = 0
                For r = h + 1 To son
                    t = Trim$(CStr(v(r, c)))
                    If Len(t) > 0 Then
                        dolu = dolu + 1
                        If ATIL_TARIH(t) > 0 Then n = n + 1
                    End If
                Next r
                If n > enIyi And n * 10 >= dolu * 9 Then enIyi = n: cT = c
            End If
        Next c
    End If
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | sütunlar: malzeme " & cM & ", tarih " & cT & ", miktar " & cQ & ", ÜY " & cU & ", ÝTü " & cI & ", depo " & cD & ", dðrl " & cV
    If cT = 0 Or cQ = 0 Or cI = 0 Or cD = 0 Then Err.Raise vbObjectError + 2341, , _
        "MB51 /ATIL düzeninde kayýt tarihi, miktar, hareket türü (ÝTü) ve depo yeri sütunlarý gerekli. Baþlýk:" & Left$(hb, 200)
    For r = h + 1 To UBound(v, 1)
        If (r And 4095) = 0 Then AKSORA_BEKLE_NABIZ: ATIL_SURE_YAZ
        ham = Trim$(CStr(v(r, cM)))
        If Y_NORM(ham) = "MALZEME" Or Y_NORM(ham) = "MATERIAL" Then GoTo Sonraki
        t = Trim$(CStr(v(r, cT)))
        If Left$(ham, 1) = "*" Or Left$(t, 1) = "*" Then atla = atla + 1: GoTo Sonraki
        If Len(ham) = 0 And Len(t) = 0 And Len(Trim$(CStr(v(r, cQ)))) = 0 Then GoTo Sonraki
        mal = Y_KOD_NORM(ham)
        If Len(mal) = 0 Then mal = sMal
        ' Bos hucre yalniz ALV tekrar gizlemesinde (malzeme hucresi de bos) onceki satirdan tamamlanir;
        ' depo yeri bos gercek hareket (ornek: dogrudan tuketime giris) baska depoya yazilmaz.
        If Len(t) = 0 And Len(ham) = 0 Then tar = sTar Else tar = ATIL_TARIH(t)
        uyx = vbNullString
        If cU > 0 Then uyx = Trim$(CStr(v(r, cU)))
        If Len(uyx) = 0 And Len(ham) = 0 Then uyx = sUy
        itu = Trim$(CStr(v(r, cI)))
        If Len(itu) = 0 And Len(ham) = 0 Then itu = sItu
        depo = UCase$(Trim$(CStr(v(r, cD))))
        If Len(depo) = 0 And Len(ham) = 0 Then depo = sDepo
        dgr = vbNullString
        If cV > 0 Then dgr = Trim$(CStr(v(r, cV)))
        If Len(dgr) = 0 And Len(ham) = 0 Then dgr = sDgr
        If Len(mal) = 0 Or tar = 0 Or Len(itu) = 0 Then atla = atla + 1: GoTo Sonraki
        sMal = mal: sTar = tar: sUy = uyx: sItu = itu: sDepo = depo: sDgr = dgr
        If Len(uyx) > 0 And uyx <> uy Then atla = atla + 1: GoTo Sonraki
        q = 0
        If Not ATIL_SAYI_DENE(v(r, cQ), q) Then atla = atla + 1: GoTo Sonraki
        sat.Add Array(mal, CDbl(tar), q, itu, depo, dgr)
        okunan = okunan + 1
Sonraki:
    Next r
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | okunan " & okunan & " satýr, atlanan " & atla
End Sub

' MB51 (/ATIL duzeni): uretim yeri, hareket turleri ve malzemeler panodan, tarih araligi; depo filtresi yok
' (satirlar okunurken atil kapsamina gore suzulur). Donus: satirlar (ATIL_MB51_COZ).
' MB51 liste gosterimi "Duz liste" secilir: /ATIL duzeni duz listede kayitli; hiyerarsik gosterimde
' SAP "Herhangi bir duzenek bulunamadi" der. Once standart alan (RFLAT_L), yoksa secim ekranindaki
' radyo dugmeleri metninden aranir. Bulunan secenekler teshise yazilir.
Private Sub ATIL_DUZ_LISTE(ByVal ses As Object, ByVal etiket As String)
    Dim usr As Object, o As Object, t As String, liste As String, n As Long, deneme As Long, Hata As String
    ' Oturumdaki ilk erisimde ekran hazir olmayabilir: kisa bekleyip bir kez daha denenir.
    For deneme = 1 To 2
        Hata = vbNullString: liste = vbNullString
        On Error GoTo Hata
        Set o = Nothing
        Set o = ses.FindById("wnd[0]/usr/radRFLAT_L", False)
        If Not o Is Nothing Then
            o.Select
            AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | liste gösterimi: " & o.Text & " (RFLAT_L)"
            Exit Sub
        End If
        Set usr = ses.FindById("wnd[0]/usr")
        For n = 0 To CLng(usr.Children.Count) - 1
            Set o = usr.Children.ElementAt(n)
            If CStr(o.Type) = "GuiRadioButton" Then
                t = Y_NORM(CStr(o.Text))
                liste = liste & " | " & o.Name & "=" & o.Text
                If InStr(t, "DUZ") > 0 Or InStr(t, "FLAT") > 0 Then
                    o.Select
                    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | liste gösterimi: " & o.Text & " (" & o.Name & ")"
                    Exit Sub
                End If
            End If
        Next n
        AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | 'Düz liste' seçeneði bulunamadý. Radyo düðmeleri:" & liste
        Exit Sub
Sonraki:
        On Error GoTo 0
        ATIL_BEKLE ses
        application.Wait Now + TimeSerial(0, 0, 1)
    Next deneme
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | liste gösterimi seçilemedi: " & Hata & " | bulunanlar:" & liste
    Exit Sub
Hata:
    Hata = Err.Description
    Resume Sonraki
End Sub

Private Function ATIL_MB51(ByVal ses As Object, ByVal uy As String, ByRef mallar() As String, ByVal bas As Date, ByVal son As Date, _
    ByVal etiket As String, ByRef turler() As String) As Collection
    Dim sat As Collection, alv As Object, v As Variant, n As Long, pop As Object, t As String, b0 As Double, varsayilan As Boolean
    Dim bic As String
    mTarihSira = vbNullString
    Set sat = New Collection
    Set ATIL_MB51 = sat
    n = UBound(mallar) - LBound(mallar) + 1
    If n <= 0 Then Exit Function
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | " & n & " malzeme, " & Format$(bas, "dd.mm.yyyy") & " - " & Format$(son, "dd.mm.yyyy") & " | ÝTü " & Join(turler, ",")
    ses.StartTransaction "MB51": ATIL_BEKLE ses
    If ses.FindById("wnd[0]/usr/ctxtWERKS-LOW", False) Is Nothing Then _
        Err.Raise vbObjectError + 2342, , "MB51 seçim ekraný açýlmadý: " & ATIL_SBAR(ses)
    ATIL_SECIM_TEMIZLE ses, etiket
    ATIL_COKLU_PANO ses, "MATNR", mallar
    ses.FindById("wnd[0]/usr/ctxtWERKS-LOW").Text = uy
    On Error Resume Next
    ses.FindById("wnd[0]/usr/ctxtWERKS-HIGH").Text = vbNullString
    On Error GoTo 0
    ' Depo: tum depolar (onceki secim temizlenir)
    ses.FindById("wnd[0]/usr/btn%_LGORT_%_APP_%-VALU_PUSH").Press: ATIL_BEKLE ses
    ATIL_COKLU_SIL ses
    ses.FindById("wnd[1]/tbar[0]/btn[8]").Press: ATIL_BEKLE ses
    On Error Resume Next
    ses.FindById("wnd[0]/usr/ctxtLGORT-LOW").Text = vbNullString
    ses.FindById("wnd[0]/usr/ctxtLGORT-HIGH").Text = vbNullString
    On Error GoTo 0
    If turler(LBound(turler)) = "*" Then
        ' Butun hareket turleri: hareket turu secimi bosaltilir.
        ses.FindById("wnd[0]/usr/btn%_BWART_%_APP_%-VALU_PUSH").Press: ATIL_BEKLE ses
        ATIL_COKLU_SIL ses
        ses.FindById("wnd[1]/tbar[0]/btn[8]").Press: ATIL_BEKLE ses
        On Error Resume Next
        ses.FindById("wnd[0]/usr/ctxtBWART-LOW").Text = vbNullString
        ses.FindById("wnd[0]/usr/ctxtBWART-HIGH").Text = vbNullString
        On Error GoTo 0
    Else
        ATIL_COKLU_PANO ses, "BWART", turler
    End If
    bic = ATIL_SAP_BICIM(ses, "wnd[0]/usr/ctxtBUDAT-LOW")
    ses.FindById("wnd[0]/usr/ctxtBUDAT-LOW").Text = ATIL_TARIH_YAZ(bas, bic)
    ses.FindById("wnd[0]/usr/ctxtBUDAT-HIGH").Text = ATIL_TARIH_YAZ(son, bic)
    ATIL_DUZ_LISTE ses, etiket
    ses.FindById("wnd[0]/usr/ctxtALV_DEF").Text = "/ATIL"
Calistir:
    b0 = Timer
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press
    ATIL_BEKLE ses
    AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | sorgu " & AKSORA_SAYI_METNI(ATIL_GECEN(b0), "0.0") & " sn | " & ATIL_SBAR(ses)
    Set pop = ses.FindById("wnd[1]", False)
    If Not pop Is Nothing Then
        t = vbNullString
        On Error Resume Next
        t = pop.Text
        On Error GoTo 0
        ATIL_METIN_TOPLA pop, t, 0
        AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | SAP penceresi: " & t
        If ATIL_BOS_MESAJ(t) Then
            pop.SendVKey 0: ATIL_BEKLE ses
            Exit Function
        End If
        Err.Raise vbObjectError + 2346, , "SAP penceresi: " & Trim$(t)
    End If
    Set alv = ses.FindById("wnd[0]/usr/cntlGRID1/shellcont/shell", False)
    If alv Is Nothing And Not ses.FindById("wnd[0]/usr/ctxtWERKS-LOW", False) Is Nothing Then
        t = ATIL_SBAR(ses)
        If ATIL_BOS_MESAJ(t) Then Exit Function
        ' /ATIL duzeni bu liste gosteriminde yoksa varsayilan duzen denenir (gerekli sutunlar basliktan bulunur).
        If InStr(Y_NORM(t), "DUZEN") > 0 And Not varsayilan Then
            AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | /ATIL düzeni kullanýlamadý (" & t & "); varsayýlan düzenle deneniyor"
            varsayilan = True
            ses.FindById("wnd[0]/usr/ctxtALV_DEF").Text = vbNullString
            GoTo Calistir
        End If
        If InStr(Y_NORM(t), "DUZEN") > 0 Then Err.Raise vbObjectError + 2347, , _
            "Bu sistemde MB51 için /ATIL düzeni yok (SAP: " & t & "). MB51'de listeyi açýp sütunlarý ayarlayýn ve /ATIL adýyla kaydedin."
        Err.Raise vbObjectError + 2347, , "MB51 sonuç vermedi: " & t
    End If
    v = AKSORA_ALV_METIN_AL(ses, alv, "ATIL_" & uy)
    If Not IsArray(v) Then Err.Raise vbObjectError + 2348, , "MB51 listesi okunamadý (yerel dosya). Ayrýntý: AKSORA_SAP_TESHIS.txt"
    mTarihSira = Left$(bic, 3)
    ATIL_MB51_COZ v, uy, sat, etiket
    mTarihSira = vbNullString
End Function

' Kullanicinin MB51 varsayilanlari (kendi varyanti, kullanici parametreleri: or. Kullanici adi) secim ekranina dolu gelir
' ve gizli filtre olur: MB51 bos doner, girissiz stok ATIL sayilir. AKSORA'nin kullanmadigi dolu alanlar temizlenir;
' temizlenen alanlar ve secili radyo dugmeleri / kutular teshise yazilir.
Private Sub ATIL_SECIM_TEMIZLE(ByVal ses As Object, ByVal etiket As String)
    Dim kayit As String, secim As String
    On Error Resume Next
    ATIL_ALAN_TEMIZLE ses.FindById("wnd[0]/usr"), kayit, secim, 0
    If Len(kayit) > 0 Then AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | MB51 ekranýnda dolu gelip temizlenen alanlar:" & kayit
    If InStr(etiket, "1/3") > 0 Then AKSORA_SAP_TESHIS_YAZ "Atýl " & etiket & " | MB51 seçili seçenekler:" & secim
    Err.Clear
End Sub

Private Sub ATIL_ALAN_TEMIZLE(ByVal kok As Object, ByRef kayit As String, ByRef secim As String, ByVal d As Long)
    Dim i As Long, c As Object, ad As String, taban As String, p As Long, tip As String
    On Error Resume Next
    If kok Is Nothing Or d > 3 Then Exit Sub
    For i = 0 To kok.Children.Count - 1
        Set c = Nothing
        Set c = kok.Children(CLng(i))
        If Not c Is Nothing Then
            tip = CStr(c.Type)
            ad = Mid$(CStr(c.Id), InStrRev(CStr(c.Id), "/") + 1)
            If tip = "GuiCTextField" Or tip = "GuiTextField" Then
                taban = ad
                If Left$(taban, 4) = "ctxt" Then
                    taban = Mid$(taban, 5)
                ElseIf Left$(taban, 3) = "txt" Then
                    taban = Mid$(taban, 4)
                End If
                p = InStr(taban, "-")
                If p > 0 Then taban = Left$(taban, p - 1)
                If Len(Trim$(CStr(c.Text))) > 0 And c.Changeable Then
                    Select Case UCase$(taban)
                        Case "MATNR", "WERKS", "LGORT", "BWART", "BUDAT", "ALV_DEF"
                        Case Else
                            kayit = kayit & " | " & ad & "=" & CStr(c.Text)
                            c.Text = vbNullString
                    End Select
                End If
            ElseIf tip = "GuiRadioButton" Or tip = "GuiCheckBox" Then
                If c.Selected Then secim = secim & " | " & ad & " " & CStr(c.Text)
            ElseIf tip = "GuiSimpleContainer" Or tip = "GuiScrollContainer" Or tip = "GuiTabStrip" Or tip = "GuiTab" Then
                ATIL_ALAN_TEMIZLE c, kayit, secim, d + 1
            End If
        End If
    Next i
End Sub

'---------- SEBEKE BIRIMI: IQ09 seri numaralari ----------
' Tesisin verilen malzemelerinin depodaki seri numaralari (IQ09, /PANEL duzeni, sutunlar basliktan).
' Malzeme listesi panodan coklu secime verilir (MB51 atil okumasiyla ayni yol); verilemezse butun tesis okunur
' ve sonuc listeye gore suzulur. Donus: (n, 4) depo, malzeme, seri, parti. Seri yoksa Empty (mesaj bos);
' hata ise Empty ve mesaj dolu (stok okumasi etkilenmez).
Public Function AKSORA_SEBEKE_IQ09(ByVal ses As Object, ByVal tesis As String, ByRef mallar() As String, ByRef mesaj As String) As Variant
    Dim alv As Object, v As Variant, h As Long, k(1 To 4) As Long, r As Long, n As Long, c As Long, sonuc() As Variant
    Dim pop As Object, t As String, filtre As Boolean, adlar As Variant, d As Object, i As Long, hb As String
    Dim depo As String, mal As String, sr As String, s() As Variant
    mesaj = vbNullString
    On Error GoTo Hata
    AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | " & (UBound(mallar) - LBound(mallar) + 1) & " malzeme"
    ses.StartTransaction "IQ09": ATIL_BEKLE ses
    If ses.FindById("wnd[0]/usr/ctxtWERK-LOW", False) Is Nothing Then mesaj = "IQ09 seçim ekraný açýlmadý (" & ATIL_SBAR(ses) & ")": Exit Function
    On Error Resume Next
    ses.FindById("wnd[0]/usr/ctxtDATUV").Text = vbNullString
    On Error GoTo Hata
    ses.FindById("wnd[0]/usr/ctxtWERK-LOW").Text = tesis
    On Error Resume Next
    If Not ses.FindById("wnd[0]/usr/btn%_MATNR_%_APP_%-VALU_PUSH", False) Is Nothing Then
        Err.Clear
        ATIL_COKLU_PANO ses, "MATNR", mallar
        filtre = (Err.Number = 0)
        If Not filtre Then
            AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | malzeme listesi verilemedi: " & Err.Description & " (bütün tesis okunur)"
            If Not ses.FindById("wnd[1]", False) Is Nothing Then ses.FindById("wnd[1]").SendVKey 12
            ses.FindById("wnd[0]/usr/ctxtMATNR-LOW").Text = vbNullString
        End If
    End If
    Err.Clear
    On Error GoTo Hata
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press: ATIL_BEKLE ses
    Set pop = ses.FindById("wnd[1]", False)
    If Not pop Is Nothing Then
        t = vbNullString
        On Error Resume Next
        t = pop.Text
        ATIL_METIN_TOPLA pop, t, 0
        pop.SendVKey 0
        On Error GoTo Hata
        ATIL_BEKLE ses
        AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | SAP penceresi: " & t
    End If
    Set alv = AKSORA_IQ09_GRID(ses, 600)
    If alv Is Nothing Then
        t = ATIL_SBAR(ses)
        AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | liste yok: " & t
        If Not ATIL_BOS_MESAJ(t) Then mesaj = "IQ09 listesi açýlmadý (" & t & ")"
        Exit Function
    End If
    AKSORA_IQ09_DUZEN ses, alv
    Set alv = AKSORA_IQ09_GRID(ses, 60)
    If alv Is Nothing Then mesaj = "IQ09 listesi düzenden sonra bulunamadý": Exit Function
    v = AKSORA_ALV_METIN_AL(ses, alv, "SEBEKE_IQ09_" & tesis)
    If Not IsArray(v) Then mesaj = "IQ09 listesi metin dosyasý olarak alýnamadý": Exit Function
    h = AKSORA_IQ09_BASLIK(v)
    If h = 0 Then mesaj = "IQ09 listesinde baþlýk bulunamadý": Exit Function
    adlar = Array("DEPO", "MALZ", "SERI", "PARTI")
    For c = 1 To 4
        k(c) = AKSORA_IQ09_KOLON(v, h, CStr(adlar(c - 1)))
    Next c
    For c = 1 To UBound(v, 2): hb = hb & " | " & I_TEMIZ(v(h, c)): Next c
    AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | baþlýk:" & hb & " | depo " & k(1) & ", malzeme " & k(2) & ", seri " & k(3) & ", parti " & k(4)
    If k(1) = 0 Or k(2) = 0 Or k(3) = 0 Then mesaj = "IQ09 listesinde depo / malzeme / seri numarasý sütunu yok (IQ09'da /PANEL düzeni)": Exit Function
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    For i = LBound(mallar) To UBound(mallar)
        d(mallar(i)) = True
    Next i
    ReDim sonuc(1 To UBound(v, 1), 1 To 4)
    For r = h + 1 To UBound(v, 1)
        depo = UCase$(I_TEMIZ(v(r, k(1)))): mal = Y_KOD_NORM(I_TEMIZ(v(r, k(2)))): sr = I_TEMIZ(v(r, k(3)))
        If Len(depo) > 0 And Len(mal) > 0 And Len(sr) > 0 Then
            If d.Exists(mal) Then
                n = n + 1
                sonuc(n, 1) = depo: sonuc(n, 2) = mal: sonuc(n, 3) = sr
                If k(4) > 0 Then sonuc(n, 4) = I_TEMIZ(v(r, k(4)))
            End If
        End If
    Next r
    AKSORA_SAP_TESHIS_YAZ "IQ09 þebeke " & tesis & " | " & n & " seri numarasý (" & IIf(filtre, "malzeme listesiyle", "bütün tesis") & ")"
    If n = 0 Then Exit Function
    ReDim s(1 To n, 1 To 4)
    For r = 1 To n
        For c = 1 To 4: s(r, c) = sonuc(r, c): Next c
    Next r
    AKSORA_SEBEKE_IQ09 = s
    Exit Function
Hata:
    mesaj = "Hata " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not ses.FindById("wnd[1]", False) Is Nothing Then ses.FindById("wnd[1]").SendVKey 12
End Function

'---------- Ihtiyac bul: acildigi birime donus ----------
' Sebeke biriminden acilinca geri dugmesi S_ANA PANEL'e doner; malzeme biriminden acilinca ANA PANEL.
Private Function IH_DONUS() As String
    Dim t As String
    On Error Resume Next
    t = ThisWorkbook.names("_AKSORA_IH_DONUS").RefersTo
    On Error GoTo 0
    If Len(t) > 3 Then IH_DONUS = Mid$(t, 3, Len(t) - 3)
End Function

Private Sub IH_DONUS_YAZ(ByVal ad As String)
    On Error Resume Next
    ThisWorkbook.names.Add Name:="_AKSORA_IH_DONUS", RefersTo:="=""" & ad & """", Visible:=False
End Sub

' Sebeke birimine giriste ihtiyac bul sekmesi (yoksa kurulur) sebeke sekmelerine eklenir, geri dugmesi S_ANA PANEL'e baglanir.
Public Sub AKSORA_SEBEKE_IH_SEKME(ByVal sonra As Worksheet)
    Dim ws As Worksheet, s As Shape, il As String
    On Error Resume Next
    IH_DONUS_YAZ "S_ANA PANEL"
    Set ws = ADM_WS(IH_SAYFA)
    If ws Is Nothing Then
        Set ws = AN_SAYFA_KUR(IH_SAYFA, IH_ETIKET, TR_SAYFA)
        If ws Is Nothing Then Exit Sub
        il = IH_CANLI(): If Len(il) = 0 Then il = "ARTVIN"
        IH_CIZ ws, il, IH_GIRIS_OKU(ws), False
    End If
    ws.Unprotect ""
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("AKSORA_IHTIYAC_DON")
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.Visible = xlSheetVisible
    If Not sonra Is Nothing Then ws.Move After:=sonra
    Err.Clear
End Sub

Public Sub AKSORA_SEBEKE_IHTIYAC()
    IH_DONUS_YAZ "S_ANA PANEL"
    IH_CALISTIR vbNullString, False, False
End Sub

Public Sub AKSORA_IHTIYAC_DON()
    Dim ad As String, ws As Worksheet, ih As Worksheet, ev As Boolean
    ad = IH_DONUS()
    If Len(ad) > 0 Then Set ws = AKSORA_SAYFA(ad)
    If ws Is Nothing Then ANA_PANELE_DON: Exit Sub
    ev = application.EnableEvents
    On Error Resume Next
    application.ScreenUpdating = False: application.EnableEvents = False
    ws.Visible = xlSheetVisible
    ws.Select Replace:=True
    ' Sebeke biriminde ihtiyac bul sekmesi gorunur kalir; baska birime donuste gizlenir.
    Set ih = ADM_WS(IH_SAYFA)
    If Not ih Is Nothing And Left$(ad, 2) <> "S_" Then ih.Visible = xlSheetVeryHidden
    application.EnableEvents = ev
    AKSORA_YATIRIM_GORUNUM ws
    application.ScreenUpdating = True
End Sub

Private Function ATIL_DIZI(ByVal d As Object) As String()
    Dim a() As String, k As Variant, i As Long
    If d.Count = 0 Then Err.Raise vbObjectError + 2349, , "Sorgulanacak malzeme listesi boþ."
    ReDim a(0 To d.Count - 1)
    For Each k In d.keys
        a(i) = CStr(k): i = i + 1
    Next k
    ATIL_DIZI = a
End Function

Public Sub AKSORA_ATIL_SAP_OKU()
    Dim tum As Object, il As Variant, sis As Variant, ses As Object, msg As String, oturumlar As Object
    Dim sonuc As Object, adim As String, eksik As String, atlanan As String, bugun As Date
    Dim adet As Long, toplam As Long, no As Long, metin As String, ev As Boolean, sure As Double, ozet As String
    Dim tamam As Object, hatalar As String, okuma As Variant, kayitTmp As Object, bugunOk As String, digeri As String, cvp As VbMsgBoxResult
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ADMIN_TOPLU Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error GoTo Hata
    adim = "Stok verisi okunuyor"
    mAtilKart = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Stok verisi ve SAP oturumlarý hazýrlanýyor...", 0.1)
    Set tum = ATIL_TUM_STOK()
    For Each il In ADM_ILLER()
        If tum(CStr(il))(1) = 0 Then eksik = eksik & ", " & Y_IL_ADI(CStr(il))
    Next il
    If Len(eksik) > 0 Then
        If mAtilKart Then AKSORA_BEKLE_KAPAT
        mAtilKart = False
        MsgBox "Þu illerin Malzeme stok verisi yok: " & Mid$(eksik, 3) & vbCrLf & _
            "Önce Malzeme biriminde bütün illerin stoklarýný güncelleyin.", vbExclamation, "AKSORA | ATIL STOK"
        Exit Sub
    End If
    adim = "SAP oturumlarý"
    Set oturumlar = CreateObject("Scripting.Dictionary")
    For Each sis In Array("CDP", "EPP")
        msg = vbNullString
        Set ses = Nothing
        Set ses = SAP_SESSION_AL(CStr(sis), msg)
        If ses Is Nothing Then atlanan = atlanan & ", " & sis Else oturumlar.Add CStr(sis), ses
    Next sis
    If mAtilKart Then AKSORA_BEKLE_KAPAT
    mAtilKart = False
    If oturumlar.Count = 0 Then
        MsgBox "SAP CDP ve EPP oturumu bulunamadý." & vbCrLf & "SAP'ye giriþ yapýn, sonra tekrar deneyin.", vbExclamation, "AKSORA | ATIL STOK"
        Exit Sub
    End If
    ' Bir sistem bugun okunduysa (onceki okuma kismen kaldiysa) yalniz digeri okunabilir.
    If oturumlar.Count = 2 Then
        Set kayitTmp = ATIL_KAYIT_OKU(okuma)
        If Int(CDbl(okuma(0))) = CDbl(Date) And Int(CDbl(okuma(1))) <> CDbl(Date) Then bugunOk = "CDP": digeri = "EPP"
        If Int(CDbl(okuma(1))) = CDbl(Date) And Int(CDbl(okuma(0))) <> CDbl(Date) Then bugunOk = "EPP": digeri = "CDP"
        Set kayitTmp = Nothing
        If Len(bugunOk) > 0 Then
            cvp = MsgBox(bugunOk & " bugün okundu." & vbCrLf & vbCrLf & "Yalnýz " & digeri & " okunsun mu?" & vbCrLf & vbCrLf & _
                "Evet: yalnýz " & digeri & "   •   Hayýr: ikisi de   •   Ýptal: vazgeç", vbYesNoCancel + vbQuestion, "AKSORA | ATIL STOK")
            If cvp = vbCancel Then Exit Sub
            If cvp = vbYes Then oturumlar.Remove bugunOk
        End If
    End If
    If MsgBox("SAP'den atýl stok verisi okunacak (MB51)." & vbCrLf & vbCrLf & _
        "Sistem: " & Join(oturumlar.keys, " + ") & _
        IIf(Len(atlanan) > 0, vbCrLf & "Açýk oturum yok: " & Mid$(atlanan, 3) & " (eski kaydý korunur)", "") & vbCrLf & _
        "Süre: üretim yeri baþýna yaklaþýk 1-4 dakika." & vbCrLf & vbCrLf & "Baþlasýn mý?", vbYesNo + vbQuestion, "AKSORA | ATIL STOK") <> vbYes Then Exit Sub
    AKSORA_ADMIN_IPTAL = False
    AKSORA_ATIL_CALISIYOR = True
    mAtilBas = Timer: mAtilSon = 0
    mAtilKart = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "SAP'den okunuyor...", 0.02, True)
    AKSORA_SAP_OLE_SESSIZ True
    ev = application.EnableEvents
    application.EnableEvents = False
    bugun = Date
    Set sonuc = CreateObject("Scripting.Dictionary"): sonuc.CompareMode = vbTextCompare
    toplam = oturumlar.Count * 15
    Set tamam = CreateObject("Scripting.Dictionary")
    For Each sis In oturumlar.keys
        If AKSORA_ADMIN_IPTAL Then
            hatalar = hatalar & vbCrLf & "• " & sis & ": baþlatýlmadý (durduruldu)"
        Else
            metin = ATIL_SISTEM_OKU(oturumlar(sis), CStr(sis), tum, sonuc, bugun, adet, toplam)
            ' Gecici hata (pano mesgul, SAP penceresi) bir kez daha denenir.
            If Len(metin) > 0 And Not AKSORA_ADMIN_IPTAL Then
                AKSORA_SAP_TESHIS_YAZ "Atýl " & sis & " yeniden deneniyor: " & metin
                On Error Resume Next
                If Not oturumlar(sis).FindById("wnd[1]", False) Is Nothing Then oturumlar(sis).FindById("wnd[1]/tbar[0]/btn[12]").Press
                On Error GoTo Hata
                ATIL_ADIM 0.03 + 0.92 * adet / toplam, sis & " yeniden deneniyor (geçici hata)..."
                DoEvents: ATIL_Sleep 2000
                toplam = toplam + 15
                metin = ATIL_SISTEM_OKU(oturumlar(sis), CStr(sis), tum, sonuc, bugun, adet, toplam)
            End If
            If Len(metin) = 0 Then tamam.Add CStr(sis), oturumlar(sis) Else hatalar = hatalar & vbCrLf & "• " & sis & ": " & metin
            metin = vbNullString
        End If
    Next sis
    If tamam.Count = 0 Then adim = "SAP okumasý": Err.Raise vbObjectError + 2351, , Mid$(hatalar, 3)
    adim = "Kayýt yazýlýyor"
    ATIL_ADIM 0.96, "Kayýt yazýlýyor..."
    ATIL_KAYDET sonuc, tum, tamam
    sure = ATIL_GECEN(mAtilBas)
    AKSORA_SAP_TESHIS_YAZ "Atýl stok SAP okumasý tamamlandý: " & AKSORA_SAYI_METNI(sure, "0") & " sn"
    adim = "Sayfa hazýrlanýyor"
    ATIL_ADIM 0.98, "Sayfa hazýrlanýyor..."
    GoTo Bitir
Hata:
    no = Err.Number: metin = Err.Description
    Resume Bitir
Bitir:
    On Error Resume Next
    If Not oturumlar Is Nothing And AKSORA_ATIL_CALISIYOR Then
        For Each sis In oturumlar.keys
            Set ses = oturumlar(sis)
            If Not ses.FindById("wnd[1]", False) Is Nothing Then ses.FindById("wnd[1]/tbar[0]/btn[12]").Press
            ' SAP hafizasindaki malzeme (MAT) bosaltilir; yoksa sonraki MB52 stok okumalari tek malzemeyle calisir.
            ses.StartTransaction "MB51"
            AKSORA_SAP_MALZEME_TEMIZLE ses
            ses.FindById("wnd[0]").SendVKey 0
            ses.StartTransaction "SESSION_MANAGER"
        Next sis
    End If
    AKSORA_SAP_OLE_SESSIZ False
    AKSORA_ARKA_PLAN_BITIR
    If AKSORA_ATIL_CALISIYOR Then application.EnableEvents = ev
    application.StatusBar = False
    If no = 0 Then
        ATIL_GOSTER "TUM"
        ozet = ATIL_OZET_METNI()
    End If
    If mAtilKart Then AKSORA_BEKLE_KAPAT
    mAtilKart = False
    AKSORA_ATIL_CALISIYOR = False
    AKSORA_ADMIN_IPTAL = False
    On Error GoTo 0
    If no <> 0 Then
        MsgBox "Atýl stok SAP okumasý tamamlanamadý." & vbCrLf & vbCrLf & "Adým: " & adim & vbCrLf & "Hata: " & metin & vbCrLf & vbCrLf & _
            "Önceki atýl stok kaydý deðiþtirilmedi.", vbExclamation, "AKSORA | ATIL STOK"
    ElseIf Len(hatalar) > 0 Then
        MsgBox "Atýl stok SAP okumasý kýsmen tamamlandý." & vbCrLf & "Okunan ve kaydedilen: " & Join(tamam.keys, " + ") & vbCrLf & _
            "Süre: " & AKSORA_SURE_METNI(sure) & vbCrLf & vbCrLf & "Okunamayan (eski kaydý korunur):" & hatalar & vbCrLf & vbCrLf & ozet, vbExclamation, "AKSORA | ATIL STOK"
    ElseIf adet > 0 Then
        MsgBox "Atýl stok SAP okumasý tamamlandý." & vbCrLf & "Süre: " & AKSORA_SURE_METNI(sure) & vbCrLf & vbCrLf & ozet, vbInformation, "AKSORA | ATIL STOK"
    End If
End Sub

'---------- ATIL STOK: hesap ----------

Private Function ATIL_DURUM_ADI(ByVal durum As Long) As String
    Select Case durum
        Case 3: ATIL_DURUM_ADI = "ATIL"
        Case 2: ATIL_DURUM_ADI = "3 AY KALDI"
        Case 1: ATIL_DURUM_ADI = "6 AY KALDI"
        Case 0: ATIL_DURUM_ADI = "NORMAL"
        Case Else: ATIL_DURUM_ADI = "SORGULANMADI"
    End Select
End Function

' Kalemler: Array(0 il, 1 sistem, 2 UY, 3 malzeme, 4 tanim, 5 kategori, 6 stok, 7 birim, 8 stok degeri, 9 riskli girisin tarihi,
'   10 durum (-1 sorgulanmadi, 0 normal, 1 6 ay, 2 3 ay, 3 atil), 11 gun metni, 12 stok degisimi, 13 oneri ili, 14 oneri nedeni,
'   15 depolar, 16 stogu dustu mu, 17 gonderilecek, 18 oncelik, 19 deger (1 6 ay, 2 3 ay, 3 atil), 20 miktar (ayni sira),
'   21 riskli miktar, 22 riskli deger)
' bilgi: Array(okuma CDP, okuma EPP, sorgulanmayan, stogu dusen, stok tarihleri, eski kural kaydi var mi)
Public Function ATIL_HESAPLA(ByRef bilgi As Variant) As Collection
    Dim tum As Object, kayit As Object, okuma As Variant, c As Collection, il As Variant, s As Object, k As Variant
    Dim uy As String, mal As String, sis As String, o As Variant, kr As Variant, durum As Long, q() As Double
    Dim gunMetin As String, girisMetin As String, degisim As String, qq As Variant, quy As String, enIyi As Double
    Dim oIl As String, oMetin As String, qs As Double, sorgusuz As Long, dusen As Long, tarihler As String, ok As Double, s2 As Object
    Dim sarf6 As Double, oSarf As Double, oStok As Double, oMik As Double, oOnc As String, birim As String, bd As Double
    Dim risk As Double, dustu As Boolean, tv As Variant, tq As Variant
    If AN_ONB_GECERLI() Then
        If Not mOnbHes Is Nothing Then Set ATIL_HESAPLA = mOnbHes: bilgi = mOnbBilgi: Exit Function
    End If
    Set c = New Collection
    Set tum = ATIL_TUM_STOK()
    ATIL_KARSILASTIR tum
    Set kayit = ATIL_KAYIT_OKU(okuma)
    For Each il In ADM_ILLER()
        If tum(CStr(il))(1) > 0 Then
            tarihler = tarihler & "  " & Y_IL_ADI(CStr(il)) & " " & Format$(tum(CStr(il))(1), "dd.mm.yyyy")
        Else
            tarihler = tarihler & "  " & Y_IL_ADI(CStr(il)) & " -"
        End If
        Set s = tum(CStr(il))(0)
        For Each k In s.keys
            AKSORA_BEKLE_NABIZ
            uy = Left$(CStr(k), InStr(CStr(k), "|") - 1): mal = Mid$(CStr(k), InStr(CStr(k), "|") + 1)
            sis = ATIL_SISTEM(uy)
            o = s(k)
            If sis = "CDP" Then ok = okuma(0) Else ok = okuma(1)
            oIl = vbNullString: oMetin = vbNullString: degisim = vbNullString: gunMetin = vbNullString: girisMetin = vbNullString
            oSarf = 0: oStok = 0: oMik = 0: oOnc = vbNullString: birim = CStr(o(2)): risk = 0: dustu = False
            tv = Array(0#, 0#, 0#, 0#): tq = Array(0#, 0#, 0#, 0#)
            If o(0) > 0 Then bd = o(1) / o(0) Else bd = 0
            If kayit.Exists(CStr(k)) And ok > 0 Then
                kr = kayit(CStr(k))
                durum = ATIL_YAS(o(0), CStr(kr(1)), kr(2), q, gunMetin, girisMetin, kr(9))
                tq = Array(0#, q(1), q(2), q(3))
                tv = Array(0#, q(1) * bd, q(2) * bd, q(3) * bd)
                risk = q(1) + q(2) + q(3)
                If o(0) > kr(5) + 0.0005 Then
                    degisim = "ARTTI"
                ElseIf o(0) < kr(5) - 0.0005 Then
                    degisim = "DÜÞTÜ": dustu = True: dusen = dusen + 1
                Else
                    degisim = "DEÐÝÞMEDÝ"
                End If
                ' Transfer onerisi (ayni sistem): son 6 ayda bu malzemeyi kullanan iller icinden eksigi en buyuk olan
                ' (6 aylik kullanim - stogu). YUKSEK: stogu 6 aylik kullanimindan az; DUSUK: stogu yetiyor.
                If risk > 0.0000001 Then
                    For Each qq In ADM_ILLER()
                        If CStr(qq) <> CStr(il) Then
                            quy = AKSORA_IL_TESIS(CStr(qq), sis)
                            If kayit.Exists(quy & "|" & mal) Then
                                sarf6 = kayit(quy & "|" & mal)(3)
                                If sarf6 > 0 Then
                                    qs = 0
                                    Set s2 = tum(CStr(qq))(0)
                                    If s2.Exists(quy & "|" & mal) Then qs = s2(quy & "|" & mal)(0)
                                    If Len(oIl) = 0 Or sarf6 - qs > enIyi Or (sarf6 - qs = enIyi And sarf6 > oSarf) Then
                                        enIyi = sarf6 - qs: oIl = CStr(qq): oSarf = sarf6: oStok = qs
                                    End If
                                End If
                            End If
                        End If
                    Next qq
                    If Len(oIl) > 0 Then
                        If oSarf > oStok + 0.0005 Then
                            oOnc = "YÜKSEK": oMik = application.Min(risk, oSarf - oStok)
                        Else
                            oOnc = "DÜÞÜK": oMik = application.Min(risk, oSarf)
                        End If
                        oMetin = "Son 6 ayda " & ADM_ADET(oSarf) & " " & birim & " kullandý; deposunda " & _
                            IIf(oStok > 0, ADM_ADET(oStok) & " " & birim & " var.", "hiç yok.")
                    End If
                End If
            Else
                durum = -1: sorgusuz = sorgusuz + 1
            End If
            c.Add Array(CStr(il), sis, uy, mal, CStr(o(3)), CStr(o(4)), o(0), birim, o(1), girisMetin, durum, gunMetin, degisim, oIl, oMetin, o(5), _
                dustu, oMik, oOnc, tv, tq, risk, risk * bd)
        Next k
    Next il
    bilgi = Array(okuma(0), okuma(1), sorgusuz, dusen, Trim$(tarihler), mAtilEski)
    Set ATIL_HESAPLA = c
    If AN_ONB_GECERLI() Then Set mOnbHes = c: mOnbBilgi = bilgi
End Function

Private Function ATIL_OZET_METNI() As String
    Dim c As Collection, bilgi As Variant, x As Variant, t(0 To 3) As Double, a(0 To 3) As Long, n As Long, j As Long
    Set c = ATIL_HESAPLA(bilgi)
    For Each x In c
        If x(10) >= 1 Then
            ' Durum bazli (sayfa kartlariyla ayni): malzeme en yasli basamaginda bir kez sayilir.
            j = CLng(x(10))
            t(j) = t(j) + x(19)(j): a(j) = a(j) + 1
            If Len(x(13)) > 0 Then n = n + 1
        End If
    Next x
    ATIL_OZET_METNI = "ATIL: " & a(3) & " kalem, " & ADM_TL(t(3)) & vbCrLf & _
        "3 AY KALDI: " & a(2) & " kalem, " & ADM_TL(t(2)) & vbCrLf & _
        "6 AY KALDI: " & a(1) & " kalem, " & ADM_TL(t(1)) & vbCrLf & _
        "Transfer önerisi: " & n & " kalem"
End Function

'---------- ATIL STOK: sayfa ----------
Public Sub AKSORA_ATIL_AC()
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Atýl stok sayfasý hazýrlanýyor...")
    On Error GoTo son
    ATIL_GOSTER vbNullString
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Atýl stok sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_ATIL_IL_SEC()
    Dim ac As Boolean, no As Long, metin As String, il As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error Resume Next
    il = ThisWorkbook.Worksheets(ATIL_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(il) = 0 Then il = "TUM"
    ac = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Atýl stok sayfasý hazýrlanýyor...")
    On Error GoTo son
    ATIL_GOSTER il
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Atýl stok sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Sub ATIL_GOSTER(ByVal il As String, Optional ByVal gorunum As String = "")
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String
    ev = application.EnableEvents: hesap = application.Calculation
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    AN_ONB_AC
    Set ws = ATIL_SAYFA_KUR()
    If Len(gorunum) > 0 Then ws.Unprotect "": ws.Range("BX21").Value2 = gorunum
    If Len(il) = 0 Then il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = "TUM"
    ATIL_CIZ ws, il
    ws.Visible = xlSheetVisible
    mYonlendirme = True
    ws.Select Replace:=True
    mYonlendirme = False
    AKSORA_YATIRIM_GORUNUM ws
Cikis:
    ' Temizlik hatasi Hata'ya donup sonsuz donguye girmesin.
    On Error Resume Next
    AN_ONB_KAPAT
    mYonlendirme = False
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "ATIL_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

' Secili satirdaki malzemenin atil hesabinin kaniti: uretim yerindeki son 24 ay girisleri (yeni -> eski),
' her girisin stokta kalan payi ve yasi, girisle karsilanmayan kisim, sarf. MB51 ile elle karsilastirma icin.
Public Sub AKSORA_ATIL_KANIT()
    Dim ws As Worksheet, r As Long, ilAd As String, sis As String, mal As String, il As String, x As Variant, uy As String
    Dim kayit As Object, okuma As Variant, kr As Variant, s As Object, td As Date, o As Variant, stok As Double, birim As String
    Dim q() As Double, gm As String, gi As String, durum As Long, p As Variant, i As Long, j As Long, n As Long
    Dim tt() As Double, mm() As Double, a As Double, b As Double, kalan As Double, al As Double, sinif As String
    Dim s24 As Double, s21 As Double, s18 As Double, m As String, satir As String, gizli As Long, kart As Boolean
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error GoTo Hata
    Set ws = ActiveSheet
    If ws.Name <> ATIL_SAYFA Then Exit Sub
    r = ActiveCell.Row
    ilAd = Trim$(CStr(ws.Cells(r, 1).Value2)): sis = UCase$(Trim$(CStr(ws.Cells(r, 2).Value2))): mal = Y_KOD_NORM(ws.Cells(r, 3).Value2)
    For Each x In ADM_ILLER()
        If Y_IL_ADI(CStr(x)) = ilAd Then il = CStr(x)
    Next x
    If Len(il) = 0 Or (sis <> "CDP" And sis <> "EPP") Or Len(mal) = 0 Then
        MsgBox "Önce TRANSFER ÖNERÝLERÝ ya da ATIL LÝSTESÝ tablosunda bir malzeme satýrýna týklayýn, sonra KANIT düðmesine basýn.", vbInformation, "AKSORA | ATIL KANIT"
        Exit Sub
    End If
    kart = AKSORA_BEKLE_AC("AKSORA  |  ATIL KANIT", mal & " hesabý hazýrlanýyor...", 0.4)
    uy = AKSORA_IL_TESIS(il, sis)
    Set kayit = ATIL_KAYIT_OKU(okuma)
    If Not kayit.Exists(uy & "|" & mal) Then
        If kart Then AKSORA_BEKLE_KAPAT
        MsgBox mal & " için " & sis & " SAP okumasý kaydý yok.", vbInformation, "AKSORA | ATIL KANIT"
        Exit Sub
    End If
    kr = kayit(uy & "|" & mal)
    Set s = ATIL_STOK_OKU(il, td)
    If s.Exists(uy & "|" & mal) Then
        o = s(uy & "|" & mal): stok = o(0): birim = CStr(o(2))
        m = mal & "  " & CStr(o(3)) & vbCrLf & ilAd & " " & sis & " (" & uy & ")  •  Stok: " & ADM_ADET(stok) & " " & birim & vbCrLf & _
            "Depolar: " & ATIL_DEPO_METIN(o(5)) & vbCrLf & vbCrLf
    Else
        m = mal & vbCrLf & ilAd & " " & sis & " (" & uy & ")  •  Stok: 0" & vbCrLf & vbCrLf
    End If
    durum = ATIL_YAS(stok, CStr(kr(1)), kr(2), q, gm, gi, kr(9))
    s24 = CDbl(DateAdd("m", -24, Date)): s21 = CDbl(DateAdd("m", -21, Date)): s18 = CDbl(DateAdd("m", -18, Date))
    ' Girisler yeni -> eski; stok en yeni giristen baslayarak dagitilir (ATIL_YAS ile ayni).
    If Len(CStr(kr(1))) > 0 Then
        p = Split(CStr(kr(1)), ";")
        ReDim tt(0 To UBound(p)): ReDim mm(0 To UBound(p))
        For i = 0 To UBound(p)
            If InStr(p(i), "=") = 9 Then
                tt(n) = CDbl(DateSerial(Val(Left$(p(i), 4)), Val(Mid$(p(i), 5, 2)), Val(Mid$(p(i), 7, 2))))
                mm(n) = Val(Mid$(p(i), 10)): n = n + 1
            End If
        Next i
        For i = 1 To n - 1
            a = tt(i): b = mm(i): j = i - 1
            Do While j >= 0
                If tt(j) >= a Then Exit Do
                tt(j + 1) = tt(j): mm(j + 1) = mm(j): j = j - 1
            Loop
            tt(j + 1) = a: mm(j + 1) = b
        Next i
    End If
    If kr(9) >= 0 Then
        ' Yeni kural: okumada 24 aydan eski stok (sarf / hurda / satisla azalmamis) once atil, katmanlar eskiden yeniye.
        m = m & "24 AY ÖNCE DEPODA OLAN VE SARFLA AZALMAYAN STOK (nakiller yaþý deðiþtirmez): " & ADM_ADET(kr(9)) & " " & birim & _
            "  " & ChrW(8594) & " ATIL" & vbCrLf
        kalan = stok - application.Min(stok, kr(9))
        For i = 0 To (n \ 2) - 1
            a = tt(i): tt(i) = tt(n - 1 - i): tt(n - 1 - i) = a
            b = mm(i): mm(i) = mm(n - 1 - i): mm(n - 1 - i) = b
        Next i
        m = m & "SON 24 AYIN GERÇEK GÝRÝÞLERÝ ve nakille gelen katmanlar (eski " & ChrW(8594) & " yeni)  •  stokta kalan pay" & vbCrLf
    Else
        m = m & "SON 24 AY GÝRÝÞLERÝ (yeni " & ChrW(8594) & " eski)  •  stokta kalan pay" & vbCrLf
        kalan = stok
    End If
    If n = 0 Then m = m & "  Giriþ yok." & vbCrLf
    For i = 0 To n - 1
        al = mm(i)
        If al > kalan Then al = kalan
        If al < 0 Then al = 0
        kalan = kalan - al
        If tt(i) < s24 Then
            sinif = "ATIL"
        ElseIf tt(i) < s21 Then
            sinif = "3 AY KALDI"
        ElseIf tt(i) < s18 Then
            sinif = "6 AY KALDI"
        Else
            sinif = "normal"
        End If
        satir = "  " & Format$(CDate(tt(i)), "dd.mm.yyyy") & "   +" & ADM_ADET(mm(i)) & "   " & ChrW(8594) & " stokta " & ADM_ADET(al) & IIf(al > 0, "  (" & sinif & ")", "")
        If i < 8 Then m = m & satir & vbCrLf Else gizli = gizli + 1
    Next i
    If gizli > 0 Then m = m & "  ... ve " & gizli & " giriþ daha" & vbCrLf
    If kalan > 0.0000001 Then
        m = m & "  Giriþlerle karþýlanmayan: " & ADM_ADET(kalan) & " " & birim & "  " & ChrW(8594) & " 24 aydan eski (ATIL)" & vbCrLf
        If kr(2) > 0 Then
            m = m & "  2-5 yýl önceki son giriþ: " & Format$(CDate(Int(kr(2))), "dd.mm.yyyy") & vbCrLf
        Else
            m = m & "  Son 5 yýlda giriþ yok." & vbCrLf
        End If
    End If
    m = m & vbCrLf & "SONUÇ: " & ATIL_DURUM_ADI(durum) & "   •   ATIL " & ADM_ADET(q(3)) & "  •  3 AY " & ADM_ADET(q(2)) & "  •  6 AY " & ADM_ADET(q(1)) & _
        IIf(Len(gm) > 0, "   •   " & gm, "") & vbCrLf
    m = m & "Son 6 ay sarf: " & ADM_ADET(CDbl(kr(3))) & IIf(kr(4) > 0, "  (son sarf " & Format$(CDate(Int(kr(4))), "dd.mm.yyyy") & ")", "") & vbCrLf & vbCrLf
    If kr(9) >= 0 Then
        m = m & "MB51: ÜY " & uy & ", giriþ / sarf / hurda / satýþ / nakil hareketleri, " & Format$(DateAdd("m", -24, Date), "dd.mm.yyyy") & " - " & Format$(Date, "dd.mm.yyyy") & _
            ". Atýl yalnýz sarf (201-292), hurda (551-556) ve satýþla (601) düþer; nakil / depo aktarýmý / ters kayýt yaþý deðiþtirmez; " & _
            "yeni giriþ yalnýz 101 / 105 / 501 / 561 (nakil sipariþinin 101 giriþi hariç)."
    Else
        m = m & "MB51: ÜY " & uy & ", ÝTü 101-106/501/561/301-306, " & Format$(DateAdd("m", -24, Date), "dd.mm.yyyy") & " - " & _
            Format$(Date, "dd.mm.yyyy") & " (311 depo transferi giriþ sayýlmaz). Eski kural kaydý: ATIL STOK'ta SAP'DEN OKU ile yenileyin."
    End If
    If kart Then AKSORA_BEKLE_KAPAT
    MsgBox m, vbInformation, "AKSORA | ATIL KANIT"
    Exit Sub
Hata:
    If kart Then AKSORA_BEKLE_KAPAT
    MsgBox "Kanýt hazýrlanamadý: " & Err.Description, vbExclamation, "AKSORA | ATIL KANIT"
End Sub

Public Sub AKSORA_ATIL_GORUNUM()
    Dim ac As Boolean, no As Long, metin As String, gor As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error Resume Next
    gor = ThisWorkbook.Worksheets(ATIL_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(gor) = 0 Then gor = "OZET"
    ac = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Atýl stok sayfasý hazýrlanýyor...")
    On Error GoTo son
    ATIL_GOSTER vbNullString, gor
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Atýl stok sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

' Transfer onerileri PDF: gecici cikti sayfasinda ozet + tablo (kurum yazicisina uygun acik gri / siyah),
' filtre uygulanmissa yalniz gorunen satirlar. Yatay, tek sayfa genisligi, baslik satiri her sayfada.
Public Sub AKSORA_ATIL_TRANSFER_PDF()
    Dim ws As Worksheet, cs As Worksheet, onceki As Object, adres As String, yol As String, il As String, ilAd As String, metin As String
    Dim v As Variant, a() As Variant, kol As Variant, hedef As Object, k As Variant, r As Long, n As Long, c As Long, ilk As Long
    Dim yuksek As Long, toplam As Double, ozet As String, ev As Boolean, sc As Boolean, da As Boolean, no As Long
    Dim anah() As String, idx() As Long, adlar() As String, kart As Boolean
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ev = application.EnableEvents: sc = application.ScreenUpdating: da = application.DisplayAlerts
    On Error GoTo Hata
    Set ws = ThisWorkbook.Worksheets(ATIL_SAYFA)
    adres = CStr(ws.Range("BX22").Value2)
    If Len(adres) = 0 Or CStr(ws.Range("BX21").Value2) <> "TRANSFER" Then
        MsgBox "Önce TRANSFER ÖNERÝLERÝ sekmesini açýn.", vbInformation, "AKSORA | ATIL STOK": Exit Sub
    End If
    il = CStr(ws.Range("BX20").Value2)
    If il = "TUM" Or Len(il) = 0 Then ilAd = "Tüm Ýller" Else ilAd = Y_IL_ADI(il)
    ' Gorunen satirlar: Nereden, Malzeme, Tanim, Depo, Riskli miktar, Riskli deger, Durum, Nereye, Gonderilecek, Oncelik, Neden (Sistem cikmaz).
    v = ws.Range(adres).Value2
    ilk = ws.Range(adres).Row
    kol = Array(1, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12)
    ReDim a(1 To UBound(v, 1), 1 To 11)
    Set hedef = CreateObject("Scripting.Dictionary"): hedef.CompareMode = vbTextCompare
    For r = 2 To UBound(v, 1)
        If Not ws.Rows(ilk + r - 1).Hidden Then
            n = n + 1
            For c = 0 To 10: a(n, c + 1) = v(r, kol(c)): Next c
            toplam = toplam + ATIL_HUCRE_SAYI(v(r, 7))
            If CStr(v(r, 11)) = "YÜKSEK" Then yuksek = yuksek + 1
            hedef(CStr(v(r, 9))) = hedef(CStr(v(r, 9))) + 1
        End If
    Next r
    If n = 0 Then MsgBox "Yazdýrýlacak satýr yok (filtreyi kontrol edin).", vbInformation, "AKSORA | ATIL STOK": Exit Sub
    kart = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "PDF hazýrlanýyor (" & n & " satýr)...", 0.3)
    ' Nereye ozeti (cok olandan aza)
    ReDim anah(1 To hedef.Count): ReDim idx(1 To hedef.Count): ReDim adlar(1 To hedef.Count)
    r = 0
    For Each k In hedef.keys
        r = r + 1: idx(r) = r: adlar(r) = CStr(k)
        anah(r) = Format$(99999 - hedef(k), "00000") & CStr(k)
    Next k
    Y_SIRALA anah, idx, 1, hedef.Count
    For r = 1 To hedef.Count
        ozet = ozet & IIf(r > 1, "   •   ", "") & adlar(idx(r)) & ": " & hedef(adlar(idx(r))) & " kalem"
    Next r
    application.EnableEvents = False: application.ScreenUpdating = False: application.DisplayAlerts = False
    Set onceki = ActiveSheet
    Set cs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    With cs.Cells.Font
        .Name = "Aptos": .Size = 9: .Color = vbBlack
    End With
    cs.Range("A1").Value2 = "ATIL STOK TRANSFER ÖNERÝLERÝ   |   " & ilAd
    cs.Range("A1").Font.Size = 14: cs.Range("A1").Font.bold = True
    cs.Range("A2").Value2 = "Çoruh EDAÞ  •  Malzeme Stok Birimi  •  " & Format$(Now, "dd.mm.yyyy hh:nn") & _
        "  •  Atýl: 24 aydan eski stok (D, K ve yüklenici depolarý)  •  Öneri: ayný sistemde son 6 ayda bu malzemeyi kullanan il"
    cs.Range("A2").Font.Color = RGB(64, 64, 64)
    cs.Range("A3").Value2 = "ÖZET:  " & n & " öneri   •   Toplam riskli deðer: " & ADM_TL(toplam) & "   •   YÜKSEK öncelik: " & yuksek & "   •   DÜÞÜK öncelik: " & (n - yuksek)
    cs.Range("A3").Font.bold = True: cs.Range("A3").Font.Size = 10
    cs.Range("A4").Value2 = "NEREYE:  " & ozet
    cs.Range("A5").Value2 = "YÜKSEK: alacak ilin deposu 6 aylýk kullanýmýna yetmiyor; gönderilecek = eksik kadar.   DÜÞÜK: alacak ilin stoðu yetiyor."
    cs.Range("A5").Font.Italic = True: cs.Range("A5").Font.Color = RGB(64, 64, 64)
    cs.Range("A7:K7").Value2 = Array("Nereden", "Malzeme", "Taným", "Depo", "Riskli miktar", "Riskli deðer", "Durum", "Nereye", "Gönderilecek", "Öncelik", "Neden")
    With cs.Range("A7:K7")
        .Font.bold = True: .Interior.Color = RGB(217, 217, 217)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .WrapText = True
    End With
    cs.Rows(7).RowHeight = 24
    cs.Range(cs.Cells(8, 2), cs.Cells(7 + n, 2)).NumberFormat = "@"
    cs.Range("A8").Resize(n, 11).Value2 = a
    With cs.Range(cs.Cells(7, 1), cs.Cells(7 + n, 11))
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(166, 166, 166)
        .VerticalAlignment = xlCenter
    End With
    cs.Range(cs.Rows(8), cs.Rows(7 + n)).RowHeight = 15
    cs.Range(cs.Cells(8, 4), cs.Cells(7 + n, 4)).WrapText = True
    ' Kesirsiz miktarda virgul gosterilmez (ekrandaki tablolarla ayni bicim).
    AKSORA_V13_MIKTAR_BICIMI cs.Range(cs.Cells(8, 5), cs.Cells(7 + n, 5))
    cs.Range(cs.Cells(8, 6), cs.Cells(7 + n, 6)).NumberFormat = "#,##0.00 ""TL"""
    cs.Range(cs.Cells(8, 1), cs.Cells(7 + n, 2)).HorizontalAlignment = xlCenter
    cs.Range(cs.Cells(8, 4), cs.Cells(7 + n, 4)).HorizontalAlignment = xlCenter
    cs.Range(cs.Cells(8, 7), cs.Cells(7 + n, 10)).HorizontalAlignment = xlCenter
    cs.Range(cs.Cells(8, 7), cs.Cells(7 + n, 10)).Font.bold = True
    cs.Range(cs.Cells(7, 6), cs.Cells(7 + n, 6)).HorizontalAlignment = xlRight
    kol = Array(9, 11, 32, 20, 9, 13, 10, 10, 11, 8, 41)
    For c = 0 To 10: cs.Columns(c + 1).ColumnWidth = kol(c): Next c
    For r = 8 To 7 + n
        If Len(CStr(cs.Cells(r, 4).Value2)) > 20 Then cs.Rows(r).AutoFit
    Next r
    yol = AKSORA_KAYIT_KLASORU() & application.PathSeparator & "ATIL_TRANSFER_" & IIf(il = "TUM" Or Len(il) = 0, "TUM_ILLER", il) & "_" & Format$(Now, "yyyymmdd_hhnn") & ".pdf"
    On Error Resume Next
    With cs.PageSetup
        .PrintArea = cs.Range(cs.Cells(1, 1), cs.Cells(7 + n, 11)).Address
        .PrintTitleRows = "$7:$7"
        .Orientation = xlLandscape
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .LeftMargin = application.InchesToPoints(0.3): .RightMargin = application.InchesToPoints(0.3)
        .TopMargin = application.InchesToPoints(0.4): .BottomMargin = application.InchesToPoints(0.5)
        .CenterFooter = "Sayfa &P / &N"
        .LeftFooter = "AKSORA  •  Atýl Stok Transfer Önerileri  •  " & ilAd
    End With
    On Error GoTo Hata
    cs.ExportAsFixedFormat Type:=xlTypePDF, Filename:=yol, Quality:=xlQualityStandard, IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True
Cikis:
    On Error Resume Next
    If Not cs Is Nothing Then cs.Delete
    If Not onceki Is Nothing Then onceki.Activate
    If kart Then AKSORA_BEKLE_KAPAT
    application.DisplayAlerts = da: application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then MsgBox "PDF oluþturulamadý: " & metin, vbExclamation, "AKSORA | ATIL STOK"
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    Resume Cikis
End Sub

' Malzemenin bulundugu tum depolar ve miktarlari: "D001 (3), K002 (5)".
Private Function ATIL_DEPO_METIN(ByVal dp As Object) As String
    Dim k As Variant, n As Long
    For Each k In dp.keys
        n = n + 1
        ATIL_DEPO_METIN = ATIL_DEPO_METIN & IIf(n > 1, ", ", "") & CStr(k) & " (" & ADM_ADET(CDbl(dp(k)(1))) & ")"
    Next k
End Function

Public Function AKSORA_ATIL_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> ATIL_SAYFA Then Exit Function
    AKSORA_ATIL_SAYFA = (CStr(sh.Range("BX1").Value2) = ATIL_ETIKET)
End Function

' Sayfa musteri rapor sayfasinin basligiyla kurulur (veri tasinmaz).
Private Function ATIL_SAYFA_KUR() As Worksheet
    Dim ws As Worksheet, kaynak As Worksheet, gor As XlSheetVisibility, onceki As Collection, sh As Object, varmi As Boolean
    Dim da As Boolean
    Set ws = ADM_WS(ATIL_SAYFA)
    If Not ws Is Nothing Then
        If CStr(ws.Range("BX1").Value2) <> ATIL_ETIKET Then Err.Raise vbObjectError + 2360, , "Ayný isimde baþka bir sayfa var: " & ATIL_SAYFA
        Set ATIL_SAYFA_KUR = ws
        Exit Function
    End If
    Set kaynak = ADM_WS("M_CDP_RAPOR")
    If kaynak Is Nothing Then Err.Raise vbObjectError + 2361, , "Sayfa þablonu (M_CDP_RAPOR) bulunamadý."
    da = application.DisplayAlerts: application.DisplayAlerts = False
    gor = kaynak.Visible
    kaynak.Visible = xlSheetVisible
    Set onceki = New Collection
    For Each sh In ThisWorkbook.Sheets
        onceki.Add sh.Name, sh.Name
    Next sh
    kaynak.Copy After:=kaynak
    For Each sh In ThisWorkbook.Sheets
        varmi = False
        On Error Resume Next
        varmi = (Len(onceki(sh.Name)) > 0)
        On Error GoTo 0
        If Not varmi Then Set ws = sh: Exit For
    Next sh
    kaynak.Visible = gor
    application.DisplayAlerts = da
    If ws Is Nothing Then Err.Raise vbObjectError + 2362, , "Kopya sayfa bulunamadý."
    ws.Name = ATIL_SAYFA
    ws.Unprotect ""
    ws.Range("BX1:BX40").ClearContents
    ws.Range("BX1").Value2 = ATIL_ETIKET
    On Error Resume Next
    ws.Move After:=AKSORA_SAYFA("YÜKLENÝCÝ_RAPOR")
    On Error GoTo 0
    Set ATIL_SAYFA_KUR = ws
End Function

Private Sub ATIL_DURUM_RENK(ByVal r As Range)
    Y_DURUM_KF r, "ATIL", RGB(220, 38, 38), RGB(255, 255, 255)
    Y_DURUM_KF r, "3 AY KALDI", RGB(254, 215, 170), RGB(154, 52, 18)
    Y_DURUM_KF r, "6 AY KALDI", RGB(254, 243, 199), RGB(146, 64, 14)
    r.HorizontalAlignment = xlCenter
End Sub

Private Sub ATIL_CIZ(ByVal ws As Worksheet, ByVal ilSec As String)
    Dim c As Collection, bilgi As Variant, x As Variant, w As Double, s As Shape, y As Double, kw As Double, bw As Double
    Dim i As Long, j As Long, r As Long, a1 As Long, n As Long, k As Variant, o As Variant, t As Variant, il As Variant
    Dim kpiT(0 To 3) As Double, kpiA(0 To 3) As Long, oneriA As Long, oneriT As Double, kats As Variant, katD As Object
    Dim karne As Object, kapsam As Object, dp As Object, dk As Variant, anah() As String, idx() As Long, satir() As Variant
    Dim liste As Collection, sw As Double, enAz As Double, enCok As Double, ayrim As Boolean
    Dim gec As Boolean, okMetin As String, kod As String, tablo() As Variant
    Dim gor As String, yuksek As Long, gAd As Variant, gKod As Variant, bw2 As Double, t2 As Long, pay As Double
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    ' Sablondan gelen AKSORA amblemi (filigran) bu sayfada kullanilmaz.
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("ANA_PANELE_DON")
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | ATIL STOK  |  " & IIf(ilSec = "TUM", "Tüm Ýller", Y_IL_ADI(ilSec))
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    sw = application.Max(170, w - 1285)
    Y_KOLONLAR ws, Array(90, 60, 95, 230, 140, 95, 115, 105, 125, 105, 125, sw)
    ws.Range("BX20").Value2 = ilSec
    gor = CStr(ws.Range("BX21").Value2)
    ' Varsayilan gorunum NE YAPILMALI; transfer ayrintisi TRANSFER LISTESI sayfasinda.
    If gor <> "LISTE" And gor <> "OZET" Then gor = "ISLEM"
    Set c = ATIL_HESAPLA(bilgi)
    ' kapsam degeri (atil orani icin) ve karne
    Set kapsam = CreateObject("Scripting.Dictionary"): kapsam.CompareMode = vbTextCompare
    Set karne = CreateObject("Scripting.Dictionary"): karne.CompareMode = vbTextCompare
    Set katD = CreateObject("Scripting.Dictionary"): katD.CompareMode = vbTextCompare
    Set liste = New Collection
    For Each x In c
        If ilSec = "TUM" Or x(0) = ilSec Then
            ' karne anahtari: tum illerde il, tek ilde depo
            If ilSec = "TUM" Then
                kod = x(0)
                kapsam(kod) = kapsam(kod) + x(8)
            Else
                Set dp = x(15)
                For Each dk In dp.keys
                    kapsam(x(1) & "|" & dk) = kapsam(x(1) & "|" & dk) + dp(dk)(2)
                    If Not karne.Exists(x(1) & "|" & dk) Then karne.Add x(1) & "|" & dk, Array(CStr(dp(dk)(0)), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
                Next dk
            End If
            If x(10) >= 1 Then
                ' DURUM BAZLI: malzeme en yasli basamaginda (Durum sutunu) bir kez sayilir; deger o basamagin degeridir.
                ' Kart = Durum filtresi + ilgili deger sutunu. Daha genc kalan kisim (ornek: ATIL malzemenin 21-24 aylik kismi)
                ' kartlara girmez, listede bilgi olarak yazilir.
                t2 = CLng(x(10))
                kpiT(t2) = kpiT(t2) + x(19)(t2): kpiA(t2) = kpiA(t2) + 1
                If Len(x(13)) > 0 Then oneriA = oneriA + 1: oneriT = oneriT + x(22)
                If x(18) = "YÜKSEK" Then yuksek = yuksek + 1
                liste.Add x
                ' kategori: Array(atil kalem, atil deger, 3ay kalem, 3ay deger, 6ay kalem, 6ay deger, stogu dusen, riskli kalem)
                If Not katD.Exists(x(5)) Then katD.Add x(5), Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
                o = katD(x(5))
                t2 = CLng(x(10)): j = (3 - t2) * 2: o(j) = o(j) + 1: o(j + 1) = o(j + 1) + x(19)(t2)
                If x(16) Then o(6) = o(6) + 1
                o(7) = o(7) + 1
                katD(x(5)) = o
                ' karne: Array(ad, atil kalem, atil deger, 3ay kalem, 3ay deger, 6ay kalem, 6ay deger, stogu dusen, riskli kalem)
                If ilSec = "TUM" Then
                    If Not karne.Exists(kod) Then karne.Add kod, Array(Y_IL_ADI(kod), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
                    o = karne(kod)
                    t2 = CLng(x(10)): j = (3 - t2) * 2: o(1 + j) = o(1 + j) + 1: o(2 + j) = o(2 + j) + x(19)(t2)
                    If x(16) Then o(7) = o(7) + 1
                    o(8) = o(8) + 1
                    karne(kod) = o
                Else
                    ' Depo karnesi: riskli deger depolara stok payiyla dagitilir.
                    Set dp = x(15)
                    For Each dk In dp.keys
                        o = karne(x(1) & "|" & dk)
                        If x(6) > 0 Then pay = dp(dk)(1) / x(6) Else pay = 0
                        t2 = CLng(x(10)): j = (3 - t2) * 2: o(1 + j) = o(1 + j) + 1: o(2 + j) = o(2 + j) + x(19)(t2) * pay
                        If x(16) Then o(7) = o(7) + 1
                        o(8) = o(8) + 1
                        karne(x(1) & "|" & dk) = o
                    Next dk
                End If
            End If
        End If
    Next x
    If ilSec = "TUM" Then
        For Each il In ADM_ILLER()
            If Not karne.Exists(CStr(il)) Then karne.Add CStr(il), Array(Y_IL_ADI(CStr(il)), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
        Next il
    End If
    gec = (bilgi(0) > 0 Or bilgi(1) > 0)

    '--- KPI
    ws.Range("BZ21").Value2 = ADM_TL_KISA(kpiT(3)) & "  •  " & kpiA(3) & " kalem"
    ws.Range("BZ22").Value2 = ADM_TL_KISA(kpiT(2)) & "  •  " & kpiA(2) & " kalem"
    ws.Range("BZ23").Value2 = ADM_TL_KISA(kpiT(1)) & "  •  " & kpiA(1) & " kalem"
    ' 4. kart: NE YAPILMALI hesabindan satis / hurda / iade adayi (hicbir ilde kullanilmayan atil).
    t = Array(0#, 0#)
    For Each x In ATIL_ISLEM_HESAPLA(c, ilSec)
        If x(0) = 5 Then t(0) = t(0) + 1: t(1) = t(1) + x(7)
    Next x
    ws.Range("BZ24").Value2 = ADM_TL(t(1)) & "  •  " & t(0) & " kalem"
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 30: ws.Rows(9).RowHeight = 20: ws.Rows(10).RowHeight = 30: ws.Rows(11).RowHeight = 8
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "ATIL (24 AYDAN ESKÝ STOK)", "$BZ$21", RGB(220, 38, 38)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "3 AY KALDI (21-24 AY)", "$BZ$22", RGB(234, 88, 12)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "6 AY KALDI (18-21 AY)", "$BZ$23", RGB(202, 138, 4)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "SAT / HURDA / ÝADE ADAYI", "$BZ$24", RGB(124, 58, 237)
    For i = 1 To 4
        Set s = Y_SEKIL(ws, "Y_KPI_DEGER_" & i)
        If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 13
    Next i

    '--- il secimi ve islemler
    y = ws.Rows(8).top + 1
    bw = application.Min(118, (w - 2 * 150 - 7 * 6) / 6)
    i = 0
    For Each il In Array("TUM", "ARTVIN", "TRABZON", "GUMUSHANE", "GIRESUN", "RIZE")
        Set s = Y_DUGME(ws, "ATIL_IL_" & i, IIf(CStr(il) = "TUM", "TÜM ÝLLER", ATIL_IL_BUYUK(CStr(il))), i * (bw + 6), y, bw, 28, _
            IIf(CStr(il) = ilSec, RGB(0, 125, 110), RGB(148, 163, 184)), "AKSORA_ATIL_IL_SEC")
        s.AlternativeText = CStr(il)
        i = i + 1
    Next il
    Y_DUGME ws, "ATIL_YENILE", "YENÝLE", w - 300 - 6, y, 150, 28, RGB(20, 103, 173), "AKSORA_ATIL_AC"
    Y_DUGME ws, "ATIL_SAP", "SAP'DEN OKU (MB51)", w - 150, y, 150, 28, RGB(12, 45, 79), "AKSORA_ATIL_SAP_OKU"
    Y_DUGME ws, "ATIL_EXCEL", "EXCEL'E AKTAR", w - 450 - 12, y, 150, 28, RGB(33, 115, 70), "AKSORA_ATIL_EXCEL"
    If gec Then
        okMetin = "Atýl: eldeki stoðun 24 aydan eski giriþe ait kýsmý  •  D, K ve yüklenici depolarý   |   SAP okumasý: CDP " & _
            IIf(bilgi(0) > 0, Format$(bilgi(0), "dd.mm.yyyy"), "-") & "  •  EPP " & IIf(bilgi(1) > 0, Format$(bilgi(1), "dd.mm.yyyy"), "-") & _
            "   |   Stok verisi: " & bilgi(4)
        If bilgi(3) > 0 Then okMetin = okMetin & "   |   Stoðu düþen: " & bilgi(3) & " kalem"
        If bilgi(2) > 0 Then okMetin = okMetin & "   |   SAP okumasýndan sonra gelen " & bilgi(2) & " kalem sonraki okumada deðerlendirilecek"
    ElseIf bilgi(5) Then
        okMetin = "Atýl kuralý deðiþti (giriþ yaþý + yüklenici depolarý). Saðdaki 'SAP'DEN OKU (MB51)' ile yeniden okuyun (SAP'de CDP ve EPP oturumu açýk olmalý)."
    Else
        okMetin = "Henüz SAP okumasý yok. Saðdaki 'SAP'DEN OKU (MB51)' düðmesine basýn (SAP'de CDP ve EPP oturumu açýk olmalý)."
    End If
    ws.Range("A9").Value2 = okMetin
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = True: .Color = IIf(gec, RGB(100, 116, 139), RGB(185, 28, 28)): .bold = Not gec
    End With
    ws.Range("A9").VerticalAlignment = xlCenter
    If gec Then AN_YAS_YAZ ws, AN_EN_ESKI(CDbl(bilgi(0)), CDbl(bilgi(1))), "ATIL STOK (MB51)"
    If Not gec Then GoTo son

    '--- gorunum sekmeleri: ne yapilmali / ozet / liste (tek bolum gosterilir, sayfa kisa kalir). TRANSFER LISTESI dugmesi yok:
    ' o liste atil disi (fazla stok, kritik stok) kazanclari da icerir; atil transferleri NE YAPILMALI'da.
    If Not Y_SEKIL(ws, "ATIL_GOR_3") Is Nothing Then Y_SEKIL(ws, "ATIL_GOR_3").Delete
    gAd = Array("NE YAPILMALI", "ÖZET  •  kategori ve karne", "ATIL LÝSTESÝ  •  " & liste.Count & " kalem")
    gKod = Array("ISLEM", "OZET", "LISTE")
    bw2 = (w - 2 * 8) / 3
    y = ws.Rows(10).top + 1
    For i = 0 To 2
        If CStr(gKod(i)) = "GIT" Then
            Set s = Y_DUGME(ws, "ATIL_GOR_" & i, CStr(gAd(i)), i * (bw2 + 8), y, bw2, 28, RGB(39, 160, 94), "AKSORA_TRANSFER_AC")
            s.TextFrame2.TextRange.Font.Size = 11
        Else
            Set s = Y_DUGME(ws, "ATIL_GOR_" & i, CStr(gAd(i)), i * (bw2 + 8), y, bw2, 28, _
                IIf(CStr(gKod(i)) = gor, RGB(12, 45, 79), RGB(226, 232, 240)), "AKSORA_ATIL_GORUNUM")
            s.TextFrame2.TextRange.Font.Size = 11
            If CStr(gKod(i)) <> gor Then s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(12, 45, 79)
        End If
        s.AlternativeText = CStr(gKod(i))
    Next i
    If gor = "ISLEM" Then
        ATIL_ISLEM_CIZ ws, c, ilSec
        GoTo son
    End If
    If gor <> "OZET" Then GoTo ayrinti

    '--- kategori ozeti
    r = 12
    Y_BOLUM ws, r, "KATEGORÝ ÖZETÝ", "Malzeme Durum'una göre (en yaþlý kýsmý) bir kez sayýlýr; TOPLAM satýrý üstteki kartlarla aynýdýr.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Kategori", "Kalem", "ATIL kalem", "ATIL deðeri", "3 AY kalem", _
        "3 AY deðeri", "6 AY kalem", "6 AY deðeri", "Toplam risk deðeri", "Risk payý", "Stoðu düþen", "Yorum")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    kats = Array("KABLO", "DÝREK", "PANO", "HÜCRE", "TRAFO", "DÝÐER")
    enCok = kpiT(1) + kpiT(2) + kpiT(3)
    For i = 0 To 5
        r = r + 1
        ws.Cells(r, 1).Value2 = kats(i)
        If katD.Exists(kats(i)) Then o = katD(kats(i)) Else o = Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
        ws.Cells(r, 2).Value2 = o(7)
        ws.Cells(r, 3).Value2 = o(0): ws.Cells(r, 4).Value2 = o(1)
        ws.Cells(r, 5).Value2 = o(2): ws.Cells(r, 6).Value2 = o(3)
        ws.Cells(r, 7).Value2 = o(4): ws.Cells(r, 8).Value2 = o(5)
        ws.Cells(r, 9).Value2 = o(1) + o(3) + o(5)
        If enCok > 0 Then ws.Cells(r, 10).Value2 = (o(1) + o(3) + o(5)) / enCok Else ws.Cells(r, 10).Value2 = 0
        ws.Cells(r, 11).Value2 = o(6)
        If o(7) = 0 Then
            ws.Cells(r, 12).Value2 = "Riskli malzeme yok"
        ElseIf o(1) >= o(3) And o(1) >= o(5) Then
            ws.Cells(r, 12).Value2 = "Aðýrlýk atýlda: transfer / ihtiyaç kontrolü"
        Else
            ws.Cells(r, 12).Value2 = "Atýla yaklaþýyor: kullaným planlayýn"
        End If
    Next i
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12))
    ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 22
    r = r + 1
    ws.Cells(r, 1).Value2 = "TOPLAM"
    For j = 2 To 9
        ws.Cells(r, j).Formula = "=SUM(" & ws.Range(ws.Cells(a1, j), ws.Cells(r - 1, j)).Address(False, False) & ")"
    Next j
    ws.Cells(r, 10).Value2 = IIf(enCok > 0, 1, 0)
    ws.Cells(r, 11).Formula = "=SUM(" & ws.Range(ws.Cells(a1, 11), ws.Cells(r - 1, 11)).Address(False, False) & ")"
    Y_TOPLAM_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12))
    ws.Rows(r).RowHeight = 22
    ws.Range(ws.Cells(a1, 1), ws.Cells(r, 1)).Font.bold = True
    ws.Range(ws.Cells(a1, 1), ws.Cells(r, 1)).IndentLevel = 1
    ws.Range(ws.Cells(a1, 2), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 11), ws.Cells(r, 11)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).NumberFormat = "#,##0.00 ""TL"""
    ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).NumberFormat = "#,##0.00 ""TL"""
    ws.Range(ws.Cells(a1, 8), ws.Cells(r, 9)).NumberFormat = "#,##0.00 ""TL"""
    ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(a1, 3), ws.Cells(r, 4)).Font.Color = RGB(185, 28, 28)
    I_FIRE_ISI ws.Range(ws.Cells(a1, 9), ws.Cells(r - 1, 9))

    '--- il / depo karnesi
    r = r + 2
    If ilSec = "TUM" Then
        Y_BOLUM ws, r, "ÝL KARNESÝ", "Atýl oraný = atýl deðer / kapsamdaki (D, K ve yüklenici depolarý) stok deðeri. Sýra: atýl oraný düþükten yükseðe.", 12
    Else
        Y_BOLUM ws, r, "DEPO KARNESÝ  –  " & Y_IL_ADI(ilSec), "Riskli malzemelerin depolara daðýlýmý. Sýra: toplam risk deðeri yüksekten düþüðe.", 12
    End If
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array(IIf(ilSec = "TUM", "Ýl", "Depo"), IIf(ilSec = "TUM", "Kalem", "Sistem"), _
        "ATIL kalem", "ATIL deðeri", "3 AY kalem", "3 AY deðeri", "6 AY kalem", "6 AY deðeri", "Toplam risk deðeri", "Atýl oraný", _
        "Stoðu düþen", IIf(ilSec = "TUM", "Deðerlendirme", "Depo adý"))
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    n = karne.Count
    If n > 0 Then
        ReDim anah(1 To n): ReDim idx(1 To n): ReDim satir(1 To n)
        i = 0
        For Each k In karne.keys
            i = i + 1: idx(i) = i: satir(i) = k
            o = karne(k)
            If ilSec = "TUM" Then
                If kapsam(CStr(k)) > 0 Then t = o(2) / kapsam(CStr(k)) Else t = 0
                anah(i) = Format$(Round(t * 1000000, 0), "000000000000") & CStr(k)
            Else
                anah(i) = Format$(999999999999# - Round(o(2) + o(4) + o(6), 0), "000000000000") & CStr(k)
            End If
        Next k
        Y_SIRALA anah, idx, 1, n
        enAz = -1: enCok = -1
        For i = 1 To n
            k = satir(idx(i)): o = karne(k)
            r = r + 1
            If kapsam(CStr(k)) > 0 Then t = o(2) / kapsam(CStr(k)) Else t = 0
            If ilSec = "TUM" Then
                ws.Cells(r, 1).Value2 = o(0)
                ws.Cells(r, 2).Value2 = o(8)
                If enAz < 0 Then enAz = t
                enCok = t
            Else
                ws.Cells(r, 1).NumberFormat = "@": ws.Cells(r, 1).Value2 = Mid$(CStr(k), InStr(CStr(k), "|") + 1)
                ws.Cells(r, 2).Value2 = Left$(CStr(k), InStr(CStr(k), "|") - 1)
                ws.Cells(r, 12).Value2 = o(0)
            End If
            ws.Cells(r, 3).Value2 = o(1): ws.Cells(r, 4).Value2 = o(2)
            ws.Cells(r, 5).Value2 = o(3): ws.Cells(r, 6).Value2 = o(4)
            ws.Cells(r, 7).Value2 = o(5): ws.Cells(r, 8).Value2 = o(6)
            ws.Cells(r, 9).Value2 = o(2) + o(4) + o(6)
            ws.Cells(r, 10).Value2 = t
            ws.Cells(r, 11).Value2 = o(7)
        Next i
        If ilSec = "TUM" Then
            ayrim = (enCok > enAz + 0.0005)
            For i = 1 To n
                t = ws.Cells(a1 + i - 1, 10).Value2
                If i = 1 And ayrim Then
                    ws.Cells(a1 + i - 1, 12).Value2 = ChrW(9733) & " EN ÝYÝ"
                ElseIf i = n And ayrim Then
                    ws.Cells(a1 + i - 1, 12).Value2 = ChrW(9660) & " EN KÖTÜ"
                ElseIf t < 0.05 Then
                    ws.Cells(a1 + i - 1, 12).Value2 = "ÝYÝ"
                ElseIf t < 0.15 Then
                    ws.Cells(a1 + i - 1, 12).Value2 = "ORTA"
                Else
                    ws.Cells(a1 + i - 1, 12).Value2 = "ZAYIF"
                End If
            Next i
        End If
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12))
        ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 22
        ws.Range(ws.Cells(a1, 1), ws.Cells(r, 1)).Font.bold = True
        ws.Range(ws.Cells(a1, 1), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 11), ws.Cells(r, 11)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).NumberFormat = "#,##0.00 ""TL"""
        ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).NumberFormat = "#,##0.00 ""TL"""
        ws.Range(ws.Cells(a1, 8), ws.Cells(r, 9)).NumberFormat = "#,##0.00 ""TL"""
        ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).NumberFormat = "0.0%"
        ws.Range(ws.Cells(a1, 3), ws.Cells(r, 4)).Font.Color = RGB(185, 28, 28)
        I_FIRE_ISI ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9))
        If ilSec = "TUM" Then I_DURUM_RENK ws.Range(ws.Cells(a1, 12), ws.Cells(r, 12))
    End If

    GoTo son

ayrinti:
    n = liste.Count
    If gor = "TRANSFER" Then
        ' Siralama: oncelik (YUKSEK once), durum (ATIL once), deger.
        j = 0
        For Each x In liste
            If Len(x(13)) > 0 Then j = j + 1
        Next x
        r = 12
        Y_BOLUM ws, r, "TRANSFER ÖNERÝLERÝ (" & j & ")", "Ayný sistemde (CDP-CDP, EPP-EPP). YÜKSEK: alacak ilin deposu 6 aylýk kullanýmýna yetmiyor.", 10
        ws.Rows(r).RowHeight = 30
        r = r + 1
        Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Nereden", "Sistem", "Malzeme", "Taným", "Depo", _
            "Riskli miktar", "Riskli deðer", "Durum", "Nereye", "Gönderilecek", "Öncelik", "Neden")
        ws.Rows(r).RowHeight = 30
        a1 = r
        If j = 0 Then
            r = r + 1
            ws.Cells(r, 1).Value2 = "Öneri yok: riskli malzemeleri ayný sistemde son 6 ayda kullanan baþka il bulunmadý."
            ws.Cells(r, 1).Font.Italic = True: ws.Cells(r, 1).Font.Color = RGB(100, 116, 139)
        Else
            ReDim anah(1 To j): ReDim idx(1 To j): ReDim satir(1 To j)
            i = 0
            For Each x In liste
                If Len(x(13)) > 0 Then
                    i = i + 1: idx(i) = i: satir(i) = x
                    anah(i) = IIf(x(18) = "YÜKSEK", "0", "1") & CStr(9 - x(10)) & Format$(999999999999# - Round(x(22), 0), "000000000000") & x(0) & x(3)
                End If
            Next x
            Y_SIRALA anah, idx, 1, j
            ReDim tablo(1 To j, 1 To 12)
            For i = 1 To j
                x = satir(idx(i))
                tablo(i, 1) = Y_IL_ADI(CStr(x(0))): tablo(i, 2) = x(1): tablo(i, 3) = CStr(x(3)): tablo(i, 4) = x(4)
                tablo(i, 5) = ATIL_DEPO_METIN(x(15))
                tablo(i, 6) = x(21): tablo(i, 7) = Round(x(22), 2)
                tablo(i, 8) = ATIL_DURUM_ADI(CLng(x(10)))
                tablo(i, 9) = Y_IL_ADI(CStr(x(13)))
                tablo(i, 10) = ADM_ADET(CDbl(x(17))) & " " & x(7)
                tablo(i, 11) = x(18)
                tablo(i, 12) = x(14)
            Next i
            ATIL_TABLO_YAZ ws, a1 + 1, tablo
            r = a1 + j
            Y_TABLO_GOVDE ws.Range(ws.Cells(a1 + 1, 1), ws.Cells(r, 12))
            ws.Range(ws.Rows(a1 + 1), ws.Rows(r)).RowHeight = 20
            ws.Range(ws.Cells(a1 + 1, 1), ws.Cells(r, 1)).Font.bold = True
            ws.Range(ws.Cells(a1 + 1, 2), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
            ws.Range(ws.Cells(a1 + 1, 5), ws.Cells(r, 5)).HorizontalAlignment = xlCenter
            ' Depo: tum depolar gorunur; uzun listede satir yuksekligi metne gore acilir.
            ws.Range(ws.Cells(a1 + 1, 5), ws.Cells(r, 5)).WrapText = True
            For i = a1 + 1 To r
                If Len(CStr(ws.Cells(i, 5).Value2)) > 24 Then
                    ws.Rows(i).AutoFit
                    If ws.Rows(i).RowHeight < 20 Then ws.Rows(i).RowHeight = 20
                End If
            Next i
            ws.Range(ws.Cells(a1 + 1, 9), ws.Cells(r, 11)).HorizontalAlignment = xlCenter
            ws.Range(ws.Cells(a1 + 1, 4), ws.Cells(r, 4)).WrapText = False
            ws.Range(ws.Cells(a1 + 1, 12), ws.Cells(r, 12)).WrapText = False
            AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1 + 1, 6), ws.Cells(r, 6))
            ws.Range(ws.Cells(a1 + 1, 7), ws.Cells(r, 7)).NumberFormat = "#,##0.00 ""TL"""
            ATIL_DURUM_RENK ws.Range(ws.Cells(a1 + 1, 8), ws.Cells(r, 8))
            With ws.Range(ws.Cells(a1 + 1, 9), ws.Cells(r, 10))
                .Font.bold = True: .Font.Color = RGB(20, 103, 173)
            End With
            Y_DURUM_KF ws.Range(ws.Cells(a1 + 1, 11), ws.Cells(r, 11)), "YÜKSEK", RGB(220, 252, 231), RGB(21, 128, 61)
            Y_DURUM_KF ws.Range(ws.Cells(a1 + 1, 11), ws.Cells(r, 11)), "DÜÞÜK", RGB(241, 245, 249), RGB(100, 116, 139)
            ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12)).AutoFilter
            ' PDF cikti: basliktan son satira (filtrede gizlenen satirlar basilmaz).
            ws.Range("BX22").Value2 = ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12)).Address
            Set s = Y_DUGME(ws, "ATIL_PDF", "PDF ÇIKTI", w - 150, ws.Rows(12).top + 1, 150, 28, RGB(15, 118, 110), "AKSORA_ATIL_TRANSFER_PDF")
            Set s = Y_DUGME(ws, "ATIL_KANIT", "SEÇÝLÝ MALZEME: KANIT", w - 150 - 8 - 190, ws.Rows(12).top + 1, 190, 28, RGB(20, 103, 173), "AKSORA_ATIL_KANIT")
        End If
    Else
        ' tum riskli malzemeler
        r = 12
        Y_BOLUM ws, r, "ATIL VE ATILA YAKLAÞAN MALZEMELER (" & n & ")", "Durum = stoðun en yaþlý kýsmý. Deðer sütunlarý yalnýz o kýsmý gösterir: sütun toplamý ve " & _
            "Durum filtresi üstteki kartla aynýdýr. Daha genç kalan kýsým son sütunda bilgi olarak yazar.", 12
        ws.Rows(r).RowHeight = 30
        r = r + 1
        Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Ýl", "Sistem", "Malzeme", "Taným", "Kategori", _
            "Stok", "Durum miktarý", "Atýl deðer", "3 ay kaldý deðer", "6 ay kaldý deðer", "Durum", "Riskli giriþ  •  gün sayacý  •  genç kalan kýsým")
        ws.Rows(r).RowHeight = 30
        a1 = r
        If n = 0 Then
            r = r + 1
            ws.Cells(r, 1).Value2 = "Atýl ya da atýla yaklaþan malzeme yok."
            ws.Cells(r, 1).Font.Italic = True: ws.Cells(r, 1).Font.Color = RGB(100, 116, 139)
        Else
            ReDim anah(1 To n): ReDim idx(1 To n): ReDim satir(1 To n)
            i = 0
            For Each x In liste
                i = i + 1: idx(i) = i: satir(i) = x
                anah(i) = CStr(9 - x(10)) & Format$(999999999999# - Round(x(22), 0), "000000000000") & x(0) & x(3)
            Next x
            Y_SIRALA anah, idx, 1, n
            ReDim tablo(1 To n, 1 To 12)
            For i = 1 To n
                x = satir(idx(i))
                ATIL_SATIR tablo, i, x
            Next i
            ATIL_TABLO_YAZ ws, a1 + 1, tablo
            r = a1 + n
            ATIL_TABLO_BICIM ws, a1 + 1, r
            ws.Range(ws.Cells(a1 + 1, 11), ws.Cells(r, 11)).HorizontalAlignment = xlCenter
            ws.Range(ws.Cells(a1 + 1, 12), ws.Cells(r, 12)).HorizontalAlignment = xlLeft
            ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12)).AutoFilter
            Set s = Y_DUGME(ws, "ATIL_KANIT", "SEÇÝLÝ MALZEME: KANIT", w - 190, ws.Rows(12).top + 1, 190, 28, RGB(20, 103, 173), "AKSORA_ATIL_KANIT")
        End If
    End If
son:
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Sub

Private Sub ATIL_SATIR(ByRef tablo() As Variant, ByVal r As Long, ByVal x As Variant)
    tablo(r, 1) = Y_IL_ADI(CStr(x(0)))
    tablo(r, 2) = x(1)
    tablo(r, 3) = CStr(x(3))
    tablo(r, 4) = x(4)
    tablo(r, 5) = x(5)
    tablo(r, 6) = x(6)
    ' Kartlarla ayni (durum bazli): yalniz Durum basamaginin miktari ve degeri; x(20) miktar, x(19) deger (1: 6 ay, 2: 3 ay, 3: atil).
    Dim s As Long
    s = CLng(x(10))
    tablo(r, 7) = Round(x(20)(s), 3)
    tablo(r, 11 - s) = CDbl(x(19)(s))
    tablo(r, 11) = ATIL_DURUM_ADI(s)
    tablo(r, 12) = CStr(x(9)) & IIf(Len(CStr(x(11))) > 0, "  •  " & CStr(x(11)), "") & ATIL_GENC_METIN(x)
End Sub

' Durum basamagindan daha genc riskli kisim (ornek: ATIL malzemenin 18-24 aylik kismi): kartlara girmez, bilgi.
Private Function ATIL_GENC_METIN(ByVal x As Variant) As String
    Dim s As Long, t As String
    s = CLng(x(10))
    If s >= 3 Then If x(20)(2) > 0.0000001 Then t = t & ", 3 ay kalan " & ADM_ADET(Round(x(20)(2), 3)) & " " & x(7) & " (" & ADM_TL(x(19)(2)) & ")"
    If s >= 2 Then If x(20)(1) > 0.0000001 Then t = t & ", 6 ay kalan " & ADM_ADET(Round(x(20)(1), 3)) & " " & x(7) & " (" & ADM_TL(x(19)(1)) & ")"
    If Len(t) > 0 Then ATIL_GENC_METIN = "  •  ayrýca" & Mid$(t, 2)
End Function

' Durum basamagindan genc riskli kismin degeri.
Private Function ATIL_GENC_DEGER(ByVal x As Variant) As Double
    If x(10) >= 3 Then ATIL_GENC_DEGER = x(19)(2)
    If x(10) >= 2 Then ATIL_GENC_DEGER = ATIL_GENC_DEGER + x(19)(1)
End Function

' Malzeme kodu ve tarih metin olarak yazilir (bastaki sifirlar / tarih donusumu olmaz).
Private Sub ATIL_TABLO_YAZ(ByVal ws As Worksheet, ByVal a1 As Long, ByRef tablo() As Variant)
    Dim m As Long
    m = UBound(tablo, 1)
    ws.Range(ws.Cells(a1, 3), ws.Cells(a1 + m - 1, 3)).NumberFormat = "@"
    ws.Range(ws.Cells(a1, 12), ws.Cells(a1 + m - 1, 12)).NumberFormat = "@"
    ws.Cells(a1, 1).Resize(m, 12).Value2 = tablo
End Sub

Private Sub ATIL_TABLO_BICIM(ByVal ws As Worksheet, ByVal a1 As Long, ByVal r As Long)
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12))
    ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 20
    ws.Range(ws.Cells(a1, 1), ws.Cells(r, 1)).Font.bold = True
    ws.Range(ws.Cells(a1, 2), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).WrapText = False
    ws.Range(ws.Cells(a1, 12), ws.Cells(r, 12)).WrapText = False
    AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6))
    AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7))
    ws.Range(ws.Cells(a1, 7), ws.Cells(r, 8)).Font.bold = True
    ws.Range(ws.Cells(a1, 8), ws.Cells(r, 10)).NumberFormat = "#,##0.00 ""TL"""
    ATIL_DURUM_RENK ws.Range(ws.Cells(a1, 11), ws.Cells(r, 11))
End Sub

' Bir sistemin bes uretim yeri. Her uretim yerinde: 1) son 24 ayin butun hareketleri (sistemin tum malzemeleri), 3) son 6 ay
' sarfi; sonra katmanlar bes uretim yeri birlikte (ATIL_SIMULE: atil yalniz sarfla duser, nakil yasi tasir); 2) eski stogu
' olanlarda 24-60 ay onceki son giris.
' Basarida bos, hatada "adim | hata" doner (diger sistem etkilenmez).
'---------- ATIL STOK: "atil yalniz sarfla duser" katman hesabi ----------
' MB51 hareket sinifi. G gercek giris (101 nakil siparisi girisi ise havuzdan gelir), GI giris iptali,
' S sarf / hurda / satis ve iptalleri (atili yalniz bunlar dusurur), T nakil: uretim yerleri arasi, depo yerleri arasi,
' nakil siparisi (351 / 641-646), ozel stok (411-416), durum degisikligi; D diger (envanter farki vb.).
Private Function ATIL_HAREKET_SINIF(ByVal itu As String) As String
    Select Case Trim$(itu)
        Case "101", "105", "501", "561": ATIL_HAREKET_SINIF = "G"
        Case "102", "106", "502", "562": ATIL_HAREKET_SINIF = "GI"
        Case "201", "202", "221", "222", "241", "242", "261", "262", "281", "282", "291", "292", _
             "551", "552", "553", "554", "555", "556", "601", "602": ATIL_HAREKET_SINIF = "S"
        Case "301", "302", "303", "304", "305", "306", "309", "310", "311", "312", "313", "314", "315", "316", _
             "321", "322", "323", "324", "325", "326", "331", "332", "333", "334", "335", "336", "341", "342", "343", "344", _
             "349", "350", "351", "352", "411", "412", "413", "414", "415", "416", "641", "642", "643", "644", "645", "646"
            ATIL_HAREKET_SINIF = "T"
        Case Else: ATIL_HAREKET_SINIF = "D"
    End Select
End Function

' Katman listesi: Collection of Array(tarih, miktar), tarihe gore artan. Tarih 0 = 24 ay penceresinden once depoda olan stok.
Private Sub ATIL_KAT_EKLE(ByVal c As Collection, ByVal t As Double, ByVal q As Double)
    Dim i As Long
    If q <= 0.0000001 Then Exit Sub
    For i = c.Count To 1 Step -1
        If c(i)(0) = t Then
            q = q + c(i)(1): c.Remove i
            If i > c.Count Then c.Add Array(t, q) Else c.Add Array(t, q), , i
            Exit Sub
        ElseIf c(i)(0) < t Then
            If i = c.Count Then c.Add Array(t, q) Else c.Add Array(t, q), , , i
            Exit Sub
        End If
    Next i
    If c.Count = 0 Then c.Add Array(t, q) Else c.Add Array(t, q), , 1
End Sub

' q kadar katman alir (eskiden = True: en eski katmandan, False: en yeniden). Alinanlar 'alinan'a eklenir (Nothing: atilir).
Private Function ATIL_KAT_AL(ByVal c As Collection, ByVal q As Double, ByVal eskiden As Boolean, ByVal alinan As Collection) As Double
    Dim i As Long, a As Double, x As Variant
    Do While q > 0.0000001 And c.Count > 0
        If eskiden Then i = 1 Else i = c.Count
        x = c(i)
        a = x(1)
        If a > q Then a = q
        c.Remove i
        If x(1) - a > 0.0000001 Then
            If c.Count = 0 Then
                c.Add Array(x(0), x(1) - a)
            ElseIf eskiden Then
                c.Add Array(x(0), x(1) - a), , 1
            Else
                c.Add Array(x(0), x(1) - a)
            End If
        End If
        If Not alinan Is Nothing Then ATIL_KAT_EKLE alinan, x(0), a
        q = q - a: ATIL_KAT_AL = ATIL_KAT_AL + a
    Loop
End Function


Private Function ATIL_KOLEKSIYON(ByVal d As Object, ByVal k As String) As Collection
    If Not d.Exists(k) Then d.Add k, New Collection
    Set ATIL_KOLEKSIYON = d(k)
End Function

' Bir sistemin (CDP / EPP) bes uretim yeri birlikte. 24 ay penceresinin basindaki stok (= bugunku stok - penceredeki net hareket)
' eski katmandir (tarih 0). Hareketler gun gun islenir (MB51 saat vermez; gun icinde sabit sira):
'  0 nakil stokuna satiri (alici uretim yerinde, depo bos: 351 / 641 +) -> alicida beklenen nakil miktari
'  1 girisler: 101 once beklenen naklden dusulur (nakil siparisi girisi), kalani gercek giris (yeni katman); sarf iptali geri
'  2 nakil cikislari (301-306, 351, 641...): en eski katman nakil havuzuna (malzeme bazinda, 60 gun)
'  3 nakil girisleri ve nakil siparisi 101'leri: havuzdan tarihiyle (havuz bossa giris tarihiyle)
'  4 sarf / hurda / satis en eski katmandan (atili yalniz bunlar dusurur), giris iptali en yeniden
' Kapsam disi depoya (yuklenici disi PB / G vb.) gelen nakil girisi havuzdan duser. Sonda fark son giris tarihiyle esitlenir.
' satlar: UY -> Collection of Array(malzeme, tarih, miktar, ITu, depo, degerleme). sonucK(UY|malzeme) = Array(katman metni, eski stok)
Private Sub ATIL_SIMULE(ByVal sis As String, ByVal tum As Object, ByVal satlar As Object, ByVal sonucK As Object, ByRef bilgi As String)
    Dim il As Variant, uy As String, s As Object, k As Variant, x As Variant, ev() As Variant, anah() As String, idx() As Long
    Dim n As Long, i As Long, net As Object, kat As Object, havuz As Object, tuk As Object, c As Collection, tmp As Collection
    Dim q As Double, sinif As String, faz As String, stk As Double, top As Double, t As String, eskiQ As Double, y As Variant
    Dim duzelt As Long, nTasi As Long, nSto As Long, al As Double, mevcut As Object, kk As String, bek As Object
    Dim itu As String, dp As String, ic As Boolean, tr As Boolean, gun As Double, sonP As Object, s3 As Collection, b As Collection
    Dim r As Double, e As Variant, z As Variant
    Set net = CreateObject("Scripting.Dictionary"): net.CompareMode = vbTextCompare
    Set kat = CreateObject("Scripting.Dictionary"): kat.CompareMode = vbTextCompare
    Set havuz = CreateObject("Scripting.Dictionary"): havuz.CompareMode = vbTextCompare
    Set tuk = CreateObject("Scripting.Dictionary"): tuk.CompareMode = vbTextCompare
    Set bek = CreateObject("Scripting.Dictionary"): bek.CompareMode = vbTextCompare
    Set sonP = CreateObject("Scripting.Dictionary"): sonP.CompareMode = vbTextCompare
    Set mevcut = CreateObject("Scripting.Dictionary"): mevcut.CompareMode = vbTextCompare
    For Each il In satlar.keys
        n = n + satlar(il).Count
    Next il
    If n > 0 Then
        ReDim ev(1 To n): ReDim anah(1 To n): ReDim idx(1 To n)
        n = 0
        For Each il In satlar.keys
            For Each x In satlar(il)
                q = CDbl(x(2)): itu = Trim$(CStr(x(3))): dp = UCase$(Trim$(CStr(x(4)))): sinif = ATIL_HAREKET_SINIF(itu)
                ic = ATIL_KAPSAM_MI(CStr(il), dp)
                If ic Then ic = Not ATIL_PARTI_DISI(CStr(x(5)))
                tr = (Len(dp) = 0 And q > 0 And ATIL_STO_CIKIS(itu))
                If ic Or tr Or (Len(dp) > 0 And q > 0 And (itu = "101" Or sinif = "T")) Then
                    n = n + 1
                    kk = CStr(il) & "|" & CStr(x(0))
                    If ic Then
                        net(kk) = ATIL_DS(net, kk) + q
                        If q > 0 And CDbl(x(1)) > ATIL_DS(sonP, kk) Then sonP(kk) = CDbl(x(1))
                    End If
                    If tr Then
                        faz = "0"
                    ElseIf q > 0 And sinif <> "T" Then
                        faz = "1"
                    ElseIf q < 0 And sinif = "T" Then
                        faz = "2"
                    ElseIf q > 0 Then
                        faz = "3"
                    Else
                        faz = "4"
                    End If
                    ev(n) = Array(kk, CStr(x(0)), CDbl(Int(CDbl(x(1)))), q, sinif, itu, faz, ic, tr, CStr(il))
                    anah(n) = Format$(Int(CDbl(x(1))), "000000") & faz & Format$(n, "0000000")
                    idx(n) = n
                End If
            Next x
        Next il
        If n > 1 Then Y_SIRALA anah, idx, 1, n
    End If
    ' Baslangic: penceredeki net hareketten onceki stok eski katman (tarih 0).
    For Each il In ADM_ILLER()
        uy = AKSORA_IL_TESIS(CStr(il), sis)
        Set s = tum(CStr(il))(0)
        For Each k In s.keys
            If Left$(CStr(k), Len(uy) + 1) = uy & "|" Then mevcut(CStr(k)) = CDbl(s(k)(0))
        Next k
    Next il
    For Each k In net.keys
        If Not mevcut.Exists(CStr(k)) Then mevcut(CStr(k)) = 0#
    Next k
    For Each k In mevcut.keys
        Set c = ATIL_KOLEKSIYON(kat, CStr(k))
        q = mevcut(k) - ATIL_DS(net, CStr(k))
        If q > 0.0000001 Then ATIL_KAT_EKLE c, 0#, q
    Next k
    Set s3 = New Collection
    For i = 1 To n + 1
        If i <= n Then e = ev(idx(i))
        ' Nakil girisleri (gunun nakil cikislarindan sonra, sarflardan once) havuzdan tarihiyle.
        If i > n Then
            gun = -1
        Else
            gun = CDbl(e(2))
        End If
        If s3.Count > 0 Then
            ' Ayni gun nakille gelen, o gunun sarfindan once depoya girer (yoksa sarf kaybolur).
            If gun <> CDbl(s3(1)(2)) Or CStr(e(6)) = "4" Then
                For Each z In s3
                    Set tmp = New Collection
                    al = ATIL_HAVUZ_AL(ATIL_KOLEKSIYON(havuz, CStr(z(1))), CDbl(z(3)), CDbl(z(2)), tmp)
                    If z(4) Then
                        Set c = ATIL_KOLEKSIYON(kat, CStr(z(0)))
                        For Each y In tmp: ATIL_KAT_EKLE c, CDbl(y(0)), CDbl(y(1)): Next y
                        ATIL_KAT_EKLE c, CDbl(z(2)), CDbl(z(3)) - al
                        If al > 0.0000001 Then nTasi = nTasi + 1
                    End If
                Next z
                Set s3 = New Collection
            End If
        End If
        If i > n Then Exit For
        If (i And 2047) = 0 Then AKSORA_BEKLE_NABIZ
        Set c = ATIL_KOLEKSIYON(kat, CStr(e(0)))
        q = CDbl(e(3)): itu = CStr(e(5)): ic = e(7)
        Select Case CStr(e(6))
            Case "0"
                ATIL_KOLEKSIYON(bek, CStr(e(1)) & "|" & CStr(e(9))).Add Array(CDbl(e(2)), q)
            Case "1"
                al = 0
                If itu = "101" Then
                    If bek.Exists(CStr(e(1)) & "|" & CStr(e(9))) Then al = ATIL_BEKLEYEN_DUS(bek(CStr(e(1)) & "|" & CStr(e(9))), q, CDbl(e(2)))
                End If
                If al > 0.0000001 Then s3.Add Array(CStr(e(0)), CStr(e(1)), CDbl(e(2)), al, ic): nSto = nSto + 1
                r = q - al
                If ic And r > 0.0000001 Then
                    If CStr(e(4)) = "S" Then
                        Set tmp = New Collection
                        al = ATIL_KAT_AL(ATIL_KOLEKSIYON(tuk, CStr(e(0))), r, True, tmp)
                        For Each y In tmp: ATIL_KAT_EKLE c, CDbl(y(0)), CDbl(y(1)): Next y
                        ATIL_KAT_EKLE c, CDbl(e(2)), r - al
                    Else
                        ATIL_KAT_EKLE c, CDbl(e(2)), r
                    End If
                End If
            Case "2"
                If ic Then
                    Set tmp = New Collection
                    ATIL_KAT_AL c, -q, True, tmp
                    Set b = ATIL_KOLEKSIYON(havuz, CStr(e(1)))
                    For Each y In tmp: b.Add Array(CDbl(e(2)), CDbl(y(0)), CDbl(y(1))): Next y
                End If
            Case "3"
                s3.Add Array(CStr(e(0)), CStr(e(1)), CDbl(e(2)), q, ic)
            Case Else
                If ic Then
                    If CStr(e(4)) = "S" Then
                        ATIL_KAT_AL c, -q, True, ATIL_KOLEKSIYON(tuk, CStr(e(0)))
                    Else
                        ATIL_KAT_AL c, -q, False, Nothing
                    End If
                End If
        End Select
    Next i
    ' Sonuc: katman toplami bugunku stoga esitlenir; tarih 0 olanlar eski stok, digerleri katman metni.
    For Each k In mevcut.keys
        stk = mevcut(k)
        If stk > 0.0000001 Then
            Set c = kat(CStr(k))
            top = 0
            For Each y In c: top = top + CDbl(y(1)): Next y
            If top > stk + 0.0005 Then
                ATIL_KAT_AL c, top - stk, False, Nothing: duzelt = duzelt + 1
            ElseIf top < stk - 0.0005 Then
                ATIL_KAT_EKLE c, ATIL_DS(sonP, CStr(k)), stk - top: duzelt = duzelt + 1
            End If
            t = vbNullString: eskiQ = 0
            For Each y In c
                If CDbl(y(0)) < 1 Then
                    eskiQ = eskiQ + CDbl(y(1))
                Else
                    t = t & IIf(Len(t) > 0, ";", "") & Format$(CDate(Int(CDbl(y(0)))), "yyyymmdd") & "=" & Trim$(Str$(Round(CDbl(y(1)), 6)))
                End If
            Next y
            sonucK(CStr(k)) = Array(t, eskiQ)
        End If
    Next k
    bilgi = n & " hareket, " & nTasi & " nakil giriþi tarihiyle taþýndý, " & nSto & " 101 nakil sipariþi giriþi sayýldý (alýcýda 'nakil stokuna' satýrý), " & _
        duzelt & " kalemde stok farký eþitlendi"
End Sub

Private Function ATIL_STO_CIKIS(ByVal itu As String) As Boolean
    Select Case itu
        Case "351", "641", "643", "645": ATIL_STO_CIKIS = True
    End Select
End Function

' Bekleyen nakil (Array(tarih, miktar), eskiden yeniye): 60 gunden eskiler duser; q kadar dusulur. Donus: dusulen.
Private Function ATIL_BEKLEYEN_DUS(ByVal h As Collection, ByVal q As Double, ByVal t As Double) As Double
    Dim x As Variant, a As Double
    Do While h.Count > 0
        If CDbl(h(1)(0)) >= t - 60 Then Exit Do
        h.Remove 1
    Loop
    Do While q > 0.0000001 And h.Count > 0
        x = h(1): a = CDbl(x(1))
        If a > q Then a = q
        h.Remove 1
        If CDbl(x(1)) - a > 0.0000001 Then
            If h.Count = 0 Then h.Add Array(x(0), CDbl(x(1)) - a) Else h.Add Array(x(0), CDbl(x(1)) - a), , 1
        End If
        q = q - a: ATIL_BEKLEYEN_DUS = ATIL_BEKLEYEN_DUS + a
    Loop
End Function

' Nakil havuzu (Array(cikis tarihi, katman tarihi, miktar), cikis sirasiyla): 60 gunden eski cikislar duser; q kadar alinir.
Private Function ATIL_HAVUZ_AL(ByVal h As Collection, ByVal q As Double, ByVal t As Double, ByVal hedef As Collection) As Double
    Dim x As Variant, a As Double
    Do While h.Count > 0
        If CDbl(h(1)(0)) >= t - 60 Then Exit Do
        h.Remove 1
    Loop
    Do While q > 0.0000001 And h.Count > 0
        x = h(1): a = CDbl(x(2))
        If a > q Then a = q
        h.Remove 1
        If CDbl(x(2)) - a > 0.0000001 Then
            If h.Count = 0 Then h.Add Array(x(0), x(1), CDbl(x(2)) - a) Else h.Add Array(x(0), x(1), CDbl(x(2)) - a), , 1
        End If
        ATIL_KAT_EKLE hedef, CDbl(x(1)), a
        q = q - a: ATIL_HAVUZ_AL = ATIL_HAVUZ_AL + a
    Loop
End Function


Private Function ATIL_SISTEM_OKU(ByVal ses As Object, ByVal sis As String, ByVal tum As Object, ByVal sonuc As Object, _
    ByVal bugun As Date, ByRef adet As Long, ByVal toplam As Long) As String
    Dim il As Variant, s As Object, k As Variant, uy As String, adim As String, birlesim As Object, kendi As Object, kalan As Object
    Dim mallar() As String, sat As Collection, x As Variant, gun As Object, eski As Object, sarf As Object, son6 As Object
    Dim g As Double, gk As String, tGiris() As String, tSarf() As String, tHep() As String, stokT As Date
    Dim aylar As Object, satlar As Object, kendiU As Object, sarfU As Object, son6U As Object, aylarU As Object, sonucK As Object
    Dim t As String, sb As String, p As Long, parca As Collection, bas As Date, bit As Date
    On Error GoTo Hata
    tGiris = ATIL_GIRIS_TUR(): tSarf = ATIL_SARF_TUR(): tHep = ATIL_HAREKET_TUR()
    Set satlar = CreateObject("Scripting.Dictionary"): satlar.CompareMode = vbTextCompare
    Set kendiU = CreateObject("Scripting.Dictionary"): kendiU.CompareMode = vbTextCompare
    Set sarfU = CreateObject("Scripting.Dictionary"): sarfU.CompareMode = vbTextCompare
    Set son6U = CreateObject("Scripting.Dictionary"): son6U.CompareMode = vbTextCompare
    Set aylarU = CreateObject("Scripting.Dictionary"): aylarU.CompareMode = vbTextCompare
    Set birlesim = CreateObject("Scripting.Dictionary"): birlesim.CompareMode = vbTextCompare
    For Each il In ADM_ILLER()
        uy = AKSORA_IL_TESIS(CStr(il), sis)
        Set s = tum(CStr(il))(0)
        For Each k In s.keys
            If Left$(CStr(k), Len(uy) + 1) = uy & "|" Then birlesim(Mid$(CStr(k), Len(uy) + 2)) = True
        Next k
    Next il
    For Each il In ADM_ILLER()
        uy = AKSORA_IL_TESIS(CStr(il), sis)
        Set s = tum(CStr(il))(0)
        Set kendi = CreateObject("Scripting.Dictionary"): kendi.CompareMode = vbTextCompare
        For Each k In s.keys
            If Left$(CStr(k), Len(uy) + 1) = uy & "|" Then kendi(Mid$(CStr(k), Len(uy) + 2)) = True
        Next k
        Set sarf = CreateObject("Scripting.Dictionary"): sarf.CompareMode = vbTextCompare
        Set son6 = CreateObject("Scripting.Dictionary"): son6.CompareMode = vbTextCompare
        Set aylar = CreateObject("Scripting.Dictionary"): aylar.CompareMode = vbTextCompare
        kendiU.Add uy, kendi: sarfU.Add uy, sarf: son6U.Add uy, son6: aylarU.Add uy, aylar
        ' 1) son 24 ayin butun hareketleri (sistemin butun malzemeleri: baska ilden nakille gelen / giden katmanlar icin)
        If AKSORA_ADMIN_IPTAL Then Err.Raise vbObjectError + 2350, , "Kullanýcý durdurdu."
        Set sat = New Collection
        If birlesim.Count > 0 Then
            mallar = ATIL_DIZI(birlesim)
            ' Hareketler ilin stok verisi tarihine kadar (sonraki hareketler stokta yok). Buyuk ilde tek liste SAP'yi kilitledigi icin
            ' 24 ay dort 6 aylik parcada okunur.
            stokT = CDate(Int(tum(CStr(il))(1)))
            If stokT <= 0 Or stokT > bugun Then stokT = bugun
            For p = 0 To 3
                If AKSORA_ADMIN_IPTAL Then Err.Raise vbObjectError + 2350, , "Kullanýcý durdurdu."
                bas = DateAdd("m", -24 + 6 * p, stokT)
                ' Son parca bugune kadar: son 6 ay sarfi da bu okumadan (ayri sarf sorgusu yok).
                If p = 3 Then bit = bugun Else bit = DateAdd("m", -18 + 6 * p, stokT) - 1
                adim = sis & " " & uy & " (" & Y_IL_ADI(CStr(il)) & ") 1/3: hareketler " & Format$(bas, "mm.yyyy") & "-" & _
                    Format$(bit, "mm.yyyy") & " (" & p + 1 & "/4), " & birlesim.Count & " malzeme"
                ATIL_ADIM 0.03 + 0.92 * (adet + p / 4) / toplam, adim
                Set parca = ATIL_MB51(ses, uy, mallar, bas, bit, sis & " " & uy & " 1/3 (" & p + 1 & "/4)", tHep)
                For Each x In parca
                    ' Katman hesabi stok tarihine kadar (sonraki hareketler stokta yok).
                    If CDbl(x(1)) < CDbl(stokT) + 1 Then sat.Add x
                    ' Son 6 ay sarfi (yuklenici dahil; diger illerin talebi).
                    If CDbl(x(1)) >= CDbl(DateAdd("m", -6, bugun)) And ATIL_TUR_VAR(tSarf, CStr(x(3))) Then
                        If ATIL_KAPSAM_MI(uy, CStr(x(4))) Then
                            sarf(CStr(x(0))) = ATIL_DS(sarf, CStr(x(0))) - CDbl(x(2))
                            If CDbl(x(2)) < 0 And CDbl(x(1)) > ATIL_DS(son6, CStr(x(0))) Then son6(CStr(x(0))) = CDbl(x(1))
                            ' Aylik net sarf (kritik stok: duzenli / tek seferlik sarf ayrimi).
                            If Not aylar.Exists(CStr(x(0))) Then aylar.Add CStr(x(0)), CreateObject("Scripting.Dictionary")
                            Set gun = aylar(CStr(x(0)))
                            gk = Format$(CDate(x(1)), "yyyymm")
                            gun(gk) = ATIL_DS(gun, gk) - CDbl(x(2))
                        End If
                    End If
                Next x
            Next p
            ' Yuzlerce malzemede 24 ay boyunca hic hareket gelmemesi gercek degil (gizli filtre / yetki): kayit bozulmasin.
            If kendi.Count >= 30 And sat.Count * 20 < kendi.Count Then Err.Raise vbObjectError + 2352, , _
                "MB51 " & kendi.Count & " malzeme için son 24 ayda neredeyse hiç hareket döndürmedi (" & sat.Count & " satýr; SAP seçim ekranýnda gizli filtre ya da yetki). Önceki kayýt korundu; ayrýntý AKSORA_SAP_TESHIS.txt"
        End If
        satlar.Add uy, sat
        adet = adet + 1
        adet = adet + 1
    Next il
    ' Katmanlar: bes uretim yeri birlikte (nakil yasi tasir; atil yalniz sarf / hurda / satisla duser).
    adim = sis & ": atýl katmanlarý hesaplanýyor (yalnýz sarf atýlý düþürür, nakil yaþý taþýr)"
    ATIL_ADIM 0.03 + 0.92 * adet / toplam, adim
    Set sonucK = CreateObject("Scripting.Dictionary"): sonucK.CompareMode = vbTextCompare
    ATIL_SIMULE sis, tum, satlar, sonucK, sb
    AKSORA_SAP_TESHIS_YAZ "Atýl " & sis & " katman | " & sb
    For Each il In ADM_ILLER()
        uy = AKSORA_IL_TESIS(CStr(il), sis)
        Set kendi = kendiU(uy): Set sarf = sarfU(uy): Set son6 = son6U(uy): Set aylar = aylarU(uy)
        Set eski = CreateObject("Scripting.Dictionary"): eski.CompareMode = vbTextCompare
        ' 2) eski stogu olanlar: 24-60 ay onceki son giris (ekranda "en yeni atil giris" icin)
        Set kalan = CreateObject("Scripting.Dictionary"): kalan.CompareMode = vbTextCompare
        For Each k In kendi.keys
            gk = uy & "|" & CStr(k)
            If sonucK.Exists(gk) Then
                If sonucK(gk)(1) > 0.0005 Then kalan(CStr(k)) = True
            End If
        Next k
        If kalan.Count > 0 Then
            If AKSORA_ADMIN_IPTAL Then Err.Raise vbObjectError + 2350, , "Kullanýcý durdurdu."
            adim = sis & " " & uy & " (" & Y_IL_ADI(CStr(il)) & ") 2/3: eski giriþler 2-5 yýl, " & kalan.Count & " malzeme"
            ATIL_ADIM 0.03 + 0.92 * adet / toplam, adim
            mallar = ATIL_DIZI(kalan)
            Set sat = ATIL_MB51(ses, uy, mallar, DateAdd("m", -60, bugun), DateAdd("m", -24, bugun) - 1, sis & " " & uy & " 2/3", tGiris)
            For Each x In sat
                If ATIL_KAPSAM_MI(uy, CStr(x(4))) And Not ATIL_PARTI_DISI(CStr(x(5))) Then
                    If ATIL_GIRIS_KATKI(CStr(x(3)), CDbl(x(2))) > 0 Then
                        If CDbl(x(1)) > ATIL_DS(eski, CStr(x(0))) Then eski(CStr(x(0))) = CDbl(x(1))
                    End If
                End If
            Next x
        End If
        adet = adet + 1
        For Each k In kendi.keys
            gk = uy & "|" & CStr(k)
            t = vbNullString: g = 0
            If sonucK.Exists(gk) Then t = CStr(sonucK(gk)(0)): g = CDbl(sonucK(gk)(1))
            sonuc(gk) = Array(t, ATIL_DS(eski, CStr(k)), ATIL_DS(sarf, CStr(k)), ATIL_DS(son6, CStr(k)), ATIL_AY_METIN(aylar, CStr(k)), g)
        Next k
        For Each k In sarf.keys
            If Not kendi.Exists(CStr(k)) And ATIL_DS(sarf, CStr(k)) > 0 Then _
                sonuc(uy & "|" & CStr(k)) = Array(vbNullString, 0#, ATIL_DS(sarf, CStr(k)), ATIL_DS(son6, CStr(k)), ATIL_AY_METIN(aylar, CStr(k)), 0#)
        Next k
    Next il
    Exit Function
Hata:
    ATIL_SISTEM_OKU = adim & " | " & Err.Description
End Function

'==================== SATINALMA KONTROLU (ME5A acik talepler, ME2N acik siparisler) ====================
' SAP'den (CDP ve EPP oturumu) acik satinalma talepleri ve teslim alinmamis siparisler okunur, _SATINALMA kaydina yazilir.
' Eslestirme: ayni sistemde ayni ilin serbest stogu (D / K depolari, YENI ve kullanilabilir partiler), atil stok
' (ATIL_HESAPLA) ve diger illerin serbest stogu. Stoktan karsilanabilen miktar x stok birim degeri = tasarruf (TL).

Private Function SA_GRID_ARA(ByVal o As Object) As Object
    Dim i As Long, n As Long, c As Object, tip As String, alt As String
    On Error Resume Next
    tip = o.Type: alt = o.SubType
    If tip = "GuiShell" And alt = "GridView" Then Set SA_GRID_ARA = o: Exit Function
    n = -1: n = o.Children.Count
    On Error GoTo 0
    For i = 0 To n - 1
        Set c = Nothing
        On Error Resume Next
        Set c = SA_GRID_ARA(o.Children(i))
        On Error GoTo 0
        If Not c Is Nothing Then Set SA_GRID_ARA = c: Exit Function
    Next i
End Function

Private Function SA_GRID_BUL(ByVal ses As Object) As Object
    Dim g As Object
    On Error Resume Next
    Set g = ses.FindById("wnd[0]/usr/cntlGRID1/shellcont/shell")
    If g Is Nothing Then Set g = SA_GRID_ARA(ses.FindById("wnd[0]/usr"))
    On Error GoTo 0
    Set SA_GRID_BUL = g
End Function

Private Function SA_KOLON_VAR(ByVal g As Object, ByVal id As String) As Boolean
    Dim co As Object, i As Long
    On Error Resume Next
    Set co = g.ColumnOrder
    For i = 0 To co.Count - 1
        If UCase$(CStr(co(i))) = UCase$(id) Then SA_KOLON_VAR = True: Exit Function
    Next i
End Function

' ALV duzen secimi (standart "Duzen sec" penceresi). Bulunamazsa pencere kapatilir; liste varsayilan duzenle okunur.
Private Function SA_DUZEN_YUKLE(ByVal ses As Object, ByVal g As Object, ByVal duzen As String) As Boolean
    Dim p As Object, i As Long, n As Long
    On Error Resume Next
    g.PressToolbarContextButton "&MB_VARIANT"
    g.SelectContextMenuItem "&LOAD"
    Set p = ses.FindById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell")
    If p Is Nothing Then
        ses.FindById("wnd[1]").Close
        AKSORA_SAP_TESHIS_YAZ "ME2N düzen seçimi açýlamadý (" & duzen & ")"
        Exit Function
    End If
    n = p.RowCount
    For i = 0 To n - 1
        If UCase$(Trim$(CStr(p.GetCellValue(i, "VARIANT")))) = UCase$(duzen) Then
            p.SetCurrentCell i, "TEXT"
            p.ClickCurrentCell
            If Not ses.FindById("wnd[1]", False) Is Nothing Then p.DoubleClickCurrentCell
            SA_DUZEN_YUKLE = True
            Exit For
        End If
    Next i
    If Not SA_DUZEN_YUKLE Then
        ses.FindById("wnd[1]").Close
        AKSORA_SAP_TESHIS_YAZ "ME2N düzeni bulunamadý: " & duzen
    End If
    Err.Clear
End Function

' Bir sistemin ME5A + ME2N okumasi. Donus: hata metni (bos = tamam). Basarisiz okuma listeye yarim satir birakmaz.
Private Function SA_SISTEM_OKU(ByVal ses As Object, ByVal sis As String, ByVal liste As Collection, ByRef nT As Long, ByRef nS As Long) As String
    Dim c1 As Collection, c2 As Collection, x As Variant, a() As Variant, j As Long, ilk As String, son As String
    On Error GoTo Hata
    ilk = IIf(sis = "CDP", "7151", "7051"): son = IIf(sis = "CDP", "7155", "7055")
    AKSORA_BEKLE_ILERLE IIf(sis = "CDP", 0.1, 0.55), sis & "  •  açýk satýnalma talepleri (ME5A)  (SAP yanýtý bekleniyor)"
    Set c1 = SA_ME5A(ses, ilk, son, sis)
    AKSORA_BEKLE_ILERLE IIf(sis = "CDP", 0.3, 0.75), sis & "  •  teslim alýnmamýþ sipariþler (ME2N)  (SAP yanýtý bekleniyor)"
    Set c2 = SA_ME2N(ses, ilk, son, sis)
    For Each x In c1
        ReDim a(0 To 17): a(0) = "T": a(1) = sis
        For j = 0 To UBound(x): a(j + 2) = x(j): Next j
        liste.Add a: nT = nT + 1
    Next x
    For Each x In c2
        ReDim a(0 To 17): a(0) = "S": a(1) = sis
        For j = 0 To UBound(x): a(j + 2) = x(j): Next j
        liste.Add a: nS = nS + 1
    Next x
    Exit Function
Hata:
    SA_SISTEM_OKU = Err.Description & " (" & Err.Number & ")"
End Function

' Islemi acar ve beklenen alan gorunene kadar dener. Acik kalan bilgi penceresi (wnd[1]) Iptal ile kapatilir;
' guvenlik / izin penceresine dokunulmaz, hata verilir.
Private Sub SA_TX_AC(ByVal ses As Object, ByVal tx As String, ByVal alanId As String, ByVal sis As String)
    Dim deneme As Long, p As Object, baslik As String, ekran As String, sb As String
    For deneme = 1 To 3
        On Error Resume Next
        Set p = ses.FindById("wnd[1]", False)
        If Not p Is Nothing Then
            baslik = p.Text
            If InStr(1, Y_NORM(baslik), "GUVENLIK") > 0 Or InStr(1, Y_NORM(baslik), "SECURITY") > 0 Or InStr(1, Y_NORM(baslik), "IZIN") > 0 Then
                On Error GoTo 0
                Err.Raise vbObjectError + 9810, , tx & " (" & sis & "): SAP güvenlik penceresi açýk (" & baslik & "). Pencereyi SAP'de yanýtlayýp tekrar deneyin."
            End If
            AKSORA_SAP_TESHIS_YAZ tx & " " & sis & " açýk pencere kapatýlýyor: " & baslik
            ses.FindById("wnd[1]/tbar[0]/btn[12]").Press
        End If
        Err.Clear
        If deneme = 1 Then ses.StartTransaction tx Else ses.SendCommand "/n" & tx
        On Error GoTo 0
        If Not ses.FindById(alanId, False) Is Nothing Then Exit Sub
        DoEvents
    Next deneme
    On Error Resume Next
    ekran = ses.FindById("wnd[0]").Text: sb = ses.FindById("wnd[0]/sbar").Text
    On Error GoTo 0
    AKSORA_SAP_TESHIS_YAZ tx & " " & sis & " seçim ekraný açýlmadý: ekran '" & ekran & "', durum '" & sb & "'"
    Err.Raise vbObjectError + 9811, , tx & " (" & sis & ") seçim ekraný açýlamadý. Ekran: " & ekran & IIf(Len(sb) > 0, "  •  SAP: " & sb, "")
End Sub

Private Sub SA_YAZ(ByVal ses As Object, ByVal id As String, ByVal deger As String, ByVal adim As String)
    Dim o As Object
    Set o = ses.FindById(id, False)
    If o Is Nothing Then
        AKSORA_SAP_TESHIS_YAZ adim & ": alan bulunamadý " & id
        Err.Raise vbObjectError + 9812, , adim & ": SAP ekranýnda alan bulunamadý (" & Mid$(id, InStrRev(id, "/") + 1) & ")."
    End If
    o.Text = deger
End Sub

Private Sub SA_BAS(ByVal ses As Object, ByVal id As String, ByVal adim As String)
    Dim o As Object
    Set o = ses.FindById(id, False)
    If o Is Nothing Then
        AKSORA_SAP_TESHIS_YAZ adim & ": düðme bulunamadý " & id
        Err.Raise vbObjectError + 9813, , adim & ": SAP ekranýnda Çalýþtýr düðmesi bulunamadý."
    End If
    o.Press
End Sub

Private Sub SA_ALAN_BOSALT(ByVal ses As Object, ByVal ad As String)
    On Error Resume Next
    ses.FindById("wnd[0]/usr/" & ad).Text = vbNullString
    On Error GoTo 0
End Sub

' tanim: Array(Array(anahtar, "ID1|ID2", "BASLIK1|BASLIK2"), ...). Donus: anahtar -> kolon id (bulunamazsa "").
Private Function SA_KOLONLAR(ByVal g As Object, ByVal tanim As Variant, ByVal etiket As String) As Object
    Dim d As Object, idler As Object, t As Variant, id As Variant, b As Variant, liste As String, nT As String, bul As String, nb As String
    Dim co As Object, i As Long, v As Variant
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set idler = CreateObject("Scripting.Dictionary"): idler.CompareMode = vbTextCompare
    Set co = g.ColumnOrder
    For i = 0 To co.Count - 1
        id = CStr(co(i))
        nT = vbNullString
        On Error Resume Next
        nT = Y_NORM(CStr(g.GetDisplayedColumnTitle(CStr(id))))
        On Error GoTo 0
        idler(CStr(id)) = nT
        liste = liste & " | " & CStr(id) & "=" & nT
    Next i
    AKSORA_SAP_TESHIS_YAZ etiket & " sütunlar:" & liste
    For Each t In tanim
        bul = vbNullString
        For Each id In Split(CStr(t(1)), "|")
            If Len(CStr(id)) > 0 Then If idler.Exists(CStr(id)) Then bul = CStr(id)
            If Len(bul) > 0 Then Exit For
        Next id
        ' Gruplanmis sutun (ME2N: satinalma belgesi) ColumnOrder'da olmayabilir: id hucre okumasiyla denenir.
        If Len(bul) = 0 Then
            For Each id In Split(CStr(t(1)), "|")
                If Len(CStr(id)) > 0 Then
                    v = Empty
                    On Error Resume Next
                    v = g.GetCellValue(0, CStr(id))
                    If Err.Number = 0 And Len(Trim$(CStr(v))) > 0 Then bul = CStr(id)
                    Err.Clear
                    On Error GoTo 0
                End If
                If Len(bul) > 0 Then Exit For
            Next id
        End If
        If Len(bul) = 0 Then
            For Each b In Split(CStr(t(2)), "|")
                nb = Y_NORM(CStr(b))
                For Each id In idler.keys
                    If idler(id) = nb Then bul = CStr(id): Exit For
                Next id
                If Len(bul) > 0 Then Exit For
            Next b
        End If
        d(CStr(t(0))) = bul
    Next t
    Set SA_KOLONLAR = d
End Function

' Izgara satirlari: Array(anahtar sirasinda degerler). Bos malzeme / belge satirlari (ara toplam) alinmaz.
Private Function SA_IZGARA_OKU(ByVal g As Object, ByVal kol As Object, ByVal anahtarlar As Variant) As Collection
    Dim c As Collection, n As Long, i As Long, j As Long, a() As Variant, v As Variant, idMal As String, idBel As String, gor As Object
    Set c = New Collection
    Set gor = CreateObject("Scripting.Dictionary")
    n = 0
    On Error Resume Next
    n = g.RowCount
    On Error GoTo 0
    idMal = kol("MAL"): idBel = kol("BELGE")
    For i = 0 To n - 1
        If (i Mod 25) = 0 Then
            On Error Resume Next
            g.FirstVisibleRow = i
            On Error GoTo 0
            AKSORA_BEKLE_NABIZ
        End If
        ReDim a(0 To UBound(anahtarlar))
        For j = 0 To UBound(anahtarlar)
            v = vbNullString
            If Len(kol(anahtarlar(j))) > 0 Then
                On Error Resume Next
                v = g.GetCellValue(i, kol(anahtarlar(j)))
                On Error GoTo 0
            End If
            a(j) = Trim$(CStr(v))
        Next j
        ' Ara toplam / grup satirlari ayni belge-kalemi tekrar dondurebilir: belge + kalem bir kez alinir.
        If Len(a(SA_IDX(anahtarlar, "MAL"))) > 0 Then
            If Len(a(0)) = 0 Then
                c.Add a
            ElseIf Not gor.Exists(a(0) & "|" & a(1)) Then
                gor(a(0) & "|" & a(1)) = True: c.Add a
            End If
        End If
    Next i
    Set SA_IZGARA_OKU = c
End Function

Private Function SA_IDX(ByVal anahtarlar As Variant, ByVal ad As String) As Long
    Dim j As Long
    For j = 0 To UBound(anahtarlar)
        If anahtarlar(j) = ad Then SA_IDX = j: Exit Function
    Next j
    SA_IDX = -1
End Function

Private Function SA_ME5A_ANAHTAR() As Variant
    SA_ME5A_ANAHTAR = Array("BELGE", "KALEM", "UY", "DEPO", "SAG", "MG", "MAL", "TANIM", "KISI", "MIKTAR", "BIRIM", "TARIH", _
        "SIPARIS", "DEGER", "PB", "BASLIK")
End Function

Private Function SA_ME2N_ANAHTAR() As Variant
    SA_ME2N_ANAHTAR = Array("BELGE", "KALEM", "UY", "DEPO", "SAG", "MG", "MAL", "TANIM", "KISI", "MIKTAR", "BIRIM", "TARIH", _
        "FIYAT", "ACIK", "ACIKDEGER", "PB")
End Function

' Acik satinalma talepleri (ME5A). Liste yoksa (talep yok) bos koleksiyon.
Private Function SA_ME5A(ByVal ses As Object, ByVal ilk As String, ByVal son As String, ByVal sis As String) As Collection
    Dim g As Object, kol As Object, sb As String, tip As String
    Set SA_ME5A = New Collection
    SA_TX_AC ses, "ME5A", "wnd[0]/usr/ctxtS_WERKS-LOW", sis
    SA_ALAN_BOSALT ses, "ctxtBA_BANFN-LOW": SA_ALAN_BOSALT ses, "ctxtBA_BANFN-HIGH"
    SA_ALAN_BOSALT ses, "ctxtS_MATNR-LOW": SA_ALAN_BOSALT ses, "ctxtS_MATNR-HIGH"
    SA_YAZ ses, "wnd[0]/usr/ctxtS_WERKS-LOW", ilk, "ME5A " & sis
    SA_YAZ ses, "wnd[0]/usr/ctxtS_WERKS-HIGH", son, "ME5A " & sis
    SA_BAS ses, "wnd[0]/tbar[1]/btn[8]", "ME5A " & sis
    Set g = SA_GRID_BUL(ses)
    If g Is Nothing Then
        On Error Resume Next
        sb = ses.FindById("wnd[0]/sbar").Text: tip = ses.FindById("wnd[0]/sbar").MessageType
        On Error GoTo 0
        AKSORA_SAP_TESHIS_YAZ "ME5A " & sis & " liste yok: " & sb
        If tip = "E" Or tip = "A" Then Err.Raise vbObjectError + 9801, , "ME5A (" & sis & "): " & sb
        Exit Function
    End If
    Set kol = SA_KOLONLAR(g, Array( _
        Array("BELGE", "BANFN", "SA TALEBI|SATINALMA TALEBI"), Array("KALEM", "BNFPO", "KALEM|TALEP KALEMI"), _
        Array("UY", "WERKS", "UY|URETIM YERI"), Array("DEPO", "LGORT", "DPYR|DEPO YERI"), _
        Array("SAG", "EKGRP", "SAG|SATINALMA GRUBU"), Array("MG", "MATKL", "MAL GRUBU"), _
        Array("MAL", "MATNR", "MALZEME"), Array("TANIM", "TXZ01", "KISA METIN"), _
        Array("KISI", "AFNAM", "TALEP EDEN"), Array("MIKTAR", "MENGE", "MIKTAR|TALEP MIKTARI"), _
        Array("BIRIM", "MEINS", "BIRIM|OB|OLCU BIRIMI"), Array("TARIH", "BADAT", "TALEP TARIHI"), _
        Array("SIPARIS", "EBELN", "SATINALMA SIPARISI"), Array("DEGER", "GSWRT|RLWRT", "TOPLAM DEGER"), _
        Array("PB", "WAERS", "PB|PARA BIRIMI"), Array("BASLIK", "", "BASLIK METNI")), "ME5A " & sis)
    If Len(kol("MAL")) = 0 Or Len(kol("UY")) = 0 Or Len(kol("MIKTAR")) = 0 Then _
        Err.Raise vbObjectError + 9802, , "ME5A (" & sis & ") listesinde malzeme / üretim yeri / miktar sütunu bulunamadý (teþhis dosyasýnda sütunlar yazýlý)."
    Set SA_ME5A = SA_IZGARA_OKU(g, kol, SA_ME5A_ANAHTAR())
End Function

' Teslim alinmamis siparisler (ME2N, secim parametresi WE101, liste kapsami ALV).
Private Function SA_ME2N(ByVal ses As Object, ByVal ilk As String, ByVal son As String, ByVal sis As String) As Collection
    Dim g As Object, kol As Object, sb As String, tip As String
    Set SA_ME2N = New Collection
    SA_TX_AC ses, "ME2N", "wnd[0]/usr/ctxtLISTU", sis
    SA_ALAN_BOSALT ses, "ctxtEN_EBELN-LOW": SA_ALAN_BOSALT ses, "ctxtEN_EBELN-HIGH"
    SA_ALAN_BOSALT ses, "ctxtEM_MATNR-LOW": SA_ALAN_BOSALT ses, "ctxtEM_MATNR-HIGH"
    SA_ALAN_BOSALT ses, "ctxtS_MATNR-LOW": SA_ALAN_BOSALT ses, "ctxtS_MATNR-HIGH"
    SA_YAZ ses, "wnd[0]/usr/ctxtLISTU", "ALV", "ME2N " & sis
    ses.FindById("wnd[0]").SendVKey 0
    SA_YAZ ses, "wnd[0]/usr/ctxtSELPA-LOW", "WE101", "ME2N " & sis
    SA_YAZ ses, "wnd[0]/usr/ctxtS_WERKS-LOW", ilk, "ME2N " & sis
    SA_YAZ ses, "wnd[0]/usr/ctxtS_WERKS-HIGH", son, "ME2N " & sis
    SA_BAS ses, "wnd[0]/tbar[1]/btn[8]", "ME2N " & sis
    Set g = SA_GRID_BUL(ses)
    If g Is Nothing Then
        On Error Resume Next
        sb = ses.FindById("wnd[0]/sbar").Text: tip = ses.FindById("wnd[0]/sbar").MessageType
        On Error GoTo 0
        AKSORA_SAP_TESHIS_YAZ "ME2N " & sis & " liste yok: " & sb
        If tip = "E" Or tip = "A" Then Err.Raise vbObjectError + 9803, , "ME2N (" & sis & "): " & sb
        Exit Function
    End If
    ' Satinalma belgesi sutunu gorunmuyorsa (/AKSORA duzeni bu kullanicida varsayilan degil) duzen AKSORA tarafindan secilir.
    If Not SA_KOLON_VAR(g, "EBELN") Then
        If SA_DUZEN_YUKLE(ses, g, "/AKSORA") Then Set g = SA_GRID_BUL(ses)
    End If
    Set kol = SA_KOLONLAR(g, Array( _
        Array("BELGE", "EBELN", "SATINALMA BELGESI|SAS"), Array("KALEM", "EBELP", "KALEM"), _
        Array("UY", "WERKS", "UY|URETIM YERI"), Array("DEPO", "LGORT", "DPYR|DEPO YERI"), _
        Array("SAG", "EKGRP", "SAS G.|SAS GRUBU|SATINALMA GRUBU"), Array("MG", "MATKL", "MAL GRUBU"), _
        Array("MAL", "EMATN|MATNR", "MALZEME"), Array("TANIM", "TXZ01", "KISA METIN"), _
        Array("KISI", "SUPERFIELD|NAME1|LIFNR", "SATICI/TESLIMAT YAPAN URT.YERI|SATICI"), _
        Array("MIKTAR", "MENGE", "SAS MIKTARI|SA SIPARISI MIKTARI"), Array("BIRIM", "MEINS", "SOB|SAS OLCU BIRIMI"), _
        Array("TARIH", "BEDAT", "BELGE TARIHI"), Array("FIYAT", "NETPR", "NET FIYAT"), _
        Array("ACIK", "MGLIEF", "TSL.YAPILACAK|TESLIMATI YAPILACAK|TESLIM EDILECEK"), _
        Array("ACIKDEGER", "WTLIEF", "TESLIMATI YAPILACAK (DEGER)|TESLIM EDILECEK DEGER"), _
        Array("PB", "WAERS", "PB|PARA BIRIMI")), "ME2N " & sis)
    If Len(kol("MAL")) = 0 Or Len(kol("UY")) = 0 Or Len(kol("ACIK")) = 0 Then _
        Err.Raise vbObjectError + 9804, , "ME2N (" & sis & ") listesinde malzeme / üretim yeri / teslim edilecek miktar sütunu bulunamadý (teþhis dosyasýnda sütunlar yazýlý)."
    Set SA_ME2N = SA_IZGARA_OKU(g, kol, SA_ME2N_ANAHTAR())
End Function

Private Sub SA_KAYDET(ByVal liste As Collection, ByVal bilgi As String)
    Dim ws As Worksheet, v() As Variant, i As Long, j As Long, x As Variant, onceki As Object
    Set onceki = ActiveSheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SA_KAYIT)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SA_KAYIT
        ws.Visible = xlSheetVeryHidden
        On Error Resume Next
        onceki.Activate
        On Error GoTo 0
    End If
    ws.Visible = xlSheetVeryHidden
    ws.Cells.Clear
    ws.Range("A1").Value2 = "SA1": ws.Range("B1").Value = Now: ws.Range("C1").Value2 = bilgi
    If liste.Count > 0 Then
        ReDim v(1 To liste.Count, 1 To 18)
        For i = 1 To liste.Count
            x = liste(i)
            For j = 0 To UBound(x): v(i, j + 1) = x(j): Next j
        Next i
        ws.Range("A3").Resize(liste.Count, 18).NumberFormat = "@"
        ws.Range("A3").Resize(liste.Count, 18).Value2 = v
    End If
End Sub

' Kayit: Array(0 tur T/S, 1 sistem, 2..17 anahtarlar). Talep: BELGE..BASLIK; siparis: BELGE..PB.
Private Function SA_KAYIT_OKU(ByRef tarih As Date, ByRef bilgi As String) As Collection
    Dim ws As Worksheet, son As Long, v As Variant, i As Long, j As Long, a() As Variant
    Set SA_KAYIT_OKU = New Collection
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SA_KAYIT)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    If CStr(ws.Range("A1").Value2) <> "SA1" Then Exit Function
    If IsDate(ws.Range("B1").Value) Then tarih = CDate(ws.Range("B1").Value)
    bilgi = CStr(ws.Range("C1").Value2)
    son = AKSORA_SON_SATIR(ws, 1)
    If son < 3 Then Exit Function
    v = ws.Range("A3:R" & son).Value2
    For i = 1 To UBound(v, 1)
        ReDim a(0 To 17)
        For j = 1 To 18: a(j - 1) = CStr(v(i, j)): Next j
        SA_KAYIT_OKU.Add a
    Next i
End Function

' SAP'den oku: Yonetim Merkezi "SATINALMA KONTROLU" dugmesi.
Public Sub AKSORA_SATINALMA_OKU()
    Dim ac As Boolean, ev As Boolean, sis As Variant, ses As Object, Hata As String, liste As Collection, c As Collection
    Dim x As Variant, a() As Variant, j As Long, bilgi As String, no As Long, metin As String, nT As Long, nS As Long
    Dim oncekiFiltre As LongPtr, bosFiltre As LongPtr, bas As Worksheet, eskiT As Date, eskiB As String, eksikSis As String, okunan As Long
    If MsgBox("Açýk satýnalma talepleri (ME5A) ve teslim alýnmamýþ sipariþler (ME2N) CDP ve EPP sistemlerinden okunacak." & vbCrLf & _
        "SAP'de iki sisteme de giriþ yapýlmýþ olmalýdýr. Devam edilsin mi?", vbQuestion + vbYesNo, "AKSORA | SATINALMA KONTROLÜ") <> vbYes Then Exit Sub
    Set bas = ActiveSheet
    ac = AKSORA_BEKLE_AC("AKSORA  |  SATINALMA KONTROLÜ", "SAP baðlantýsý hazýrlanýyor...", 0.03)
    ev = application.EnableEvents
    ' Uzun SAP raporunda "Excel bir OLE eylemini ... bekliyor" penceresi cikmasin (mesaj filtresi gecici kapatilir).
    ADMW_CoRegisterMessageFilter 0, oncekiFiltre
    On Error GoTo Hata
    Set liste = New Collection
    For Each sis In Array("CDP", "EPP")
        Hata = vbNullString
        Set ses = SAP_SESSION_AL(CStr(sis), Hata)
        If ses Is Nothing Then
            bilgi = bilgi & CStr(sis) & ": SAP oturumu yok (" & Hata & ")  "
        Else
            ' Sistem okunamazsa bir kez daha denenir; yine olmazsa o sistemin onceki kaydi korunur (diger sistem kaybolmaz).
            Hata = SA_SISTEM_OKU(ses, CStr(sis), liste, nT, nS)
            If Len(Hata) > 0 And Not AKSORA_ADMIN_IPTAL Then
                AKSORA_SAP_TESHIS_YAZ "Satýnalma " & sis & " yeniden deneniyor: " & Hata
                AKSORA_BEKLE_ILERLE IIf(sis = "CDP", 0.12, 0.57), CStr(sis) & "  •  yeniden deneniyor (geçici hata)..."
                On Error Resume Next
                ses.SendCommand "/n"
                On Error GoTo Hata
                DoEvents
                Hata = SA_SISTEM_OKU(ses, CStr(sis), liste, nT, nS)
            End If
            On Error Resume Next
            ses.SendCommand "/n"
            On Error GoTo Hata
            If Len(Hata) = 0 Then
                okunan = okunan + 1
                bilgi = bilgi & CStr(sis) & ": tamam  "
            Else
                AKSORA_SAP_TESHIS_YAZ "Satýnalma " & sis & " okunamadý: " & Hata
                For Each x In SA_KAYIT_OKU(eskiT, eskiB)
                    If x(1) = CStr(sis) Then
                        liste.Add x
                        If x(0) = "T" Then nT = nT + 1 Else nS = nS + 1
                    End If
                Next x
                bilgi = bilgi & CStr(sis) & ": OKUNAMADI, önceki kayýt korundu (" & Left$(Hata, 120) & ")  "
                eksikSis = eksikSis & IIf(Len(eksikSis) > 0, ", ", "") & CStr(sis)
            End If
        End If
    Next sis
    ' Hicbir sistem okunamadiysa onceki kayit oldugu gibi kalir.
    If okunan = 0 Then Err.Raise vbObjectError + 9815, , Trim$(bilgi)
    ADMW_CoRegisterMessageFilter oncekiFiltre, bosFiltre
    application.EnableEvents = False
    SA_KAYDET liste, Trim$(bilgi)
    ' Gizli kayit sayfasi olusunca Excel baska sayfaya gecmesin: baslanan sayfaya donulur.
    On Error Resume Next
    ThisWorkbook.Activate
    bas.Activate
    On Error GoTo Hata
    application.EnableEvents = ev
    If ac Then AKSORA_BEKLE_KAPAT
    MsgBox IIf(Len(eksikSis) > 0, "Satýnalma kontrolü kýsmen okundu (" & eksikSis & " okunamadý, önceki kaydý korundu).", "Satýnalma kontrolü okundu.") & _
        vbCrLf & vbCrLf & "Açýk talep kalemi: " & nT & vbCrLf & "Açýk sipariþ kalemi: " & nS & _
        vbCrLf & vbCrLf & Trim$(bilgi), IIf(Len(eksikSis) > 0, vbExclamation, vbInformation), "AKSORA | SATINALMA KONTROLÜ"
    If bas.Name = ADM Then
        AKSORA_ADMIN_YENILE
    ElseIf bas.Name = SA_SAYFA Then
        AKSORA_SATINALMA_AC
    End If
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    ADMW_CoRegisterMessageFilter oncekiFiltre, bosFiltre
    If Not bas Is Nothing Then ThisWorkbook.Activate: bas.Activate
    application.EnableEvents = ev
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "Satýnalma kontrolü okunamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA | SATINALMA KONTROLÜ"
End Sub

' Eslestirme. Tasarruf YALNIZ atil stoktan: once ayni ilin atil stogu, sonra ayni sistemde diger illerin atil stogu.
' Atil miktar kalemler arasinda paylastirilir (ayni stok iki kez sayilmaz); talepler once, sonra siparisler.
' Serbest (calisan) stok bilgi olarak gosterilir, tasarrufa katilmaz. Stok birimi farkliysa eslestirilmez.
' Donus: Collection of Array(0 tur, 1 sistem, 2 il, 3 UY, 4 depo, 5 belge, 6 kalem, 7 tarih, 8 kisi/satici,
'   9 malzeme, 10 tanim, 11 acik miktar, 12 birim, 13 ayni il serbest, 14 ayni il atil, 15 transfer ili, 16 transfer miktari,
'   17 karsilanabilir (atil), 18 stok birim degeri TL, 19 tasarruf TL, 20 belge tutari, 21 PB, 22 durum, 23 not,
'   24 atil kaynaklari "ILKODU=miktar;..." (kendi ili dahil; transfer listesi ve kritik stok havuzu icin))
Private Function SA_ANALIZ(ByVal kayit As Collection) As Collection
    Dim kay As String
    Dim tum As Object, havuz As Object, c As Collection, bilgi As Variant, x As Variant, r As Variant, il As String, uy As String
    Dim mal As String, sis As String, miktar As Double, serbest As Double, yuk As Double, atil As Double, bd As Double
    Dim oIl As String, oMik As Double, il2 As Variant, uy2 As String, s2 As Double, karsi As Double, durum As String, nT As String
    Dim i As Long, tutar As Double, pb As String, y2 As Double, b2 As Double, tur As Variant, ihtiyac As Double, a1 As Double
    Dim al As Double, enIl As String, enMik As Double, sIl As String, sMik As Double, stBirim As String, k As String, o As Variant
    Dim ilkHavuz As Object, atilTop As Double, kayA As Object, okA As Variant, kullan As Object, kendi As Object, sira As Long, dis As Double
    Set SA_ANALIZ = New Collection
    If kayit.Count = 0 Then Exit Function
    Set tum = ATIL_TUM_STOK()
    Set havuz = CreateObject("Scripting.Dictionary"): havuz.CompareMode = vbTextCompare
    Set ilkHavuz = CreateObject("Scripting.Dictionary"): ilkHavuz.CompareMode = vbTextCompare
    If Not ADM_WS(ATIL_KAYIT) Is Nothing Then
        On Error Resume Next
        Set c = ATIL_HESAPLA(bilgi)
        On Error GoTo 0
        If Not c Is Nothing Then
            For Each x In c
                If IsArray(x(20)) Then If x(20)(3) > 0.0005 Then havuz(CStr(x(2)) & "|" & CStr(x(3))) = CDbl(x(20)(3)): ilkHavuz(CStr(x(2)) & "|" & CStr(x(3))) = CDbl(x(20)(3))
            Next x
        End If
    End If
    Set kayA = ATIL_KAYIT_OKU(okA)
    Set kullan = CreateObject("Scripting.Dictionary"): kullan.CompareMode = vbTextCompare
    Set kendi = CreateObject("Scripting.Dictionary")
    ' 1. gecis: her il once KENDI acik talep / siparisini kendi atil stogundan karsilar (talepler once). Baska ilin belgesine
    ' ancak kendi belgelerinden artan atil verilir (aksi halde il kendi talebi dururken stogunu baska ile gonderirdi).
    For Each tur In Array("T", "S")
        For Each r In kayit
            If r(0) = tur Then
                sira = sira + 1
                uy = Trim$(CStr(r(4))): mal = Y_KOD_NORM(r(8)): sis = ATIL_SISTEM(uy): il = ATIL_TESIS_IL(uy)
                If tur = "T" Then miktar = SA_SAYI(r(11)) Else miktar = SA_SAYI(r(15))
                If Len(il) > 0 And Len(mal) > 0 And miktar > 0.0005 Then
                    k = uy & "|" & mal
                    If havuz.Exists(k) Then
                        stBirim = SA_STOK_BIRIM(tum, sis, mal)
                        If Len(stBirim) = 0 Or UCase$(stBirim) = UCase$(Trim$(CStr(r(12)))) Then
                            a1 = application.Min(miktar, havuz(k))
                            If a1 > 0.0005 Then havuz(k) = havuz(k) - a1: kullan(k) = ATIL_DS(kullan, k) + a1: kendi(sira) = a1
                        End If
                    End If
                End If
            End If
        Next r
    Next tur
    sira = 0
    For Each tur In Array("T", "S")
        For Each r In kayit
            If r(0) = tur Then
                i = i + 1: If (i And 63) = 0 Then AKSORA_BEKLE_NABIZ
                sira = sira + 1
                uy = Trim$(CStr(r(4))): mal = Y_KOD_NORM(r(8)): sis = ATIL_SISTEM(uy): il = ATIL_TESIS_IL(uy)
                If tur = "T" Then
                    miktar = SA_SAYI(r(11)): tutar = SA_SAYI(r(15)): pb = CStr(r(16))
                Else
                    miktar = SA_SAYI(r(15)): tutar = SA_SAYI(r(16)): pb = CStr(r(17))
                End If
                serbest = 0: yuk = 0: atil = 0: atilTop = 0: bd = 0: oIl = vbNullString: oMik = 0: nT = vbNullString: karsi = 0: kay = vbNullString
                sIl = vbNullString: sMik = 0: stBirim = vbNullString
                If Len(il) > 0 And Len(mal) > 0 And miktar > 0.0005 Then
                    k = uy & "|" & mal
                    SA_STOK tum, il, k, serbest, yuk, bd
                    stBirim = SA_STOK_BIRIM(tum, sis, mal)
                    If bd <= 0 Then bd = SA_BIRIM_DEGER(tum, sis, mal)
                    If havuz.Exists(k) Then atil = havuz(k): atilTop = ilkHavuz(k)
                    If Len(stBirim) > 0 And UCase$(stBirim) <> UCase$(Trim$(CStr(r(12)))) Then
                        nT = "Birim farklý (talep " & CStr(r(12)) & ", stok " & stBirim & "): eþleþtirilmedi"
                    Else
                        ' 1) ayni ilin atil stogu (1. geciste ayrildi)
                        ihtiyac = miktar
                        a1 = 0
                        If kendi.Exists(sira) Then a1 = kendi(sira)
                        If a1 > 0.0005 Then ihtiyac = ihtiyac - a1: karsi = a1: kay = il & "=" & AN_SAYI_YAZ(a1)
                        ' 2) diger illerin atil stogu (en buyukten), paylastirmali; gonderen il kendi 3 aylik ihtiyacini korur
                        Do While ihtiyac > 0.0005
                            enIl = vbNullString: enMik = 0
                            For Each il2 In ADM_ILLER()
                                If CStr(il2) <> il Then
                                    uy2 = AKSORA_IL_TESIS(CStr(il2), sis) & "|" & mal
                                    If havuz.Exists(uy2) Then
                                        dis = application.Min(havuz(uy2), AN_DISARI(tum, kayA, CStr(il2), uy2, kullan, CStr(r(12))))
                                        If dis > enMik Then enMik = dis: enIl = CStr(il2)
                                    End If
                                End If
                            Next il2
                            If enMik <= 0.0005 Then Exit Do
                            al = application.Min(ihtiyac, enMik)
                            uy2 = AKSORA_IL_TESIS(enIl, sis) & "|" & mal
                            havuz(uy2) = havuz(uy2) - al: kullan(uy2) = ATIL_DS(kullan, uy2) + al
                            ihtiyac = ihtiyac - al: oMik = oMik + al: karsi = karsi + al
                            kay = kay & IIf(Len(kay) > 0, ";", "") & enIl & "=" & AN_SAYI_YAZ(al)
                            If Len(oIl) = 0 Then oIl = Y_IL_ADI(enIl) Else If InStr(oIl, Y_IL_ADI(enIl)) = 0 Then oIl = oIl & ", " & Y_IL_ADI(enIl)
                        Loop
                    End If
                    ' Serbest stok (bilgi): diger illerde en buyuk
                    For Each il2 In ADM_ILLER()
                        If CStr(il2) <> il Then
                            s2 = 0: y2 = 0: b2 = -1
                            SA_STOK tum, CStr(il2), AKSORA_IL_TESIS(CStr(il2), sis) & "|" & mal, s2, y2, b2
                            If s2 > sMik Then sMik = s2: sIl = Y_IL_ADI(CStr(il2))
                        End If
                    Next il2
                End If
                If karsi > 0.0005 And oMik <= 0.0005 Then
                    durum = "ATIL STOKTAN KARÞILANIR"
                ElseIf karsi > 0.0005 Then
                    durum = IIf(karsi - oMik > 0.0005, "ATIL STOKTAN KARÞILANIR", "BAÞKA ÝLÝN ATIL STOÐUNDAN")
                ElseIf serbest > 0.0005 Then
                    durum = "AYNI ÝLDE SERBEST STOK VAR"
                ElseIf sMik > 0.0005 Then
                    durum = "BAÞKA ÝLDE SERBEST STOK VAR"
                Else
                    durum = "STOK YOK"
                End If
                ' Eksi teslim edilecek: siparisten fazla teslim alinmis (tasarrufa girmez, ayrica incelenmeli).
                If miktar < -0.0005 Then durum = "FAZLA TESLÝM ALINMIÞ"
                If durum = "BAÞKA ÝLDE SERBEST STOK VAR" Then nT = Trim$(nT & IIf(Len(nT) > 0, "  •  ", "") & sIl & ": " & ADM_ADET(sMik) & " " & CStr(r(12)) & " serbest")
                If yuk > 0.0005 Then nT = Trim$(nT & IIf(Len(nT) > 0, "  •  ", "") & "Yüklenici depolarýnda " & ADM_ADET(yuk) & " " & CStr(r(12)))
                If tur = "T" Then
                    If Len(CStr(r(14))) > 0 Then nT = Trim$(nT & IIf(Len(nT) > 0, "  •  ", "") & "Kýsmen sipariþte: " & CStr(r(14)))
                End If
                SA_ANALIZ.Add Array(r(0), r(1), Y_IL_ADI(il), uy, r(5), r(2), r(3), r(13), r(10), r(8), r(9), miktar, r(12), _
                    serbest, atilTop, oIl, oMik, karsi, Round(bd, 4), Round(karsi * bd, 2), tutar, pb, durum, nT, kay)
            End If
        Next r
    Next tur
End Function

' Stok birimi (ayni sistemde malzemenin stokta oldugu ilk ilden).
Private Function SA_STOK_BIRIM(ByVal tum As Object, ByVal sis As String, ByVal mal As String) As String
    Dim il As Variant, k As String, s As Object
    For Each il In ADM_ILLER()
        If tum.Exists(CStr(il)) Then
            Set s = tum(CStr(il))(0)
            k = AKSORA_IL_TESIS(CStr(il), sis) & "|" & mal
            If s.Exists(k) Then SA_STOK_BIRIM = Trim$(CStr(s(k)(2))): If Len(SA_STOK_BIRIM) > 0 Then Exit Function
        End If
    Next il
End Function

Private Function SA_SAYI(ByVal v As Variant) As Double
    Dim x As Double
    If ATIL_SAYI_DENE(v, x) Then SA_SAYI = x
End Function

' Ilin serbest (D / K depolari) ve yuklenici stogu; birim deger (TL).
Private Sub SA_STOK(ByVal tum As Object, ByVal il As String, ByVal k As String, ByRef serbest As Double, ByRef yuk As Double, _
    ByRef bd As Double)
    Dim s As Object, o As Variant, dp As Object, d As Variant
    If Not tum.Exists(il) Then Exit Sub
    Set s = tum(il)(0)
    If Not s.Exists(k) Then Exit Sub
    o = s(k)
    Set dp = o(5)
    For Each d In dp.keys
        If ATIL_DEPO_MI(CStr(d)) Then serbest = serbest + dp(d)(1) Else yuk = yuk + dp(d)(1)
    Next d
    If bd >= 0 And o(0) > 0 Then bd = o(1) / o(0)
End Sub

Private Function SA_BIRIM_DEGER(ByVal tum As Object, ByVal sis As String, ByVal mal As String) As Double
    Dim il As Variant, k As String, o As Variant, s As Object
    For Each il In ADM_ILLER()
        If tum.Exists(CStr(il)) Then
            Set s = tum(CStr(il))(0)
            k = AKSORA_IL_TESIS(CStr(il), sis) & "|" & mal
            If s.Exists(k) Then
                o = s(k)
                If o(0) > 0 Then SA_BIRIM_DEGER = o(1) / o(0): Exit Function
            End If
        End If
    Next il
End Function

' Excel: Ozet, Acik Talepler, Acik Siparisler (masaustu).
Public Sub AKSORA_SATINALMA_EXCEL()
    Dim kayit As Collection, an As Collection, tarih As Date, bilgi As String, wb As Workbook, ac As Boolean, ev As Boolean
    Dim veri() As Variant, x As Variant, n As Long, i As Long, j As Long, anah() As String, idx() As Long, tur As Variant
    Dim ust As String, sonuc As String, no As Long, metin As String, c As Worksheet, hz As Range, oz As Object, il As Variant
    Dim kk As Variant, sira As Long, t As Variant, toplam(1 To 10) As Double, j2 As Variant
    AKSORA_DONUS_KAYDET True
    Set kayit = SA_KAYIT_OKU(tarih, bilgi)
    If kayit.Count = 0 Then MsgBox "Önce SATINALMA KONTROLÜ ile SAP'den okuyun.", vbInformation, "AKSORA": Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  SATIN ALMA", "Stok ve atýl stokla eþleþtiriliyor...", 0.1)
    ev = application.EnableEvents
    AN_ONB_AC
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    Set an = SA_ANALIZ(kayit)
    AKSORA_BEKLE_ILERLE 0.7, "Excel hazýrlanýyor..."
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    wb.Worksheets.Add After:=wb.Worksheets(1)
    wb.Worksheets.Add After:=wb.Worksheets(2)
    ' Ozet (il bazinda)
    Set oz = CreateObject("Scripting.Dictionary")
    For Each il In ADM_ILLER(): oz(Y_IL_ADI(CStr(il))) = Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#): Next il
    For Each x In an
        If oz.Exists(x(2)) Then
            t = oz(x(2))
            sira = IIf(x(0) = "T", 0, 3)
            t(sira) = t(sira) + 1
            If x(17) > 0.0005 Then t(sira + 1) = t(sira + 1) + 1: t(sira + 2) = t(sira + 2) + x(19): t(6) = t(6) + x(19)
            Select Case x(22)
                Case "FAZLA TESLÝM ALINMIÞ": t(7) = t(7) + 1
                Case "AYNI ÝLDE SERBEST STOK VAR", "BAÞKA ÝLDE SERBEST STOK VAR": t(8) = t(8) + 1
                Case "STOK YOK": t(9) = t(9) + 1
            End Select
            oz(x(2)) = t
        End If
    Next x
    ReDim veri(1 To oz.Count + 1, 1 To 11)
    i = 0
    For Each kk In oz.keys
        i = i + 1: t = oz(kk): veri(i, 1) = kk
        For j = 0 To 9: veri(i, j + 2) = SA_YUVARLA(t(j), 2): toplam(j + 1) = toplam(j + 1) + t(j): Next j
    Next kk
    i = i + 1: veri(i, 1) = "TOPLAM"
    For j = 1 To 10: veri(i, j + 1) = SA_YUVARLA(toplam(j), 2): Next j
    ust = "SATINALMA KONTROLÜ  |  Özet  |  SAP okumasý: " & Format$(tarih, "dd.mm.yyyy hh:nn")
    Set c = wb.Worksheets(1)
    AKSORA_EXCEL_SAYFA c, Array("Ýl", "Açýk talep kalemi", "Atýl stoktan karþýlanabilir (talep)", "Talep tasarrufu (TL)", _
        "Açýk sipariþ kalemi", "Atýl stoktan karþýlanabilir (sipariþ)", "Sipariþ tasarrufu (TL)", "Toplam tasarruf (TL)", _
        "Fazla teslim", "Serbest stok var (bilgi)", "Stok yok"), veri, i, Array(14, 14, 18, 20, 14, 18, 20, 20, 12, 16, 12), _
        Array("@", "#,##0", "#,##0", "#,##0.00 ""TL""", "#,##0", "#,##0", "#,##0.00 ""TL""", "#,##0.00 ""TL""", "#,##0", "#,##0", "#,##0"), _
        Array(xlLeft, xlCenter, xlCenter, xlRight, xlCenter, xlCenter, xlRight, xlRight, xlCenter, xlCenter, xlCenter), ust, _
        "Tasarruf: atýl stoktan karþýlanabilen miktar (paylaþtýrmalý) x AKSORA stok birim deðeri", "Özet", Empty
    c.Range("A2").Value2 = Replace(CStr(c.Range("A2").Value2), "  |  " & i & " kalem", "  |  " & (i - 1) & " il")
    c.Range(c.Cells(i + 4, 1), c.Cells(i + 4, 11)).Font.bold = True
    c.Range(c.Cells(i + 4, 1), c.Cells(i + 4, 11)).Interior.Color = RGB(226, 236, 247)
    c.Range(c.Cells(5, 8), c.Cells(i + 4, 8)).Font.bold = True
    c.Range(c.Cells(5, 8), c.Cells(i + 4, 8)).Font.Color = RGB(21, 128, 61)
    ' Talepler ve siparisler (durum onceligi, sonra tasarruf buyukten kucuge)
    For Each tur In Array("T", "S")
        n = 0
        For Each x In an
            If x(0) = tur Then n = n + 1
        Next x
        Set c = wb.Worksheets(IIf(tur = "T", 2, 3))
        If n = 0 Then
            ReDim veri(1 To 1, 1 To 20): veri(1, 10) = "Açýk kayýt yok.": n = 1
        Else
            ReDim anah(1 To n): ReDim idx(1 To n): ReDim veri(1 To n, 1 To 20)
            i = 0
            For Each x In an
                If x(0) = tur Then
                    i = i + 1: idx(i) = i
                    veri(i, 1) = x(22): veri(i, 2) = x(2): veri(i, 3) = x(3): veri(i, 4) = x(4): veri(i, 5) = x(5): veri(i, 6) = x(6)
                    veri(i, 7) = x(7): veri(i, 8) = x(8): veri(i, 9) = x(9): veri(i, 10) = x(10): veri(i, 11) = x(11): veri(i, 12) = x(12)
                    veri(i, 11) = SA_YUVARLA(x(11), 3)
                    veri(i, 13) = SA_YUVARLA(x(13), 3): veri(i, 14) = SA_YUVARLA(x(14), 3): veri(i, 15) = x(15)
                    veri(i, 16) = SA_YUVARLA(x(16), 3): veri(i, 17) = SA_YUVARLA(x(17), 3)
                    veri(i, 18) = SA_YUVARLA(x(19), 2): veri(i, 19) = SA_YUVARLA(x(20), 2): veri(i, 20) = x(21) & IIf(Len(x(23)) > 0, "  •  " & x(23), "")
                    anah(i) = SA_DURUM_SIRA(CStr(x(22))) & I_SIRA_ANAHTAR(CDbl(x(19)))
                End If
            Next x
            Y_SIRALA anah, idx, 1, n
            Dim s2() As Variant
            ReDim s2(1 To n, 1 To 20)
            For i = 1 To n
                For j = 1 To 20: s2(i, j) = veri(idx(i), j): Next j
            Next i
            veri = s2
        End If
        ust = "SATINALMA KONTROLÜ  |  " & IIf(tur = "T", "Açýk satýnalma talepleri (ME5A)", "Teslim alýnmamýþ sipariþler (ME2N)") & _
            "  |  SAP okumasý: " & Format$(tarih, "dd.mm.yyyy hh:nn")
        AKSORA_EXCEL_SAYFA c, Array("Durum", "Ýl", "ÜY", "Depo", IIf(tur = "T", "Talep no", "Sipariþ no"), "Kalem", _
            IIf(tur = "T", "Talep tarihi", "Belge tarihi"), IIf(tur = "T", "Talep eden", "Satýcý"), "Malzeme", "Kýsa metin", _
            IIf(tur = "T", "Talep miktarý", "Teslim edilecek"), "Birim", "Ayný ilde serbest stok", "Ayný ilde atýl stok", _
            "Atýl transfer ili", "Atýl transfer miktarý", "Atýl stoktan karþýlanabilir", "Tasarruf (TL)", IIf(tur = "T", "Talep tutarý", "Açýk tutar"), "PB / not"), _
            veri, n, Array(24, 11, 7, 7, 12, 7, 11, 20, 13, 40, 11, 7, 12, 12, 11, 11, 12, 16, 15, 30), _
            Array("@", "@", "@", "@", "@", "@", "@", "@", "0", "@", "General", "@", "General", "General", "@", "General", "General", _
                "#,##0.00 ""TL""", "General", "@"), _
            Array(xlCenter, xlLeft, xlCenter, xlCenter, xlCenter, xlCenter, xlCenter, xlLeft, xlCenter, xlLeft, xlRight, xlCenter, _
                xlRight, xlRight, xlCenter, xlRight, xlRight, xlRight, xlRight, xlLeft), ust, _
            "Tasarruf yalnýz atýl stoktan (paylaþtýrmalý)  |  Kýrmýzý: ayný ilin atýl stoðu  |  Turuncu: baþka ilin atýl stoðu (transfer)  |  Sarý: serbest stok var (bilgi)  |  Mor: sipariþten fazla teslim alýnmýþ", _
            IIf(tur = "T", "Açýk Talepler", "Açýk Sipariþler"), Empty
        ' Miktarlar: tam sayida ondalik ayirac yok, kusuratta virgul (altin kural).
        For Each j2 In Array(11, 13, 14, 16, 17)
            AKSORA_V13_MIKTAR_BICIMI c.Range(c.Cells(5, j2), c.Cells(n + 4, j2))
        Next j2
        ' Belge tutari SAP para biriminde (PB sutunu); TL disi olabilir, TL eki yalniz TL satirlarda.
        For i = 1 To n
            Set hz = c.Cells(i + 4, 1)
            Select Case CStr(hz.Value2)
                Case "ATIL STOKTAN KARÞILANIR": hz.Interior.Color = RGB(220, 38, 38): hz.Font.Color = vbWhite: hz.Font.bold = True
                Case "BAÞKA ÝLÝN ATIL STOÐUNDAN": hz.Interior.Color = RGB(253, 186, 116): hz.Font.Color = RGB(124, 45, 18): hz.Font.bold = True
                Case "AYNI ÝLDE SERBEST STOK VAR", "BAÞKA ÝLDE SERBEST STOK VAR": hz.Interior.Color = RGB(254, 249, 195): hz.Font.Color = RGB(113, 63, 18)
                Case "FAZLA TESLÝM ALINMIÞ": hz.Interior.Color = RGB(237, 233, 254): hz.Font.Color = RGB(91, 33, 182): hz.Font.bold = True
            End Select
            ' Belge tutari SAP para biriminde: TRY -> TL, digerleri kendi para birimiyle (USD, EUR...).
            t = Trim$(Split(CStr(c.Cells(i + 4, 20).Value2) & " ", " ")(0))
            If t = "TRY" Or t = "TL" Or Len(t) = 0 Then
                c.Cells(i + 4, 19).NumberFormat = "#,##0.00 ""TL"""
            Else
                c.Cells(i + 4, 19).NumberFormat = "#,##0.00 """ & t & """"
            End If
        Next i
    Next tur
    AKSORA_BEKLE_ILERLE 0.85, "Kritik stok sayfalarý..."
    KS_EXCEL_EKLE wb
    wb.Worksheets(1).Activate
    sonuc = AKSORA_EXCEL_BITIR(wb, AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("Satýn Alma - " & Format$(Date, "dd.mm.yyyy")) & ".xlsx", False)
    AN_ONB_KAPAT
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(sonuc) > 0 Then application.StatusBar = "Masaüstüne kaydedildi: " & sonuc
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ThisWorkbook.Activate
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    AN_ONB_KAPAT
    MsgBox "Satýnalma kontrolü Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

' Satici: basindaki SAP satici numarasi atilir (sayfada okunur boyutta kalsin; tam hali Excel'de).
Private Function SA_SATICI_AD(ByVal v As Variant) As String
    Dim s As String, p As Long
    s = Trim$(CStr(v)): p = InStr(s, " ")
    If p > 1 Then If IsNumeric(Left$(s, p - 1)) Then s = Trim$(Mid$(s, p + 1))
    SA_SATICI_AD = s
End Function

Private Function SA_YUVARLA(ByVal v As Variant, ByVal basamak As Long) As Variant
    If IsNumeric(v) And Not IsEmpty(v) And VarType(v) <> vbString Then SA_YUVARLA = Round(CDbl(v), basamak) Else SA_YUVARLA = v
End Function

Private Function SA_DURUM_SIRA(ByVal d As String) As String
    Select Case d
        Case "ATIL STOKTAN KARÞILANIR": SA_DURUM_SIRA = "1"
        Case "BAÞKA ÝLÝN ATIL STOÐUNDAN": SA_DURUM_SIRA = "2"
        Case "AYNI ÝLDE SERBEST STOK VAR": SA_DURUM_SIRA = "3"
        Case "BAÞKA ÝLDE SERBEST STOK VAR": SA_DURUM_SIRA = "4"
        Case "FAZLA TESLÝM ALINMIÞ": SA_DURUM_SIRA = "5"
        Case Else: SA_DURUM_SIRA = "6"
    End Select
End Function

' Yonetim Merkezi bolumu: il bazinda acik talep / siparis ve stoktan karsilanabilir tutar.
Public Function ADM_SA_CIZ(ByVal ws As Worksheet, ByVal r As Long, ByVal secIl As String) As Long
    Dim kayit As Collection, an As Collection, tarih As Date, bilgi As String, x As Variant, p As Long, iller As Variant, ilk As Long
    Dim v(0 To 4, 0 To 5) As Double, j As Long, durum As String
    ADM_SA_CIZ = r
    On Error GoTo Hata
    Set kayit = SA_KAYIT_OKU(tarih, bilgi)
    r = r + 2
    ADM_BOLUM ws, r, ADM_ADRES(r, 2, r, 13), "SATINALMA KONTROLÜ   (ME5A açýk talepler • ME2N teslim alýnmamýþ sipariþler • atýl stokla  •  düðmeler üst çubukta)"
    r = r + 1
    If kayit.Count = 0 Then
        ADM_BLOK ws, ADM_ADRES(r, 2, r, 13), "Henüz okunmadý: üst çubuktaki SATINALMA: SAP'DEN OKU ile açýk talepler ve sipariþler alýnýr; stoktan karþýlanabilenler burada görünür.", _
            RGB(244, 248, 252), RGB(71, 85, 105), 9, False, xlLeft
        ADM_SA_CIZ = r
        Exit Function
    End If
    ADM_ILERLE 0.97, "Satýnalma kontrolü eþleþtiriliyor..."
    Set an = SA_ANALIZ(kayit)
    iller = ADM_ILLER()
    For Each x In an
        For p = 0 To 4
            If x(2) = Y_IL_ADI(CStr(iller(p))) Then Exit For
        Next p
        If p <= 4 Then
            j = IIf(x(0) = "T", 0, 3)
            v(p, j) = v(p, j) + 1
            If x(17) > 0.0005 Then v(p, j + 1) = v(p, j + 1) + 1: v(p, j + 2) = v(p, j + 2) + x(19)
        End If
    Next x
    ilk = r
    ADM_BASLIKLAR ws, r, 2, Array("Ýl", "Açýk talep", "Atýl stoktan karþýlanabilir", "Talep tasarrufu", "", "Açýk sipariþ", _
        "Atýl stoktan karþýlanabilir", "Sipariþ tasarrufu", "", "Toplam tasarruf", "", "Durum")
    ws.Range(ADM_ADRES(r, 5, r, 6)).Merge: ws.Range(ADM_ADRES(r, 9, r, 10)).Merge: ws.Range(ADM_ADRES(r, 11, r, 12)).Merge
    For p = 0 To 4
        r = r + 1
        ws.Range(ADM_ADRES(r, 2, r, 13)).Interior.Color = IIf(CStr(iller(p)) = secIl, RGB(226, 236, 247), vbWhite)
        ws.Range(ADM_ADRES(r, 5, r, 6)).Merge: ws.Range(ADM_ADRES(r, 9, r, 10)).Merge: ws.Range(ADM_ADRES(r, 11, r, 12)).Merge
        ws.Cells(r, 2).Value2 = Y_IL_ADI(CStr(iller(p))): ws.Cells(r, 2).Font.bold = True
        ws.Cells(r, 3).Value2 = v(p, 0): ws.Cells(r, 4).Value2 = v(p, 1): ws.Cells(r, 5).Value2 = Round(v(p, 2), 2)
        ws.Cells(r, 7).Value2 = v(p, 3): ws.Cells(r, 8).Value2 = v(p, 4): ws.Cells(r, 9).Value2 = Round(v(p, 5), 2)
        ws.Cells(r, 11).Value2 = Round(v(p, 2) + v(p, 5), 2)
        If v(p, 1) + v(p, 4) > 0 Then durum = "KARÞILANABÝLÝR" Else durum = IIf(v(p, 0) + v(p, 3) > 0, "STOK YOK", "AÇIK KAYIT YOK")
        ws.Cells(r, 13).Value2 = durum
    Next p
    r = r + 1
    ws.Range(ADM_ADRES(r, 5, r, 6)).Merge: ws.Range(ADM_ADRES(r, 9, r, 10)).Merge: ws.Range(ADM_ADRES(r, 11, r, 12)).Merge
    ws.Cells(r, 2).Value2 = "TOPLAM"
    For Each x In Array(3, 4, 5, 7, 8, 9, 11)
        ws.Cells(r, CLng(x)).Formula = "=SUM(" & ADM_ADRES(ilk + 1, CLng(x), r - 1, CLng(x)) & ")"
    Next x
    ws.Range(ADM_ADRES(r, 2, r, 13)).Font.bold = True
    ws.Range(ADM_ADRES(r, 2, r, 13)).Interior.Color = RGB(226, 236, 247)
    ws.Range(ADM_ADRES(ilk + 1, 2, r, 13)).HorizontalAlignment = xlCenter
    For Each x In Array(5, 9, 11)
        ws.Range(ADM_ADRES(ilk + 1, CLng(x), r, CLng(x))).NumberFormat = "#,##0.00 ""TL"""
    Next x
    ws.Range(ADM_ADRES(ilk + 1, 11, r, 11)).Font.Color = RGB(21, 128, 61)
    ws.Range(ADM_ADRES(ilk + 1, 2, r, 13)).ShrinkToFit = True
    Y_DURUM_KF ws.Range(ADM_ADRES(ilk + 1, 13, r - 1, 13)), "KARÞILANABÝLÝR", RGB(254, 226, 226), RGB(185, 28, 28)
    Y_DURUM_KF ws.Range(ADM_ADRES(ilk + 1, 13, r - 1, 13)), "STOK YOK", RGB(241, 245, 249), RGB(100, 116, 139)
    ADM_KENAR ws.Range(ADM_ADRES(ilk, 2, r, 13)), True
    r = r + 1
    ADM_BLOK ws, ADM_ADRES(r, 2, r, 13), "SAP okumasý: " & Format$(tarih, "dd.mm.yyyy hh:nn") & "  •  " & bilgi & _
        "  •  Tasarruf yalnýz ATIL stoktan, paylaþtýrmalý (ayný stok iki kez sayýlmaz; ayný sistem CDP / EPP); serbest stok tasarrufa dahil deðil.", RGB(244, 248, 252), RGB(100, 116, 139), 8, False, xlLeft
    ws.Cells(r, 2).Font.Italic = True
    ADM_SA_CIZ = r
    Exit Function
Hata:
    On Error Resume Next
    r = r + 1
    ADM_BLOK ws, ADM_ADRES(r, 2, r, 13), "Satýnalma kontrolü hesaplanamadý: " & Err.Description, RGB(254, 243, 199), RGB(146, 64, 14), 9, False, xlLeft
    ADM_SA_CIZ = r
End Function

'---------- SATINALMA KONTROLU: Malzeme Stok birimi sayfasi ----------
Public Function AKSORA_SATINALMA_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> SA_SAYFA Then Exit Function
    AKSORA_SATINALMA_SAYFA = (CStr(sh.Range("BX1").Value2) = SA_ETIKET)
End Function

Public Sub AKSORA_SATINALMA_AC()
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  SATINALMA KONTROLÜ", "Satýnalma kontrolü hazýrlanýyor...")
    On Error GoTo son
    SA_GOSTER vbNullString
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Satýnalma kontrolü sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_SATINALMA_IL_SEC()
    Dim ac As Boolean, no As Long, metin As String, il As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error Resume Next
    il = ThisWorkbook.Worksheets(SA_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(il) = 0 Then il = "TUM"
    ac = AKSORA_BEKLE_AC("AKSORA  |  SATINALMA KONTROLÜ", "Satýnalma kontrolü hazýrlanýyor...")
    On Error GoTo son
    SA_GOSTER il
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Satýnalma kontrolü sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Sub SA_GOSTER(ByVal il As String)
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String
    ev = application.EnableEvents: hesap = application.Calculation
    AN_ONB_AC
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    Set ws = SA_SAYFA_KUR()
    AN_ESKI_SAYFA_SIL KS_SAYFA, KS_ETIKET
    If Len(il) = 0 Then il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = "TUM"
    SA_CIZ ws, il
    ws.Visible = xlSheetVisible
    mYonlendirme = True
    ws.Select Replace:=True
    mYonlendirme = False
    AKSORA_YATIRIM_GORUNUM ws
Cikis:
    On Error Resume Next
    AN_ONB_KAPAT
    mYonlendirme = False
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "SA_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

' Sayfa musteri rapor sayfasinin basligiyla kurulur (atil stok sayfasi gibi).
Private Function SA_SAYFA_KUR() As Worksheet
    Dim ws As Worksheet, kaynak As Worksheet, gor As XlSheetVisibility, onceki As Collection, sh As Object, varmi As Boolean
    Dim da As Boolean
    Set ws = ADM_WS(SA_SAYFA)
    If Not ws Is Nothing Then
        If CStr(ws.Range("BX1").Value2) <> SA_ETIKET Then Err.Raise vbObjectError + 2370, , "Ayný isimde baþka bir sayfa var: " & SA_SAYFA
        Set SA_SAYFA_KUR = ws
        Exit Function
    End If
    Set kaynak = ADM_WS("M_CDP_RAPOR")
    If kaynak Is Nothing Then Err.Raise vbObjectError + 2371, , "Sayfa þablonu (M_CDP_RAPOR) bulunamadý."
    da = application.DisplayAlerts: application.DisplayAlerts = False
    gor = kaynak.Visible
    kaynak.Visible = xlSheetVisible
    Set onceki = New Collection
    For Each sh In ThisWorkbook.Sheets
        onceki.Add sh.Name, sh.Name
    Next sh
    kaynak.Copy After:=kaynak
    For Each sh In ThisWorkbook.Sheets
        varmi = False
        On Error Resume Next
        varmi = (Len(onceki(sh.Name)) > 0)
        On Error GoTo 0
        If Not varmi Then Set ws = sh: Exit For
    Next sh
    kaynak.Visible = gor
    application.DisplayAlerts = da
    If ws Is Nothing Then Err.Raise vbObjectError + 2372, , "Kopya sayfa bulunamadý."
    ws.Name = SA_SAYFA
    ws.Unprotect ""
    ws.Range("BX1:BX40").ClearContents
    ws.Range("BX1").Value2 = SA_ETIKET
    On Error Resume Next
    ws.Move After:=ThisWorkbook.Worksheets(ATIL_SAYFA)
    On Error GoTo 0
    Set SA_SAYFA_KUR = ws
End Function

Private Sub SA_CIZ(ByVal ws As Worksheet, ByVal ilSec As String)
    ' Tek sayfa, uc soru: ne satin alinmali (kritik stok), hangi talep / siparis gereksiz (atil stok var), ne fazla teslim alindi.
    ' Transferler TRANSFER LISTESI'nde; tam listeler EXCEL'E AKTAR'da.
    Dim kayit As Collection, an As Collection, ks As Collection, tarih As Date, bilgi As String, okuma As Variant, sat As Date
    Dim x As Variant, w As Double, s As Shape, y As Double, kw As Double, bw As Double, i As Long, r As Long, a1 As Long, n As Long
    Dim il As Variant, sw As Double, sonuc() As Variant, sec As Boolean, anah() As String, idx() As Long, blok() As Variant
    Dim nAl As Long, tAl As Double, nIp As Long, tip As Double, nTr As Long, tTr As Double, nF As Long, tF As Double, bilinmez As Boolean
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("ANA_PANELE_DON")
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | SATIN ALMA  |  " & IIf(ilSec = "TUM", "Tüm Ýller", Y_IL_ADI(ilSec))
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    sw = application.Max(180, w - 1155)
    Y_KOLONLAR ws, Array(105, 95, 120, 110, 300, 110, 120, 65, 130, sw)
    ws.Range("BX20").Value2 = ilSec
    Set kayit = SA_KAYIT_OKU(tarih, bilgi)
    If kayit.Count > 0 Then Set an = SA_ANALIZ(kayit) Else Set an = New Collection
    Set ks = KS_ANALIZ(okuma, sat)
    For Each x In ks
        If ilSec = "TUM" Or x(0) = ilSec Then
            If x(14) > 0.0005 Then nAl = nAl + 1: tAl = tAl + x(16)
            If x(18) > 0.0005 Then nTr = nTr + 1: tTr = tTr + x(18) * x(15)
        End If
        If x(22) < 0 Then bilinmez = True
    Next x
    For Each x In an
        If ilSec = "TUM" Or ATIL_TESIS_IL(CStr(x(3))) = ilSec Then
            If x(17) > 0.0005 Then nIp = nIp + 1: tip = tip + x(19)
            If x(22) = "FAZLA TESLÝM ALINMIÞ" Then nF = nF + 1: tF = tF + Abs(x(20))
        End If
    Next x
    ws.Range("BZ21").Value2 = nAl & " kalem  •  " & AKSORA_SAYI_METNI(Round(tAl, 2), "#,##0.00") & " TL"
    ws.Range("BZ22").Value2 = nIp & " kalem  •  " & AKSORA_SAYI_METNI(Round(tip, 2), "#,##0.00") & " TL"
    ws.Range("BZ23").Value2 = nTr & " kalem  •  " & AKSORA_SAYI_METNI(Round(tTr, 2), "#,##0.00") & " TL"
    ws.Range("BZ24").Value2 = nF & " kalem"
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 30: ws.Rows(9).RowHeight = 18
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "SATIN ALINMASI GEREKEN (KRÝTÝK STOK)", "$BZ$21", RGB(12, 45, 79)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "GEREKSÝZ TALEP / SÝPARÝÞ (ATIL VAR)", "$BZ$22", RGB(220, 38, 38)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "TRANSFERLE ÇÖZÜLEN KRÝTÝK STOK", "$BZ$23", RGB(39, 160, 94)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "FAZLA TESLÝM ALINAN SÝPARÝÞ", "$BZ$24", RGB(124, 58, 237)
    For i = 1 To 3
        Set s = Y_SEKIL(ws, "Y_KPI_DEGER_" & i)
        If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 14
    Next i
    y = ws.Rows(8).top + 1
    bw = application.Min(118, (w - 3 * 150 - 8 * 6) / 6)
    i = 0
    For Each il In Array("TUM", "ARTVIN", "TRABZON", "GUMUSHANE", "GIRESUN", "RIZE")
        Set s = Y_DUGME(ws, "SA_IL_" & i, IIf(CStr(il) = "TUM", "TÜM ÝLLER", ATIL_IL_BUYUK(CStr(il))), i * (bw + 6), y, bw, 28, _
            IIf(CStr(il) = ilSec, RGB(0, 125, 110), RGB(148, 163, 184)), "AKSORA_SATINALMA_IL_SEC")
        s.AlternativeText = CStr(il)
        i = i + 1
    Next il
    Y_DUGME ws, "SA_TRANSFER", "TRANSFER LÝSTESÝ", w - 450 - 12, y, 150, 28, RGB(39, 160, 94), "AKSORA_TRANSFER_AC"
    Y_DUGME ws, "SA_SAP", "SAP'DEN OKU (ME5A / ME2N)", w - 300 - 6, y, 150, 28, RGB(20, 103, 173), "AKSORA_SATINALMA_OKU"
    Y_DUGME ws, "SA_EXCEL", "EXCEL'E AKTAR", w - 150, y, 150, 28, RGB(33, 115, 70), "AKSORA_SATINALMA_EXCEL"
    ws.Range("A9").Value2 = "Satýn alma: stok 3 aydan az yetiyor (son 6 ay ortalama sarf; tek seferlik proje sarfý hariç)  •  Gereksiz: açýk talep / sipariþ kendi ilinin ya da baþka ilin ATIL stoðundan karþýlanýr  •  " & _
        "SAP: " & IIf(kayit.Count > 0, Format$(tarih, "dd.mm.yyyy hh:nn"), "ME5A / ME2N okunmadý") & IIf(bilinmez, "  •  Tek seferlik sarf ayrýmý için ATIL STOK'ta SAP'den yeniden okuyun", "")
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = True: .Color = RGB(100, 116, 139): .bold = False
    End With
    If kayit.Count > 0 Then AN_YAS_YAZ ws, CDbl(tarih), "SATINALMA (ME5A / ME2N)"
    If IsArray(okuma) Then AN_YAS_YAZ ws, AN_EN_ESKI(CDbl(okuma(0)), CDbl(okuma(1))), "SARF VERÝSÝ (MB51)"
    '--- 1) satin alinmasi gerekenler
    r = 11
    Y_BOLUM ws, r, "1  •  SATIN ALINMASI GEREKENLER  •  " & nAl & " kalem  •  " & AKSORA_SAYI_METNI(Round(tAl, 2), "#,##0.00") & " TL", _
        "En acil üstte. Atýl / fazla stokla karþýlanan kýsým düþüldü (TRANSFER LÝSTESÝ).", 10
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)), Array("Ýl", "Ne kadar yeter", "Stok", "Malzeme", "Kýsa metin", _
        "Alýnacak miktar", "Açýk talep / sipariþ", "Birim", "Tahmini tutar", "Durum")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If nAl > 0 Then
        ReDim sonuc(1 To nAl, 1 To 10)
        i = 0
        For Each x In ks
            If (ilSec = "TUM" Or x(0) = ilSec) And x(14) > 0.0005 Then
                i = i + 1
                sonuc(i, 1) = x(1) & " " & x(2): sonuc(i, 2) = AN_SURE_METNI(x(10)): sonuc(i, 3) = Round(x(7) + x(8), 3): sonuc(i, 4) = x(4)
                sonuc(i, 5) = x(5): sonuc(i, 6) = x(14): sonuc(i, 7) = Round(x(11) + x(12), 3): sonuc(i, 8) = x(6): sonuc(i, 9) = x(16)
                sonuc(i, 10) = x(19)
            End If
        Next x
        ws.Range(ws.Cells(a1, 2), ws.Cells(a1 + nAl - 1, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 4), ws.Cells(a1 + nAl - 1, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 8), ws.Cells(a1 + nAl - 1, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(a1 + nAl - 1, 10)).Value2 = sonuc
        r = a1 + nAl - 1
        SA_TABLO_BICIM ws, a1, r
        AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7))
        ws.Range(ws.Cells(a1, 2), ws.Cells(r, 2)).HorizontalAlignment = xlCenter
        AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 3), ws.Cells(r, 3))
        Y_DURUM_KF ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)), "KRÝTÝK", RGB(220, 38, 38), RGB(255, 255, 255)
        Y_DURUM_KF ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)), "AZALIYOR", RGB(253, 186, 116), RGB(124, 45, 18)
        ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).HorizontalAlignment = xlCenter
    Else
        r = a1
        ws.Cells(r, 5).Value2 = IIf(ks.Count = 0, "Sarf verisi yok: ATIL STOK sayfasýnda SAP'DEN OKU (MB51).", "Satýn alýnmasý gereken kritik malzeme yok.")
        ws.Cells(r, 5).Font.Italic = True: ws.Cells(r, 5).Font.Color = RGB(100, 116, 139)
    End If
    '--- 2) iptal / azaltilacak talep ve siparisler (atil stoktan karsilanir)
    r = r + 2
    Y_BOLUM ws, r, "2  •  ÝPTAL / AZALTILACAK TALEP VE SÝPARÝÞLER  •  " & nIp & " kalem  •  " & AKSORA_SAYI_METNI(Round(tip, 2), "#,##0.00") & " TL", _
        "Atýl stok var: talebi iptal et / sipariþi azalt; baþka ildeyse TRANSFER LÝSTESÝ'ndeki nakli yap.", 10
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)), Array("Ýl", "Tür", "Belge no", "Malzeme", "Kýsa metin", _
        "Açýk miktar", "Atýldan karþýlanýr", "Birim", "Kazanç", "Atýl stok nerede")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If nIp > 0 Then
        ReDim anah(1 To nIp): ReDim idx(1 To nIp): ReDim blok(1 To nIp, 1 To 10)
        i = 0
        For Each x In an
            If (ilSec = "TUM" Or ATIL_TESIS_IL(CStr(x(3))) = ilSec) And x(17) > 0.0005 Then
                i = i + 1: idx(i) = i
                blok(i, 1) = x(2) & " " & x(1): blok(i, 2) = IIf(x(0) = "T", "TALEP", "SÝPARÝÞ")
                blok(i, 3) = x(5) & IIf(Len(x(6)) > 0, " / " & x(6), ""): blok(i, 4) = x(9): blok(i, 5) = x(10)
                blok(i, 6) = x(11): blok(i, 7) = x(17): blok(i, 8) = x(12): blok(i, 9) = x(19)
                If x(16) > 0.0005 And x(17) - x(16) > 0.0005 Then
                    blok(i, 10) = x(2) & " + " & x(15)
                ElseIf x(16) > 0.0005 Then
                    blok(i, 10) = x(15) & " (nakil)"
                Else
                    blok(i, 10) = x(2) & " (kendi deposu)"
                End If
                anah(i) = I_SIRA_ANAHTAR(CDbl(x(19)))
            End If
        Next x
        Y_SIRALA anah, idx, 1, nIp
        ReDim sonuc(1 To nIp, 1 To 10)
        For i = 1 To nIp
            For n = 1 To 10: sonuc(i, n) = blok(idx(i), n): Next n
        Next i
        ws.Range(ws.Cells(a1, 2), ws.Cells(a1 + nIp - 1, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 8), ws.Cells(a1 + nIp - 1, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 10), ws.Cells(a1 + nIp - 1, 10)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(a1 + nIp - 1, 10)).Value2 = sonuc
        r = a1 + nIp - 1
        SA_TABLO_BICIM ws, a1, r
        ws.Range(ws.Cells(a1, 2), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
        AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7))
        ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)).Font.Color = RGB(21, 128, 61)
        ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).ShrinkToFit = True
    Else
        r = a1
        ws.Cells(r, 5).Value2 = IIf(kayit.Count = 0, "ME5A / ME2N okunmadý: SAP'DEN OKU.", "Atýl stoktan karþýlanabilen açýk talep / sipariþ yok.")
        ws.Cells(r, 5).Font.Italic = True: ws.Cells(r, 5).Font.Color = RGB(100, 116, 139)
    End If
    '--- 3) fazla teslim alinmis siparisler
    r = r + 2
    Y_BOLUM ws, r, "3  •  FAZLA TESLÝM ALINAN SÝPARÝÞLER  •  " & nF & " kalem", "Sipariþten fazla teslim alýnmýþ: iade / fatura kontrolü.", 10
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)), Array("Ýl", "ÜY", "Sipariþ no / kalem", "Malzeme", "Kýsa metin", _
        "Fazla miktar", "Belge tarihi", "Birim", "Fazla tutar", "Satýcý")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If nF > 0 Then
        ReDim sonuc(1 To nF, 1 To 10)
        i = 0
        For Each x In an
            If x(22) = "FAZLA TESLÝM ALINMIÞ" And (ilSec = "TUM" Or ATIL_TESIS_IL(CStr(x(3))) = ilSec) Then
                i = i + 1
                sonuc(i, 1) = x(2): sonuc(i, 2) = x(3): sonuc(i, 3) = x(5) & IIf(Len(x(6)) > 0, " / " & x(6), ""): sonuc(i, 4) = x(9)
                sonuc(i, 5) = x(10): sonuc(i, 6) = -x(11): sonuc(i, 7) = x(7): sonuc(i, 8) = x(12): sonuc(i, 9) = Abs(x(20))
                sonuc(i, 10) = SA_SATICI_AD(x(8))
            End If
        Next x
        ws.Range(ws.Cells(a1, 2), ws.Cells(a1 + nF - 1, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 7), ws.Cells(a1 + nF - 1, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 10), ws.Cells(a1 + nF - 1, 10)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(a1 + nF - 1, 10)).Value2 = sonuc
        r = a1 + nF - 1
        SA_TABLO_BICIM ws, a1, r
        ws.Range(ws.Cells(a1, 2), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).Font.Color = RGB(91, 33, 182)
        ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)).Font.Color = RGB(91, 33, 182)
        ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10)).ShrinkToFit = True
    Else
        r = a1
        ws.Cells(r, 5).Value2 = "Fazla teslim alýnmýþ sipariþ yok."
        ws.Cells(r, 5).Font.Italic = True: ws.Cells(r, 5).Font.Color = RGB(100, 116, 139)
    End If
    r = r + 2
    ws.Cells(r, 1).Value2 = "Tam listeler (tüm açýk talepler / sipariþler, yolda olanlar, yeterli ve fazla stok): EXCEL'E AKTAR.  Tutarlar: miktar x AKSORA stok birim deðeri."
    ws.Cells(r, 1).Font.Size = 9: ws.Cells(r, 1).Font.Color = RGB(71, 85, 105)
    Y_FILIGRAN ws
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Sub

' Ortak tablo bicimi (10 sutun): kenar/zebra, il ve malzeme ortada, 6-7 miktar, 8 birim, 9 TL.
Private Sub SA_TABLO_BICIM(ByVal ws As Worksheet, ByVal a1 As Long, ByVal r As Long)
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 10))
    ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 21
    ws.Range(ws.Cells(a1, 1), ws.Cells(r, 1)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).IndentLevel = 1
    ws.Range(ws.Cells(a1, 8), ws.Cells(r, 8)).HorizontalAlignment = xlCenter
    AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6))
    ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).Font.bold = True
    ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)).NumberFormat = "#,##0.00 ""TL"""
    ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)).Font.bold = True
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
End Sub

'---------- KRITIK STOK (Malzeme Stok birimi) ----------
' Kaynaklar (ek SAP okumasi yok): stok = CDP/EPP/ILCE/YUKLENICI stok sayfalari (D/K + yuklenici depolari, ATIL STOK ile ayni kapsam);
' sarf = ATIL STOK SAP okumasi (MB51, son 6 ay; 201/221/241/261/281/291 ve iptalleri); acik talep / siparis = SATINALMA KONTROL okumasi.
' Aylik sarf = son 6 ay sarf / 6. Kapsam = stok / aylik sarf. Hedef: 3 aylik ihtiyac.
' KRITIK: stok 1 aydan az yeter ve yoldakilerle 3 ayi bulmaz. AZALIYOR: 3 aydan az ve yoldakilerle 3 ayi bulmaz.
' YOLDA: stok 3 aydan az ama acik talep / siparisle 3 ay karsilanir. YETERLI: 3-12 ay. FAZLA STOK: 12 aydan fazla.
' DUZENSIZ SARF: son 6 ayin 3'unden azinda sarf var (proje / tek seferlik cikis); stok 3 aydan az olsa da kritik sayilmaz.
'   (Aylik dagilim ATIL STOK SAP okumasiyla gelir; eski kayitta yoksa butun sarf duzenli kabul edilir.)
' Onerilen talep = 3 aylik ihtiyac - (stok + acik talep + acik siparis) - diger illerin atil stogundan transfer (ayni sistem, paylastirmali).
' Donus: Array(0 il kodu, 1 il, 2 sistem, 3 UY, 4 malzeme, 5 tanim, 6 birim, 7 serbest stok, 8 yuklenici stok, 9 aylik sarf,
'   10 kapsam ay (-1: sarf yok), 11 acik talep, 12 acik siparis, 13 yoldakilerle kapsam, 14 onerilen talep, 15 birim deger,
'   16 tahmini tutar, 17 atil transfer metni, 18 atil transfer miktari, 19 durum, 20 son 6 ay sarf, 21 son sarf tarihi,
'   22 sarf olan ay sayisi (-1: bilinmiyor), 23 atil transfer kaynaklari "ILKODU=miktar;...")
Private Function KS_ANALIZ(ByRef okuma As Variant, ByRef saTarih As Date) As Collection
    Dim tum As Object, kayit As Object, havuz As Object, acik As Object, c As Collection, x As Variant, r As Variant, bilgi As Variant
    Dim k As Variant, uy As String, mal As String, sis As String, il As String, kr As Variant, ok As Double, sarf6 As Double
    Dim aylik As Double, serbest As Double, yuk As Double, bd As Double, tanim As String, birim As String, acT As Double, acS As Double
    Dim kap As Double, kapG As Double, ihtiyac As Double, durum As String, oneri As Double, tMik As Double, tMetin As String
    Dim il2 As Variant, uy2 As String, enIl As String, enMik As Double, al As Double, ham As Collection, idx() As Long
    Dim anah() As String, n As Long, i As Long, a As Variant, sBilgi As String, q As Double, ak As String, aySay As Long
    Dim saKayit As Collection, kk As Variant, tKay As String, hk As String, atilIlk As Object, fHavuz As Object, fz As Double
    Dim kullanK As Object, il3 As String, bb As String, sx As Object
    Set KS_ANALIZ = New Collection
    Set kayit = ATIL_KAYIT_OKU(okuma)
    If kayit.Count = 0 Then Exit Function
    Set tum = ATIL_TUM_STOK()
    ' Diger illerin atil stogu (transfer havuzu): ATIL STOK hesabiyla ayni (en eski katman).
    Set havuz = CreateObject("Scripting.Dictionary"): havuz.CompareMode = vbTextCompare
    On Error Resume Next
    Set c = ATIL_HESAPLA(bilgi)
    On Error GoTo 0
    If Not c Is Nothing Then
        For Each x In c
            If IsArray(x(20)) Then If x(20)(3) > 0.0005 Then havuz(CStr(x(2)) & "|" & CStr(x(3))) = CDbl(x(20)(3))
        Next x
    End If
    Set atilIlk = CreateObject("Scripting.Dictionary"): atilIlk.CompareMode = vbTextCompare
    For Each kk In havuz.keys
        atilIlk(CStr(kk)) = havuz(kk)
    Next kk
    Set fHavuz = CreateObject("Scripting.Dictionary"): fHavuz.CompareMode = vbTextCompare
    Set kullanK = CreateObject("Scripting.Dictionary"): kullanK.CompareMode = vbTextCompare
    ' Acik talep / siparis (UY|malzeme -> Array(talep, siparis, birim))
    Set acik = CreateObject("Scripting.Dictionary"): acik.CompareMode = vbTextCompare
    Set saKayit = SA_KAYIT_OKU(saTarih, sBilgi)
    ' Satinalma kontrolunde acik talep / siparis icin ayrilan atil stok kritik stok transferinde tekrar kullanilmaz.
    If saKayit.Count > 0 Then
        For Each x In SA_ANALIZ(saKayit)
            If UBound(x) >= 24 Then
                For Each kk In AN_KAYNAKLAR(CStr(x(24)))
                    hk = AKSORA_IL_TESIS(CStr(kk(0)), CStr(x(1))) & "|" & Y_KOD_NORM(x(9))
                    If havuz.Exists(hk) Then havuz(hk) = application.Max(0, havuz(hk) - kk(1))
                    kullanK(hk) = ATIL_DS(kullanK, hk) + kk(1)
                Next kk
            End If
        Next x
    End If
    ' Gonderen il kendi 3 aylik ihtiyacini (son 6 ay ortalamasi) depoda tutar; transfer havuzu D/K stogunu asamaz.
    For Each kk In havuz.keys
        hk = CStr(kk): il3 = ATIL_TESIS_IL(Left$(hk, InStr(hk, "|") - 1)): bb = vbNullString
        If Len(il3) > 0 Then
            If tum.Exists(il3) Then
                Set sx = tum(il3)(0)
                If sx.Exists(hk) Then bb = CStr(sx(hk)(2))
            End If
            havuz(hk) = application.Min(havuz(hk), AN_DISARI(tum, kayit, il3, hk, kullanK, bb))
        End If
    Next kk
    For Each r In saKayit
        ak = Trim$(CStr(r(4))) & "|" & Y_KOD_NORM(r(8))
        If r(0) = "T" Then q = SA_SAYI(r(11)) Else q = SA_SAYI(r(15))
        If q > 0.0005 And Len(ak) > 2 Then
            If Not acik.Exists(ak) Then acik.Add ak, Array(0#, 0#, Trim$(CStr(r(12))), Trim$(CStr(r(9))))
            a = acik(ak)
            If r(0) = "T" Then a(0) = a(0) + q Else a(1) = a(1) + q
            acik(ak) = a
        End If
    Next r
    ' 1. gecis: hesap
    Set ham = New Collection
    For Each k In kayit.keys
        n = n + 1: If (n And 255) = 0 Then AKSORA_BEKLE_NABIZ
        kr = kayit(k)
        uy = Left$(CStr(k), InStr(CStr(k), "|") - 1): mal = Mid$(CStr(k), InStr(CStr(k), "|") + 1)
        sis = ATIL_SISTEM(uy): il = ATIL_TESIS_IL(uy)
        If sis = "CDP" Then ok = okuma(0) Else ok = okuma(1)
        sarf6 = kr(3)
        If ok > 0 And sarf6 > 0.0005 And Len(il) > 0 Then
            serbest = 0: yuk = 0: bd = 0
            SA_STOK tum, il, CStr(k), serbest, yuk, bd
            If bd <= 0 Then bd = SA_BIRIM_DEGER(tum, sis, mal)
            KS_MAL_BILGI tum, sis, mal, tanim, birim
            acT = 0: acS = 0
            If acik.Exists(CStr(k)) Then
                a = acik(CStr(k))
                If Len(birim) = 0 Or Len(CStr(a(2))) = 0 Or UCase$(CStr(a(2))) = UCase$(birim) Then acT = a(0): acS = a(1)
                If Len(tanim) = 0 Then tanim = CStr(a(3))
                If Len(birim) = 0 Then birim = CStr(a(2))
            End If
            aylik = sarf6 / 6
            kap = (serbest + yuk) / aylik
            kapG = (serbest + yuk + acT + acS) / aylik
            aySay = KS_AY_SAYISI(CStr(kr(8)))
            ' Aylik dagilim yoksa da kesin olan: adetli malzemede 6 ayda 3 adetten az sarf en fazla 2 ayda olabilir.
            If aySay < 0 And sarf6 < 2.9995 And KS_YUKARI(0.5, birim) = 1 Then aySay = Int(sarf6 + 0.0005)
            If aySay >= 0 And aySay < 3 And kap < 3 Then
                durum = "DÜZENSÝZ SARF"
            ElseIf kap < 1 And kapG < 3 Then
                durum = "KRÝTÝK"
            ElseIf kap < 3 And kapG < 3 Then
                durum = "AZALIYOR"
            ElseIf kap < 3 Then
                durum = "YOLDA"
            ElseIf kap <= 12 Then
                durum = "YETERLÝ"
            Else
                durum = "FAZLA STOK"
            End If
            ham.Add Array(il, Y_IL_ADI(il), sis, uy, mal, tanim, birim, serbest, yuk, aylik, kap, acT, acS, kapG, 0#, bd, 0#, _
                vbNullString, 0#, durum, sarf6, kr(4), aySay, vbNullString)
        End If
    Next k
    If ham.Count = 0 Then Exit Function
    ' 2. gecis: en kritikten baslayarak atil transfer paylastirmasi ve onerilen talep.
    ReDim anah(1 To ham.Count): ReDim idx(1 To ham.Count)
    i = 0
    For Each x In ham
        i = i + 1: idx(i) = i
        anah(i) = KS_DURUM_SIRA(CStr(x(19))) & Format$(application.Min(x(10), 9999) * 1000, "0000000000")
    Next x
    Y_SIRALA anah, idx, 1, ham.Count
    For i = 1 To ham.Count
        x = ham(idx(i))
        If x(19) = "KRÝTÝK" Or x(19) = "AZALIYOR" Then
            ihtiyac = 3 * x(9) - (x(7) + x(8) + x(11) + x(12))
            ' Adetli malzemede transfer de satin alma da tam sayi (1,5 adet transfer onerilmez).
            If ihtiyac > 0.0005 Then ihtiyac = KS_YUKARI(ihtiyac, CStr(x(6)))
            tMik = 0: tMetin = vbNullString: tKay = vbNullString
            Do While ihtiyac > 0.0005
                enIl = vbNullString: enMik = 0
                For Each il2 In ADM_ILLER()
                    If CStr(il2) <> CStr(x(0)) Then
                        uy2 = AKSORA_IL_TESIS(CStr(il2), CStr(x(2))) & "|" & CStr(x(4))
                        If havuz.Exists(uy2) Then If havuz(uy2) > enMik Then enMik = havuz(uy2): enIl = CStr(il2)
                    End If
                Next il2
                If enMik <= 0.0005 Then Exit Do
                al = application.Min(ihtiyac, enMik)
                havuz(AKSORA_IL_TESIS(enIl, CStr(x(2))) & "|" & CStr(x(4))) = enMik - al
                ihtiyac = ihtiyac - al: tMik = tMik + al
                tMetin = tMetin & IIf(Len(tMetin) > 0, ", ", "") & Y_IL_ADI(enIl) & ": " & ADM_ADET(al)
                tKay = tKay & IIf(Len(tKay) > 0, ";", "") & enIl & "=" & AN_SAYI_YAZ(al)
            Loop
            ' Atil yetmezse: diger illerin FAZLA stogu (serbest stogun atil disi ve 12 aylik ihtiyacini asan kismi).
            Do While ihtiyac > 0.0005
                enIl = vbNullString: enMik = 0
                For Each il2 In ADM_ILLER()
                    If CStr(il2) <> CStr(x(0)) Then
                        uy2 = AKSORA_IL_TESIS(CStr(il2), CStr(x(2))) & "|" & CStr(x(4))
                        If Not fHavuz.Exists(uy2) Then fHavuz(uy2) = KS_FAZLA(tum, kayit, atilIlk, acik, CStr(il2), uy2, CStr(x(6)))
                        If fHavuz(uy2) > enMik Then enMik = fHavuz(uy2): enIl = CStr(il2)
                    End If
                Next il2
                If enMik <= 0.0005 Then Exit Do
                al = application.Min(ihtiyac, enMik)
                fHavuz(AKSORA_IL_TESIS(enIl, CStr(x(2))) & "|" & CStr(x(4))) = enMik - al
                ihtiyac = ihtiyac - al: tMik = tMik + al
                tMetin = tMetin & IIf(Len(tMetin) > 0, ", ", "") & Y_IL_ADI(enIl) & " (fazla): " & ADM_ADET(al)
                tKay = tKay & IIf(Len(tKay) > 0, ";", "") & "F:" & enIl & "=" & AN_SAYI_YAZ(al)
            Loop
            If ihtiyac > 0.0005 Then oneri = KS_YUKARI(ihtiyac, CStr(x(6))) Else oneri = 0
            x(14) = oneri: x(16) = Round(oneri * x(15), 2): x(17) = tMetin: x(18) = tMik: x(23) = tKay
        End If
        KS_ANALIZ.Add x
    Next i
End Function

Private Function KS_DURUM_SIRA(ByVal d As String) As String
    Select Case d
        Case "KRÝTÝK": KS_DURUM_SIRA = "1"
        Case "AZALIYOR": KS_DURUM_SIRA = "2"
        Case "YOLDA": KS_DURUM_SIRA = "3"
        Case "DÜZENSÝZ SARF": KS_DURUM_SIRA = "4"
        Case "YETERLÝ": KS_DURUM_SIRA = "5"
        Case Else: KS_DURUM_SIRA = "6"
    End Select
End Function

' Son 6 ayda sarf olan ay sayisi; aylik dagilim yoksa -1.
Private Function KS_AY_SAYISI(ByVal t As String) As Long
    Dim p As Variant, n As Long, x As Double
    If Len(Trim$(t)) = 0 Then KS_AY_SAYISI = -1: Exit Function
    For Each p In Split(t, ";")
        If InStr(CStr(p), "=") > 0 Then
            x = Val(Mid$(CStr(p), InStr(CStr(p), "=") + 1))
            If x > 0.0005 Then n = n + 1
        End If
    Next p
    ' Son 6 ay penceresi 7 takvim ayina dokunabilir; gosterim 6 ile sinirli.
    If n > 6 Then n = 6
    KS_AY_SAYISI = n
End Function

' Bir ilin fazla stogu: serbest (D/K) stok - atil kismi - 12 aylik ihtiyac; adetli birimde asagi tam sayi.
' Ilin ayni malzeme icin acik talebi / siparisi varsa (kendi ihtiyaci icin satin aliyor) stogu fazla sayilmaz.
Private Function KS_FAZLA(ByVal tum As Object, ByVal kayit As Object, ByVal atilIlk As Object, ByVal acik As Object, ByVal il As String, _
    ByVal k As String, ByVal birim As String) As Double
    Dim serbest As Double, yuk As Double, bd As Double, aylik As Double, atil As Double, f As Double
    If acik.Exists(k) Then Exit Function
    bd = -1
    SA_STOK tum, il, k, serbest, yuk, bd
    If serbest <= 0.0005 Then Exit Function
    If kayit.Exists(k) Then aylik = application.Max(0, CDbl(kayit(k)(3))) / 6
    If atilIlk.Exists(k) Then atil = atilIlk(k)
    f = serbest - atil - 12 * aylik
    If f <= 0.0005 Then Exit Function
    If KS_YUKARI(0.5, birim) = 1 Then f = Int(f + 0.000001)
    KS_FAZLA = f
End Function

' Bir ilin BASKA ile verebilecegi atil siniri: D/K stogu - kendi 3 aylik ihtiyaci (son 6 ay ortalamasi) - zaten ayrilan.
' Gonderen il nakilden sonra kendi ihtiyacini karsilayamaz duruma dusmez (adetli birimde asagi tam sayi).
Private Function AN_DISARI(ByVal tum As Object, ByVal kayit As Object, ByVal il As String, ByVal k As String, ByVal kullan As Object, _
    ByVal birim As String) As Double
    Dim serbest As Double, yuk As Double, bd As Double, aylik As Double, f As Double
    bd = -1
    SA_STOK tum, il, k, serbest, yuk, bd
    If kayit.Exists(k) Then aylik = application.Max(0, CDbl(kayit(k)(3))) / 6
    f = serbest - 3 * aylik - ATIL_DS(kullan, k)
    If f <= 0.0005 Then Exit Function
    If KS_YUKARI(0.5, birim) = 1 Then f = Int(f + 0.000001)
    AN_DISARI = f
End Function

' Adetli birimlerde yukari tam sayiya, digerlerinde 2 basamaga yukari yuvarlanir.
Private Function KS_YUKARI(ByVal x As Double, ByVal birim As String) As Double
    Select Case UCase$(Trim$(birim))
        Case "ADT", "AD", "SET", "TK", "ST", "PAK", "KUT", "TOP", "RUL", "CFT", "ÇFT"
            KS_YUKARI = -Int(-Round(x, 6))
        Case Else
            KS_YUKARI = -Int(-Round(x * 100, 6)) / 100
    End Select
End Function

' Malzeme tanimi ve birimi: once ayni sistemde stogu olan ilden.
Private Sub KS_MAL_BILGI(ByVal tum As Object, ByVal sis As String, ByVal mal As String, ByRef tanim As String, ByRef birim As String)
    Dim il As Variant, k As String, s As Object
    tanim = vbNullString: birim = vbNullString
    For Each il In ADM_ILLER()
        If tum.Exists(CStr(il)) Then
            Set s = tum(CStr(il))(0)
            k = AKSORA_IL_TESIS(CStr(il), sis) & "|" & mal
            If s.Exists(k) Then
                If Len(tanim) = 0 Then tanim = Trim$(CStr(s(k)(3)))
                If Len(birim) = 0 Then birim = Trim$(CStr(s(k)(2)))
                If Len(tanim) > 0 And Len(birim) > 0 Then Exit Sub
            End If
        End If
    Next il
End Sub

Private Function KS_KAPSAM_METNI(ByVal x As Double) As Variant
    If x < 0 Then KS_KAPSAM_METNI = "-" Else KS_KAPSAM_METNI = Round(x, 1)
End Function

Public Function AKSORA_KRITIK_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> KS_SAYFA Then Exit Function
    AKSORA_KRITIK_SAYFA = (CStr(sh.Range("BX1").Value2) = KS_ETIKET)
End Function

Public Sub AKSORA_KRITIK_AC()
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ' Kritik stok SATIN ALMA sayfasinda (eski dugmeler bu sayfayi acar).
    ac = AKSORA_BEKLE_AC("AKSORA  |  SATIN ALMA", "Satýn alma sayfasý hazýrlanýyor...")
    On Error GoTo son
    SA_GOSTER vbNullString
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Kritik stok sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_KRITIK_IL_SEC()
    Dim ac As Boolean, no As Long, metin As String, il As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error Resume Next
    il = ThisWorkbook.Worksheets(KS_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(il) = 0 Then il = "TUM"
    ac = AKSORA_BEKLE_AC("AKSORA  |  KRÝTÝK STOK", "Kritik stok hesaplanýyor...")
    On Error GoTo son
    SA_GOSTER il
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Kritik stok sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

' Satin alma Excel'ine kritik stok sayfalari: "Satýn Alýnacaklar" (kritik + azalan) ve "Stok Kapsamý" (son 6 ayda sarfi olan tum malzemeler).
Private Sub KS_EXCEL_EKLE(ByVal wb As Workbook)
    Dim an As Collection, okuma As Variant, saTarih As Date, c As Worksheet, veri() As Variant, x As Variant, n As Long, i As Long
    Dim sayfa As Long, ust As String, hz As Range, j2 As Variant
    Set an = KS_ANALIZ(okuma, saTarih)
    If an.Count = 0 Then Exit Sub
    For sayfa = 1 To 2
        n = 0
        For Each x In an
            If sayfa = 2 Or x(14) > 0.0005 Then n = n + 1
        Next x
        Set c = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        If n = 0 Then
            ReDim veri(1 To 1, 1 To 21): veri(1, 6) = "Kayýt yok.": n = 1
        Else
            ReDim veri(1 To n, 1 To 21)
            i = 0
            For Each x In an
                If sayfa = 2 Or x(14) > 0.0005 Then
                    i = i + 1
                    veri(i, 1) = x(19): veri(i, 2) = x(1): veri(i, 3) = x(2): veri(i, 4) = x(3): veri(i, 5) = x(4): veri(i, 6) = x(5)
                    veri(i, 7) = x(6): veri(i, 8) = Round(x(7) + x(8), 3): veri(i, 9) = Round(x(20), 3): veri(i, 10) = Round(x(9), 2)
                    veri(i, 11) = AN_SURE_METNI(x(10)): veri(i, 12) = Round(x(11), 3): veri(i, 13) = Round(x(12), 3)
                    veri(i, 14) = x(17): veri(i, 15) = Round(x(18), 3): veri(i, 16) = x(14): veri(i, 17) = Round(x(15), 2)
                    veri(i, 18) = x(16)
                    If x(21) > 0 Then veri(i, 19) = Format$(CDate(x(21)), "dd.mm.yyyy")
                    If x(22) >= 0 Then veri(i, 20) = CStr(x(22)) Else veri(i, 20) = "-"
                    veri(i, 21) = AN_SURE_METNI(x(13))
                End If
            Next x
        End If
        ust = "SATIN ALMA  |  " & IIf(sayfa = 1, "Satýn alýnacaklar (kritik ve azalan)", "Stok kapsamý (son 6 ayda sarfý olan tüm malzemeler)")
        AKSORA_EXCEL_SAYFA c, Array("Durum", "Ýl", "Sistem", "ÜY", "Malzeme", "Kýsa metin", "Birim", "Stok (D/K + yük.)", _
            "Son 6 ay sarf", "Aylýk ortalama sarf", "Ne kadar yeter", "Açýk talep", "Açýk sipariþ", "Transfer (il: miktar)", "Transfer miktarý", _
            "Alýnacak miktar", "Stok birim deðeri (TL)", "Tahmini tutar (TL)", "Son sarf tarihi", "Sarf olan ay sayýsý", "Yoldakilerle ne kadar yeter"), _
            veri, n, Array(14, 11, 7, 7, 13, 40, 7, 12, 11, 11, 10, 10, 10, 28, 11, 12, 15, 17, 12, 10, 11), _
            Array("@", "@", "@", "@", "0", "@", "@", "General", "General", "General", "@", "General", "General", "@", "General", _
                "General", "#,##0.00 ""TL""", "#,##0.00 ""TL""", "@", "@", "@"), _
            Array(xlCenter, xlLeft, xlCenter, xlCenter, xlCenter, xlLeft, xlCenter, xlRight, xlRight, xlRight, xlCenter, xlRight, xlRight, _
                xlLeft, xlRight, xlRight, xlRight, xlRight, xlCenter, xlCenter, xlCenter), ust, _
            "Ne kadar yeter = stok / aylýk ortalama sarf (1 ay = 30 gün)  |  Alýnacak = 3 aylýk ihtiyaç - stok - yoldakiler - transfer (atýl veya fazla stok)", _
            IIf(sayfa = 1, "Satýn Alýnacaklar", "Stok Kapsamý"), Empty
        For Each j2 In Array(8, 9, 10, 12, 13, 15, 16)
            AKSORA_V13_MIKTAR_BICIMI c.Range(c.Cells(5, j2), c.Cells(n + 4, j2))
        Next j2
        For i = 1 To n
            Set hz = c.Cells(i + 4, 1)
            Select Case CStr(hz.Value2)
                Case "KRÝTÝK": hz.Interior.Color = RGB(220, 38, 38): hz.Font.Color = vbWhite: hz.Font.bold = True
                Case "AZALIYOR": hz.Interior.Color = RGB(253, 186, 116): hz.Font.Color = RGB(124, 45, 18): hz.Font.bold = True
                Case "YOLDA": hz.Interior.Color = RGB(219, 234, 254): hz.Font.Color = RGB(30, 64, 175)
                Case "DÜZENSÝZ SARF": hz.Interior.Color = RGB(226, 232, 240): hz.Font.Color = RGB(51, 65, 85)
                Case "FAZLA STOK": hz.Interior.Color = RGB(237, 233, 254): hz.Font.Color = RGB(91, 33, 182)
            End Select
        Next i
    Next sayfa
End Sub

Public Sub AKSORA_KRITIK_EXCEL()
    AKSORA_SATINALMA_EXCEL
End Sub

'---------- Analiz onbellegi ve veri yasi ----------
Public Sub AN_ONB_AC()
    If mOnbDerinlik <= 0 Or Not AN_ONB_GECERLI() Then
        mOnbDerinlik = 0
        Set mOnbTum = Nothing: Set mOnbHes = Nothing: mOnbBilgi = Empty
        mOnbZaman = Timer
    End If
    mOnbDerinlik = mOnbDerinlik + 1
End Sub

Public Sub AN_ONB_KAPAT()
    mOnbDerinlik = mOnbDerinlik - 1
    If mOnbDerinlik <= 0 Then
        mOnbDerinlik = 0
        Set mOnbTum = Nothing: Set mOnbHes = Nothing: mOnbBilgi = Empty
    End If
End Sub

Private Function AN_ONB_GECERLI() As Boolean
    Dim fark As Double
    If mOnbDerinlik <= 0 Then Exit Function
    fark = Timer - mOnbZaman
    If fark < 0 Then fark = fark + 86400
    AN_ONB_GECERLI = (fark < 120)
End Function

' Veri yasi: tarih AN_ESKI_GUN gunden eskiyse sayfanin bilgi satiri (A9) kirmizi uyariyla baslar.
Private Sub AN_YAS_YAZ(ByVal ws As Worksheet, ByVal tarih As Double, ByVal ne As String)
    Dim g As Long
    If tarih <= 0 Then Exit Sub
    g = Int(CDbl(Now)) - Int(tarih)
    If g < AN_ESKI_GUN Then Exit Sub
    ws.Range("A9").Value2 = ChrW(9888) & "  " & ne & " " & g & " GÜN ÖNCE OKUNDU – SAP'DEN YENÝDEN OKUYUN   |   " & CStr(ws.Range("A9").Value2)
    With ws.Range("A9").Font
        .Italic = False: .bold = True: .Color = RGB(185, 28, 28)
    End With
End Sub

Private Function AN_EN_ESKI(ByVal a As Double, ByVal b As Double) As Double
    If a <= 0 Then AN_EN_ESKI = b: Exit Function
    If b <= 0 Then AN_EN_ESKI = a: Exit Function
    If a < b Then AN_EN_ESKI = a Else AN_EN_ESKI = b
End Function

' Sayi -> nokta ondalikli metin (yerel ayardan bagimsiz; AN_SAYI_OKU ile geri okunur).
Private Function AN_SAYI_YAZ(ByVal x As Double) As String
    AN_SAYI_YAZ = Replace(CStr(Round(x, 4)), ",", ".")
End Function

Private Function AN_SAYI_OKU(ByVal t As String) As Double
    AN_SAYI_OKU = Val(Trim$(t))
End Function

' "IL=miktar;F:IL=miktar" -> Collection of Array(il kodu, miktar, kaynak: "A" atil / "F" fazla stok)
Private Function AN_KAYNAKLAR(ByVal t As String) As Collection
    Dim p As Variant, q() As String
    Set AN_KAYNAKLAR = New Collection
    If Len(Trim$(t)) = 0 Then Exit Function
    For Each p In Split(t, ";")
        q = Split(CStr(p), "=")
        If UBound(q) = 1 Then
            If AN_SAYI_OKU(q(1)) > 0.0005 Then
                If Left$(q(0), 2) = "F:" Then
                    AN_KAYNAKLAR.Add Array(Mid$(q(0), 3), AN_SAYI_OKU(q(1)), "F")
                Else
                    AN_KAYNAKLAR.Add Array(q(0), AN_SAYI_OKU(q(1)), "A")
                End If
            End If
        End If
    Next p
End Function

'==================== TRANSFER LISTESI (Malzeme Stok birimi) ====================
' Tek soru: hangi malzeme, nereden, nereye, ne kadar, ne kazandiririz. Kaynak: SATINALMA KONTROLU (acik talep / siparis
' atil stoktan karsilanir) ve KRITIK STOK (azalan malzeme diger ilin atil stogundan). Atil stok paylastirmali; ayni stok iki kez
' onerilmez (kritik stok satinalmadan kalan atil stogu kullanir). Kazanc = miktar x AKSORA stok birim degeri (satin alinmayan tutar).
' Gonderen il kendi acik belgesini once kendi atil stoguyla karsilar, kendi 3 aylik ihtiyacini korur; acik belgesi olan il fazla saymaz.
' Donus: kazanc buyukten kucuge Collection of Array(0 nereden kod, 1 nereye kod, 2 sistem, 3 malzeme, 4 tanim, 5 miktar, 6 birim,
'   7 kazanc TL, 8 ne yapilacak, 9 gerekce, 10 tur: "TRANSFER" / "KENDÝ ATIL STOÐU", 11 ne yapilacak (ayrintili, belge eylemleriyle),
'   12 gerekce: gonderen il, 13 gerekce: alan il, 14 kazanc hesabi (11-14 yalniz ayrinti = True), 15 atil stoktan gelen miktar)
Private Function AN_TRANSFERLER(ByRef saTarih As Date, ByRef okuma As Variant, Optional ByVal ayrinti As Boolean) As Collection
    Dim d As Object, saKayit As Collection, x As Variant, kk As Variant, hedef As String, o As Variant, sBilgi As String
    Dim an As Collection, kazV() As Double, idx() As Long, kod() As String, i As Long, n As Long, gerekce As String
    Dim belge As String, alan As String, eylem As String, b As String, tum As Object, kayA As Object, okA As Variant
    Dim atl As Object, gon As Object, c As Collection, bilgi As Variant, k As String, dEylem As String, g1 As String, g2 As String, g3 As String
    Set AN_TRANSFERLER = New Collection
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set saKayit = SA_KAYIT_OKU(saTarih, sBilgi)
    If saKayit.Count > 0 Then
        For Each x In SA_ANALIZ(saKayit)
            If UBound(x) >= 24 Then
                hedef = ATIL_TESIS_IL(CStr(x(3)))
                belge = IIf(x(0) = "T", "Talep ", "Sipariþ ") & CStr(x(5)) & IIf(Len(CStr(x(6))) > 0, "/" & CStr(x(6)), "")
                For Each kk In AN_KAYNAKLAR(CStr(x(24)))
                    alan = vbNullString: eylem = vbNullString
                    If ayrinti Then AN_SA_METIN x, hedef, belge, kk(1), alan, eylem
                    AN_TR_EKLE d, CStr(kk(0)), hedef, CStr(x(1)), Y_KOD_NORM(x(9)), CStr(x(10)), kk(1), CStr(x(12)), kk(1) * x(18), belge, _
                        (x(0) = "T"), False, alan, eylem
                Next kk
            End If
        Next x
    End If
    Set an = KS_ANALIZ(okuma, saTarih)
    For Each x In an
        If (x(19) = "KRÝTÝK" Or x(19) = "AZALIYOR") And Len(CStr(x(23))) > 0 Then
            ' Alan ilin stogu bugunku tuketimle kac ay yeter (stok / son 6 ay ortalama aylik sarf).
            If x(7) + x(8) <= 0.0005 Then
                gerekce = AN_IL_EK(CStr(x(0)), "de") & " stok yok; ayda ort. " & ADM_ADET(Round(x(9), 1)) & " " & CStr(x(6)) & " kullanýlýyor"
            Else
                gerekce = AN_IL_EK(CStr(x(0)), "in") & " stoðu " & AN_SURE_METNI(x(10)) & " yeter (stok " & _
                    ADM_ADET(Round(x(7) + x(8), 3)) & ", ayda ort. " & ADM_ADET(Round(x(9), 1)) & " " & CStr(x(6)) & " kullanýlýyor)"
            End If
            alan = vbNullString
            If ayrinti Then alan = AN_KS_METIN(x)
            For Each kk In AN_KAYNAKLAR(CStr(x(23)))
                AN_TR_EKLE d, CStr(kk(0)), CStr(x(0)), CStr(x(2)), CStr(x(4)), CStr(x(5)), kk(1), CStr(x(6)), kk(1) * x(15), gerekce, False, _
                    (kk(2) = "F"), alan, vbNullString
            Next kk
        End If
    Next x
    n = d.Count
    If n = 0 Then Exit Function
    If ayrinti Then
        Set tum = ATIL_TUM_STOK()
        Set kayA = ATIL_KAYIT_OKU(okA)
        ' Atil bilgisi: UY|malzeme -> Array(atil miktari, en yeni atil girisin tarihi, kac gundur atil)
        Set atl = CreateObject("Scripting.Dictionary"): atl.CompareMode = vbTextCompare
        On Error Resume Next
        Set c = ATIL_HESAPLA(bilgi)
        On Error GoTo 0
        If Not c Is Nothing Then
            For Each x In c
                If IsArray(x(20)) Then If x(20)(3) > 0.0005 Then atl(CStr(x(2)) & "|" & CStr(x(3))) = Array(CDbl(x(20)(3)), CStr(x(9)), CStr(x(11)))
            Next x
        End If
        ' Gonderen ilin bu listedeki toplam cikisi (baska ile nakil + kendi belgesinde kullanim): UY|malzeme -> Array(miktar, il listesi)
        Set gon = CreateObject("Scripting.Dictionary"): gon.CompareMode = vbTextCompare
        For Each kk In d.keys
            o = d(kk)
            k = AKSORA_IL_TESIS(CStr(o(0)), CStr(o(2))) & "|" & CStr(o(3))
            If Not gon.Exists(k) Then gon.Add k, Array(0#, vbNullString)
            x = gon(k): x(0) = x(0) + o(5)
            x(1) = x(1) & IIf(Len(x(1)) > 0, ", ", "") & IIf(o(0) = o(1), "kendi belgesi", Y_IL_ADI(CStr(o(1)))) & " " & ADM_ADET(Round(o(5), 3))
            gon(k) = x
        Next kk
    End If
    ReDim kazV(1 To n): ReDim idx(1 To n): ReDim kod(1 To n)
    For Each kk In d.keys
        i = i + 1: idx(i) = i: kod(i) = CStr(kk): kazV(i) = Round(d(kk)(7), 2)
    Next kk
    AN_SIRALA_AZALAN kazV, idx, 1, n
    For i = 1 To n
        o = d(kod(idx(i)))
        b = CStr(o(6))
        If o(0) = o(1) Then
            o(10) = "KENDÝ ATIL STOÐU"
            o(8) = "Depodaki atýl stoðu kullan" & IIf(o(11), "; talebi iptal et / azalt", "; sipariþi azalt")
            dEylem = AN_IL_EK(CStr(o(0)), "de") & " depodaki atýl stoktan " & ADM_ADET(Round(o(5), 3)) & " " & b & " kullan, bu kadar satýn alma yapma."
        Else
            o(10) = "TRANSFER"
            o(8) = Y_IL_ADI(CStr(o(0))) & " " & ChrW(8594) & " " & Y_IL_ADI(CStr(o(1))) & " stok nakli" & IIf(o(13), "  (fazla stoktan)", "  (atýl stoktan)")
            dEylem = Y_IL_ADI(CStr(o(0))) & " " & ChrW(8594) & " " & Y_IL_ADI(CStr(o(1))) & " stok nakli: " & ADM_ADET(Round(o(5), 3)) & " " & b & " gönder ("
            If o(16) > 0.0005 And o(17) > 0.0005 Then
                dEylem = dEylem & ADM_ADET(Round(o(16), 3)) & " " & b & " atýl stoktan + " & ADM_ADET(Round(o(17), 3)) & " " & b & " fazla stoktan)."
            ElseIf o(17) > 0.0005 Then
                dEylem = dEylem & "fazla stoktan)."
            Else
                dEylem = dEylem & "atýl stoktan)."
            End If
        End If
        g1 = vbNullString: g2 = vbNullString: g3 = vbNullString
        If ayrinti Then
            If Len(CStr(o(15))) > 0 Then dEylem = dEylem & " " & CStr(o(15))
            g1 = AN_GONDEREN_METIN(o, tum, kayA, atl, gon)
            g2 = CStr(o(14))
            g3 = AN_KAZANC_METIN(o, tum)
        End If
        AN_TRANSFERLER.Add Array(o(0), o(1), o(2), o(3), o(4), Round(o(5), 3), o(6), Round(o(7), 2), o(8), o(9), o(10), dEylem, g1, g2, g3, _
            Round(o(16), 3))
    Next i
End Function

' Ayni rota + malzeme tek satir. Kisa gerekce (sayfa) en fazla 3 belge + adet; ayrintili alan metni ve belge eylemleri kisaltilmaz.
' o: 0 kaynak, 1 hedef, 2 sistem, 3 malzeme, 4 tanim, 5 miktar, 6 birim, 7 kazanc, 8 ne yapilacak, 9 kisa gerekce, 10 tur,
'    11 talep var, 12 kaynak sayisi, 13 fazla var, 14 alan il gerekcesi, 15 belge eylemleri, 16 atil miktar, 17 fazla miktar
Private Sub AN_TR_EKLE(ByVal d As Object, ByVal kaynak As String, ByVal hedef As String, ByVal sis As String, ByVal mal As String, _
    ByVal tanim As String, ByVal miktar As Double, ByVal birim As String, ByVal kazanc As Double, ByVal gerekce As String, ByVal talep As Boolean, _
    ByVal fazla As Boolean, ByVal alan As String, ByVal eylem As String)
    Dim k As String, o As Variant
    If miktar <= 0.0005 Or Len(kaynak) = 0 Or Len(hedef) = 0 Then Exit Sub
    k = kaynak & "|" & hedef & "|" & sis & "|" & mal
    If d.Exists(k) Then
        o = d(k)
        o(5) = o(5) + miktar: o(7) = o(7) + kazanc: o(12) = o(12) + 1
        If o(12) <= 3 Then o(9) = o(9) & ", " & gerekce Else If o(12) = 4 Then o(9) = o(9) & " ..."
        If talep Then o(11) = True
        If fazla Then o(13) = True
        If Len(alan) > 0 And InStr(1, CStr(o(14)), alan, vbBinaryCompare) = 0 Then o(14) = o(14) & IIf(Len(o(14)) > 0, vbLf, "") & alan
        If Len(eylem) > 0 Then o(15) = o(15) & IIf(Len(o(15)) > 0, " ", "") & eylem
    Else
        o = Array(kaynak, hedef, sis, mal, tanim, miktar, birim, kazanc, vbNullString, gerekce, vbNullString, talep, 1, fazla, alan, eylem, 0#, 0#)
    End If
    If fazla Then o(17) = o(17) + miktar Else o(16) = o(16) + miktar
    d(k) = o
End Sub

' Il adi + Turkce ek: "de" bulunma (Artvin'de, Trabzon'da), "den" ayrilma, "e" yonelme (Rize'ye, Giresun'a), "in" tamlayan.
Private Function AN_IL_EK(ByVal il As String, ByVal ek As String) As String
    Dim a As String, k As Long
    Select Case UCase$(Trim$(il))
        Case "TRABZON", "GIRESUN": k = 1
        Case "RIZE", "GUMUSHANE": k = 2
        Case Else: k = 3
    End Select
    a = Y_IL_ADI(il) & "'"
    Select Case ek
        Case "de": AN_IL_EK = a & IIf(k = 1, "da", "de")
        Case "den": AN_IL_EK = a & IIf(k = 1, "dan", "den")
        Case "e": AN_IL_EK = a & Choose(k, "a", "ye", "e")
        Case "in": AN_IL_EK = a & Choose(k, "un", "nin", "in")
        Case Else: AN_IL_EK = Y_IL_ADI(il)
    End Select
End Function

' Miktar + birim metni (3 basamak).
Private Function AN_MB(ByVal x As Double, ByVal b As String) As String
    AN_MB = ADM_ADET(Round(x, 3)) & " " & b
End Function

Private Function AN_TL(ByVal x As Double) As String
    AN_TL = AKSORA_SAYI_METNI(Round(x, 2), "#,##0.00") & " TL"
End Function

' SATINALMA kaynagi: alan ilin acik belgesi (ayrintili) ve belge icin yapilacak.
Private Sub AN_SA_METIN(ByVal x As Variant, ByVal hedef As String, ByVal belge As String, ByVal q As Double, ByRef alan As String, _
    ByRef eylem As String)
    Dim b As String, kal As Double, talep As Boolean
    b = CStr(x(12)): talep = (x(0) = "T")
    alan = AN_IL_EK(hedef, "de") & " açýk " & IIf(talep, "talep ", "sipariþ ") & CStr(x(5)) & IIf(Len(CStr(x(6))) > 0, " kalem " & CStr(x(6)), "")
    If Len(Trim$(CStr(x(7)))) > 0 Or Len(Trim$(CStr(x(8)))) > 0 Then
        alan = alan & " (" & Trim$(CStr(x(7))) & IIf(Len(Trim$(CStr(x(8)))) > 0, IIf(Len(Trim$(CStr(x(7)))) > 0, ", ", "") & _
            IIf(talep, "talep eden: ", "satýcý: ") & Trim$(CStr(x(8))), "") & ")"
    End If
    alan = alan & ": " & AN_MB(x(11), b) & IIf(talep, " satýn alýnmak üzere bekliyor.", " henüz teslim alýnmadý (teslim edilecek miktar).")
    alan = alan & " " & AN_IL_EK(hedef, "in") & " D/K depolarýndaki stoðu: " & AN_MB(x(13), b) & "."
    alan = alan & " Bu belgeden " & AN_MB(x(17), b) & " atýl stoktan karþýlanýyor"
    kal = x(11) - x(17)
    If kal > 0.0005 Then alan = alan & "; kalan " & AN_MB(kal, b) & " için satýn alma sürer." Else alan = alan & "; belge için satýn alma gerekmez."
    If kal > 0.0005 Then
        eylem = belge & ": " & IIf(talep, "talep", "sipariþ") & " miktarýný " & AN_MB(x(11), b) & " yerine " & AN_MB(kal, b) & " yap."
    Else
        eylem = belge & ": " & IIf(talep, "talebi iptal et", "sipariþin teslim edilecek kýsmýný (" & AN_MB(x(11), b) & ") iptal et") & _
            " (tamamý atýl stoktan karþýlanýyor)."
    End If
End Sub

' KRITIK STOK kaynagi: alan ilin stok, tuketim, acik belge ve 3 aylik ihtiyac hesabi.
Private Function AN_KS_METIN(ByVal x As Variant) As String
    Dim b As String, t As String, ih As Double, il As String
    b = CStr(x(6)): il = CStr(x(0))
    If x(7) + x(8) <= 0.0005 Then
        t = AN_IL_EK(il, "de") & " bu malzemeden stok yok (D/K ve yüklenici depolarý 0)."
    Else
        t = AN_IL_EK(il, "in") & " stoðu: D/K depolarý " & AN_MB(x(7), b) & IIf(x(8) > 0.0005, " + yüklenici depolarý " & AN_MB(x(8), b) & _
            " = " & AN_MB(x(7) + x(8), b), "") & "."
    End If
    t = t & " Son 6 ayda " & AN_MB(x(20), b) & " kullanýldý (ayda ortalama " & ADM_ADET(Round(x(9), 2)) & " " & b & ")"
    If IsNumeric(x(21)) Then If x(21) > 0 Then t = t & ", son kullaným " & Format$(CDate(x(21)), "dd.mm.yyyy")
    t = t & ". Stok " & IIf(x(7) + x(8) <= 0.0005, "hiç yok", AN_SURE_METNI(x(10)) & " yeter") & " " & ChrW(8594) & " durum " & CStr(x(19)) & _
        " (hedef: en az 3 aylýk stok)."
    t = t & " Açýk talep " & AN_MB(x(11), b) & ", açýk sipariþ " & AN_MB(x(12), b) & "."
    ih = 3 * x(9) - (x(7) + x(8) + x(11) + x(12))
    If ih > 0.0005 Then ih = KS_YUKARI(ih, b)
    t = t & " 3 aylýk ihtiyaç " & AN_MB(3 * x(9), b) & "; stok ve açýk belgeler düþülünce eksik " & AN_MB(ih, b) & "."
    t = t & " Eksiðe önerilen nakiller: " & CStr(x(17)) & " (toplam " & AN_MB(x(18), b) & ")"
    If x(14) > 0.0005 Then
        t = t & "; nakillerden sonra kalan " & AN_MB(x(14), b) & " için satýn alma gerekir."
    Else
        t = t & "; eksik tamamen nakille kapanýr, satýn alma gerekmez."
    End If
    AN_KS_METIN = t
End Function

' Gonderen ilin durumu: stok, atil (yasi) / fazla hesabi, tuketimi ve bu listedeki butun cikislardan sonra kalan.
Private Function AN_GONDEREN_METIN(ByVal o As Variant, ByVal tum As Object, ByVal kayA As Object, ByVal atl As Object, ByVal gon As Object) As String
    Dim il As String, k As String, b As String, serbest As Double, yuk As Double, bd As Double, sarf6 As Double, aylik As Double
    Dim t As String, a As Variant, atilQ As Double, fz As Double, kal As Double, g As Variant
    il = CStr(o(0)): b = CStr(o(6))
    k = AKSORA_IL_TESIS(il, CStr(o(2))) & "|" & CStr(o(3))
    bd = -1
    SA_STOK tum, il, k, serbest, yuk, bd
    If kayA.Exists(k) Then sarf6 = application.Max(0, CDbl(kayA(k)(3)))
    aylik = sarf6 / 6
    If atl.Exists(k) Then a = atl(k): atilQ = a(0)
    t = AN_IL_EK(il, "in") & " stoðu: D/K depolarý " & AN_MB(serbest, b) & IIf(yuk > 0.0005, " (+ yüklenici depolarý " & AN_MB(yuk, b) & ")", "") & "."
    If atilQ > 0.0005 Then
        t = t & " Bunun " & AN_MB(atilQ, b) & " kadarý ATIL: 24 aydan eski giriþlerden kalan stok"
        If Len(CStr(a(1))) > 0 Then
            If IsDate(CStr(a(1))) Then
                t = t & " (en yeni atýl giriþ " & CStr(a(1)) & IIf(Len(CStr(a(2))) > 0, ", " & CStr(a(2)), "") & ")"
            Else
                t = t & " (giriþ " & CStr(a(1)) & ")"
            End If
        End If
        t = t & "."
    End If
    If sarf6 > 0.0005 Then
        t = t & " Son 6 ayda " & AN_MB(sarf6, b) & " kullanýldý (ayda ortalama " & ADM_ADET(Round(aylik, 2)) & " " & b & ")."
    Else
        t = t & " Son 6 ayda hiç kullanýlmadý."
    End If
    If o(0) = o(1) Then
        t = t & " Ayný ilin açýk talebi / sipariþi var: yeni satýn alma yerine önce depodaki atýl stok kullanýlýr."
    Else
        If o(16) > 0.0005 Then
            t = t & " Atýl stoktan gönderim: " & AN_MB(o(16), b) & IIf(aylik > 0.0005, "; " & AN_IL_EK(il, "in") & " kendi 3 aylýk ihtiyacý (" & _
                AN_MB(3 * aylik, b) & ") depoda kalýr", "") & "."
        End If
        If o(17) > 0.0005 Then
            fz = serbest - atilQ - 12 * aylik
            t = t & " Fazla stoktan gönderim: " & AN_MB(o(17), b) & ". Fazla stok = D/K stoðu " & AN_MB(serbest, b) & IIf(atilQ > 0.0005, " - atýl " & _
                AN_MB(atilQ, b), "") & " - 12 aylýk kendi ihtiyacý " & AN_MB(12 * aylik, b) & " = " & AN_MB(application.Max(0, fz), b) & _
                "; " & AN_IL_EK(il, "in") & " bu malzeme için açýk talebi / sipariþi yok."
        End If
    End If
    If gon.Exists(k) Then
        g = gon(k)
        kal = serbest - g(0)
        t = t & " Bu listede " & AN_IL_EK(il, "den") & " toplam çýkýþ " & AN_MB(g(0), b) & " (" & CStr(g(1)) & "); hepsi yapýlýnca D/K depolarýnda " & _
            AN_MB(application.Max(0, kal), b) & " kalýr"
        If aylik > 0.0005 Then
            t = t & " (" & IIf(kal > 0.0005, AN_SURE_METNI(kal / aylik), "stok yok") & " yeter)."
        Else
            t = t & "."
        End If
    End If
    AN_GONDEREN_METIN = t
End Function

' Kazanc hesabi: miktar x stok birim degeri (alan ilin stok degeri / stok miktari; alan ilde stok yoksa stoku olan ilk ilden).
Private Function AN_KAZANC_METIN(ByVal o As Variant, ByVal tum As Object) As String
    Dim k As String, s As Double, y As Double, bd As Double, u As Double, b As String
    b = CStr(o(6))
    If o(5) > 0.0005 Then u = o(7) / o(5)
    k = AKSORA_IL_TESIS(CStr(o(1)), CStr(o(2))) & "|" & CStr(o(3))
    SA_STOK tum, CStr(o(1)), k, s, y, bd
    AN_KAZANC_METIN = "Kazanç = " & AN_MB(o(5), b) & " x " & AN_TL(u) & " = " & AN_TL(o(7)) & ". Birim deðer: " & _
        IIf(bd > 0, AN_IL_EK(CStr(o(1)), "in") & " AKSORA stok birim deðeri (stok deðeri / stok miktarý).", _
        AN_IL_EK(CStr(o(1)), "de") & " stok olmadýðý için malzemenin stokta olduðu ilk ilin birim deðeri.") & _
        " Bu miktar " & IIf(o(0) = o(1), "satýn alýnmaz (açýk belge azaltýlýr).", "satýn alýnmaz; " & AN_IL_EK(CStr(o(0)), "in") & _
        " stoðu kullanýlýr.")
End Function

' Kazanca gore buyukten kucuge (sayisal; esitlikte giris sirasi korunmaz).
Private Sub AN_SIRALA_AZALAN(ByRef v() As Double, ByRef idx() As Long, ByVal ilk As Long, ByVal son As Long)
    Dim i As Long, j As Long, p As Double, tv As Double, tl As Long
    i = ilk: j = son: p = v((ilk + son) \ 2)
    Do While i <= j
        Do While v(i) > p: i = i + 1: Loop
        Do While v(j) < p: j = j - 1: Loop
        If i <= j Then
            tv = v(i): v(i) = v(j): v(j) = tv
            tl = idx(i): idx(i) = idx(j): idx(j) = tl
            i = i + 1: j = j - 1
        End If
    Loop
    If ilk < j Then AN_SIRALA_AZALAN v, idx, ilk, j
    If i < son Then AN_SIRALA_AZALAN v, idx, i, son
End Sub

Public Function AKSORA_TRANSFER_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> TR_SAYFA Then Exit Function
    AKSORA_TRANSFER_SAYFA = (CStr(sh.Range("BX1").Value2) = TR_ETIKET)
End Function

Public Sub AKSORA_TRANSFER_AC()
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  TRANSFER LÝSTESÝ", "Transfer listesi hazýrlanýyor...")
    On Error GoTo son
    TR_GOSTER vbNullString
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Transfer listesi açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Public Sub AKSORA_TRANSFER_IL_SEC()
    Dim ac As Boolean, no As Long, metin As String, il As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    On Error Resume Next
    il = ThisWorkbook.Worksheets(TR_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(il) = 0 Then il = "TUM"
    ac = AKSORA_BEKLE_AC("AKSORA  |  TRANSFER LÝSTESÝ", "Transfer listesi hazýrlanýyor...")
    On Error GoTo son
    TR_GOSTER il
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Transfer listesi açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Sub TR_GOSTER(ByVal il As String)
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String
    ev = application.EnableEvents: hesap = application.Calculation
    AN_ONB_AC
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    Set ws = AN_SAYFA_KUR(TR_SAYFA, TR_ETIKET, SA_SAYFA)
    If Len(il) = 0 Then il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = "TUM"
    TR_CIZ ws, il
    ws.Visible = xlSheetVisible
    mYonlendirme = True
    ws.Select Replace:=True
    mYonlendirme = False
    AKSORA_YATIRIM_GORUNUM ws
Cikis:
    On Error Resume Next
    AN_ONB_KAPAT
    mYonlendirme = False
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "TR_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

' Analiz sayfasi kurulumu (rapor sablonu M_CDP_RAPOR kopyasi); sonrakiAd sayfasindan sonra konur.
Private Function AN_SAYFA_KUR(ByVal ad As String, ByVal etiket As String, ByVal sonrakiAd As String) As Worksheet
    Dim ws As Worksheet, kaynak As Worksheet, gor As XlSheetVisibility, onceki As Object, sh As Object, da As Boolean
    Set ws = ADM_WS(ad)
    If Not ws Is Nothing Then
        If CStr(ws.Range("BX1").Value2) <> etiket Then Err.Raise vbObjectError + 2390, , "Ayný isimde baþka bir sayfa var: " & ad
        Set AN_SAYFA_KUR = ws
        Exit Function
    End If
    Set kaynak = ADM_WS("M_CDP_RAPOR")
    If kaynak Is Nothing Then Err.Raise vbObjectError + 2391, , "Sayfa þablonu (M_CDP_RAPOR) bulunamadý."
    da = application.DisplayAlerts: application.DisplayAlerts = False
    gor = kaynak.Visible
    kaynak.Visible = xlSheetVisible
    Set onceki = CreateObject("Scripting.Dictionary"): onceki.CompareMode = vbTextCompare
    For Each sh In ThisWorkbook.Sheets
        onceki(sh.Name) = True
    Next sh
    kaynak.Copy After:=kaynak
    For Each sh In ThisWorkbook.Sheets
        If Not onceki.Exists(sh.Name) Then Set ws = sh: Exit For
    Next sh
    kaynak.Visible = gor
    application.DisplayAlerts = da
    If ws Is Nothing Then Err.Raise vbObjectError + 2392, , "Kopya sayfa bulunamadý."
    ws.Name = ad
    ws.Unprotect ""
    ws.Range("BX1:BX40").ClearContents
    ws.Range("BX1").Value2 = etiket
    On Error Resume Next
    If Not ADM_WS(sonrakiAd) Is Nothing Then ws.Move After:=ThisWorkbook.Worksheets(sonrakiAd) Else ws.Move After:=ThisWorkbook.Worksheets(ATIL_SAYFA)
    On Error GoTo 0
    Set AN_SAYFA_KUR = ws
End Function

Private Sub TR_CIZ(ByVal ws As Worksheet, ByVal ilSec As String)
    Dim liste As Collection, saTarih As Date, okuma As Variant, x As Variant, w As Double, s As Shape, y As Double, kw As Double, bw As Double
    Dim i As Long, r As Long, a1 As Long, n As Long, il As Variant, sw As Double, sonuc() As Variant, top As Double, nT As Long, nK As Long
    Dim enIyi As String, sec As Boolean, topA As Double
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("ANA_PANELE_DON")
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | TRANSFER LÝSTESÝ  |  " & IIf(ilSec = "TUM", "Tüm Ýller", Y_IL_ADI(ilSec))
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    sw = application.Max(160, w - 1190)
    Y_KOLONLAR ws, Array(105, 105, 110, 330, 100, 65, 145, 230, sw)
    ws.Range("BX20").Value2 = ilSec
    Set liste = AN_TRANSFERLER(saTarih, okuma)
    For Each x In liste
        If ilSec = "TUM" Or x(0) = ilSec Or x(1) = ilSec Then
            n = n + 1: top = top + x(7)
            If x(5) > 0 Then topA = topA + x(7) * x(15) / x(5)
            If x(10) = "TRANSFER" Then nT = nT + 1 Else nK = nK + 1
            If Len(enIyi) = 0 Then enIyi = Left$(CStr(x(4)), 28) & "  •  " & AKSORA_SAYI_METNI(x(7), "#,##0") & " TL"
        End If
    Next x
    If Len(enIyi) = 0 Then enIyi = "-"
    ws.Range("BZ21").Value2 = Round(top, 2): ws.Range("BZ21").NumberFormat = "#,##0.00 ""TL"""
    ws.Range("BZ22").Value2 = Round(topA, 2): ws.Range("BZ23").Value2 = Round(top - topA, 2)
    ws.Range("BZ22:BZ23").NumberFormat = "#,##0.00 ""TL"""
    ws.Range("BZ24").Value2 = enIyi
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 30: ws.Rows(9).RowHeight = 18
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "TOPLAM KAZANÇ (SATIN ALINMAYAN)", "$BZ$21", RGB(39, 160, 94)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "ATIL STOKTAN (nakil + kendi deposu)", "$BZ$22", RGB(220, 38, 38)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "FAZLA STOKTAN (atýl deðil)", "$BZ$23", RGB(35, 119, 204)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "EN ÇOK KAZANDIRAN", "$BZ$24", RGB(12, 45, 79)
    Set s = Y_SEKIL(ws, "Y_KPI_DEGER_4")
    If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 13
    y = ws.Rows(8).top + 1
    bw = application.Min(118, (w - 150 - 7 * 6) / 6)
    i = 0
    For Each il In Array("TUM", "ARTVIN", "TRABZON", "GUMUSHANE", "GIRESUN", "RIZE")
        Set s = Y_DUGME(ws, "TR_IL_" & i, IIf(CStr(il) = "TUM", "TÜM ÝLLER", ATIL_IL_BUYUK(CStr(il))), i * (bw + 6), y, bw, 28, _
            IIf(CStr(il) = ilSec, RGB(0, 125, 110), RGB(148, 163, 184)), "AKSORA_TRANSFER_IL_SEC")
        s.AlternativeText = CStr(il)
        i = i + 1
    Next il
    Y_DUGME ws, "TR_EXCEL", "EXCEL'E AKTAR", w - 150, y, 150, 28, RGB(33, 115, 70), "AKSORA_TRANSFER_EXCEL"
    ws.Range("A9").Value2 = "Ýl seçilince o ilin GÖNDERECEÐÝ ve ALACAÐI malzemeler  •  Kazanç = miktar x AKSORA stok birim deðeri (satýn alýnmayan tutar)  •  " & _
        "Kaynak: açýk talep / sipariþ (SAP " & IIf(saTarih > 0, Format$(saTarih, "dd.mm.yyyy"), "okunmadý") & ") ve stoðu 3 aydan az yeten malzemeler"
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = True: .Color = RGB(100, 116, 139): .bold = False
    End With
    If IsArray(okuma) Then AN_YAS_YAZ ws, AN_EN_ESKI(CDbl(okuma(0)), CDbl(okuma(1))), "ATIL STOK (MB51)"
    If saTarih > 0 Then AN_YAS_YAZ ws, CDbl(saTarih), "SATINALMA (ME5A / ME2N)"
    r = 11
    Y_BOLUM ws, r, "YAPILACAKLAR  •  " & n & " kalem  •  " & AKSORA_SAYI_METNI(Round(top, 2), "#,##0.00") & " TL kazanç  (atýl stoktan " & _
        AKSORA_SAYI_METNI(Round(topA, 2), "#,##0.00") & " TL, fazla stoktan " & AKSORA_SAYI_METNI(Round(top - topA, 2), "#,##0.00") & " TL)", _
        "En çok kazandýran üstte. Fazla stok atýl deðildir: 12 aylýk ihtiyacýn üstündeki yeni stok.", 9
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 9)), Array("Nereden", "Nereye", "Malzeme", "Kýsa metin", "Miktar", "Birim", _
        "Kazanç", "Ne yapýlacak", "Gerekçe")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If n > 0 Then
        ReDim sonuc(1 To n, 1 To 9)
        i = 0
        For Each x In liste
            If ilSec = "TUM" Or x(0) = ilSec Or x(1) = ilSec Then
                i = i + 1
                sonuc(i, 1) = Y_IL_ADI(CStr(x(0))) & " " & x(2): sonuc(i, 2) = Y_IL_ADI(CStr(x(1))) & " " & x(2): sonuc(i, 3) = x(3): sonuc(i, 4) = x(4)
                sonuc(i, 5) = x(5): sonuc(i, 6) = x(6): sonuc(i, 7) = x(7): sonuc(i, 8) = x(8): sonuc(i, 9) = x(9)
            End If
        Next x
        ws.Range(ws.Cells(a1, 3), ws.Cells(a1 + n - 1, 4)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 6), ws.Cells(a1 + n - 1, 6)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 8), ws.Cells(a1 + n - 1, 9)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(a1 + n - 1, 9)).Value2 = sonuc
        r = a1 + n - 1
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 9))
        ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 22
        ws.Range(ws.Cells(a1, 1), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 1), ws.Cells(r, 2)).Font.bold = True
        ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).IndentLevel = 1
        ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).HorizontalAlignment = xlCenter
        AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5))
        ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).Font.bold = True
        ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).Font.Size = 11
        ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).NumberFormat = "#,##0.00 ""TL"""
        ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).Font.bold = True
        ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).Font.Color = RGB(21, 128, 61)
        ws.Range(ws.Cells(a1, 8), ws.Cells(r, 9)).ShrinkToFit = True
        ws.Range(ws.Cells(a1, 8), ws.Cells(r, 8)).Font.bold = True
        For i = 1 To n
            If sonuc(i, 1) = sonuc(i, 2) Then
                ws.Cells(a1 + i - 1, 8).Font.Color = RGB(185, 28, 28)
            Else
                ws.Cells(a1 + i - 1, 8).Font.Color = RGB(30, 64, 175)
            End If
        Next i
        ws.Range(ws.Cells(a1 - 1, 1), ws.Cells(r, 9)).AutoFilter
    Else
        r = a1
        ws.Cells(r, 4).Value2 = "Önerilecek transfer yok (SATINALMA KONTROL ve ATIL STOK okumalarýný güncel tutun)."
        ws.Cells(r, 4).Font.Italic = True: ws.Cells(r, 4).Font.Color = RGB(100, 116, 139)
    End If
    r = r + 2
    ws.Cells(r, 1).Value2 = "Mavi: iller arasý stok nakli.  Kýrmýzý: ayný ilde atýl stok var, talep / sipariþ gereksiz.  Atýl stok: 24 aydýr giriþi olmayan stok.  " & _
        "Fazla stok: gönderen ilin 12 aylýk ihtiyacýný aþan kýsmý (gönderen il sýkýntýya düþmez).  Ayný stok iki kez önerilmez."
    ws.Cells(r, 1).Font.Size = 9: ws.Cells(r, 1).Font.Color = RGB(71, 85, 105)
    Y_FILIGRAN ws
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Sub

' Excel: gonderen il bazinda sayfalar (her il kendi sayfasini uygular) + tum liste.
Public Sub AKSORA_TRANSFER_EXCEL()
    Dim liste As Collection, saTarih As Date, okuma As Variant, wb As Workbook, c As Worksheet, ac As Boolean, ev As Boolean
    Dim veri() As Variant, x As Variant, n As Long, i As Long, j As Long, il As Variant, sonuc As String, no As Long, metin As String
    Dim sayfalar As Collection, top As Double, ust As String, topA As Double
    AKSORA_DONUS_KAYDET True
    ac = AKSORA_BEKLE_AC("AKSORA  |  TRANSFER LÝSTESÝ", "Transfer listesi hazýrlanýyor...", 0.1)
    ev = application.EnableEvents
    AN_ONB_AC
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    Set liste = AN_TRANSFERLER(saTarih, okuma, True)
    If liste.Count = 0 Then
        AN_ONB_KAPAT
        application.EnableEvents = ev: application.ScreenUpdating = True
        If ac Then AKSORA_BEKLE_KAPAT
        MsgBox "Önerilecek transfer yok.", vbInformation, "AKSORA"
        Exit Sub
    End If
    Set sayfalar = New Collection
    sayfalar.Add "TUM"
    For Each il In ADM_ILLER()
        For Each x In liste
            If x(0) = CStr(il) Then sayfalar.Add CStr(il): Exit For
        Next x
    Next il
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    For i = 2 To sayfalar.Count: wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count): Next i
    For i = 1 To sayfalar.Count
        il = sayfalar(i)
        n = 0: top = 0: topA = 0
        For Each x In liste
            If il = "TUM" Or x(0) = il Then
                n = n + 1: top = top + x(7)
                If x(5) > 0 Then topA = topA + x(7) * x(15) / x(5)
            End If
        Next x
        ReDim veri(1 To n, 1 To 12)
        j = 0
        For Each x In liste
            If il = "TUM" Or x(0) = il Then
                j = j + 1
                veri(j, 1) = Y_IL_ADI(CStr(x(0))): veri(j, 2) = Y_IL_ADI(CStr(x(1))): veri(j, 3) = x(2): veri(j, 4) = x(3)
                veri(j, 5) = x(4): veri(j, 6) = x(5): veri(j, 7) = x(6): veri(j, 8) = x(7): veri(j, 9) = x(11)
                veri(j, 10) = x(12): veri(j, 11) = x(13): veri(j, 12) = x(14)
            End If
        Next x
        Set c = wb.Worksheets(i)
        If il = "TUM" Then
            ust = "TRANSFER LÝSTESÝ  |  Tüm iller  |  " & AKSORA_SAYI_METNI(Round(top, 2), "#,##0.00") & " TL kazanç"
        Else
            ust = "TRANSFER LÝSTESÝ  |  " & Y_IL_ADI(CStr(il)) & " gönderecek  |  " & AKSORA_SAYI_METNI(Round(top, 2), "#,##0.00") & " TL kazanç"
        End If
        ust = ust & "  (atýl stoktan " & AKSORA_SAYI_METNI(Round(topA, 2), "#,##0.00") & " TL  •  fazla stoktan " & _
            AKSORA_SAYI_METNI(Round(top - topA, 2), "#,##0.00") & " TL)"
        AKSORA_EXCEL_SAYFA c, Array("Nereden", "Nereye", "Sistem", "Malzeme", "Kýsa metin", "Miktar", "Birim", "Kazanç (TL)", _
            "Ne yapýlacak", "Gerekçe: gönderen il (neden verebilir)", "Gerekçe: alan il (neden ihtiyacý var)", "Kazanç hesabý"), veri, n, _
            Array(11, 11, 7, 12, 30, 10, 6, 15, 40, 62, 62, 40), _
            Array("@", "@", "@", "0", "@", "General", "@", "#,##0.00 ""TL""", "@", "@", "@", "@"), _
            Array(xlCenter, xlCenter, xlCenter, xlCenter, xlLeft, xlRight, xlCenter, xlRight, xlLeft, xlLeft, xlLeft, xlLeft), ust, _
            "Kazanç = miktar x AKSORA stok birim deðeri  |  Ayný atýl stok iki kez önerilmez  |  Gönderen il kendi belgesini ve 3 aylýk ihtiyacýný korur", _
            IIf(il = "TUM", "Tüm Liste", Y_IL_ADI(CStr(il)) & " Gönderecek"), Empty
        AKSORA_V13_MIKTAR_BICIMI c.Range(c.Cells(5, 6), c.Cells(n + 4, 6))
        c.Range(c.Cells(5, 8), c.Cells(n + 4, 8)).Font.bold = True
        c.Range(c.Cells(5, 8), c.Cells(n + 4, 8)).Font.Color = RGB(21, 128, 61)
        With c.Range(c.Cells(5, 9), c.Cells(n + 4, 12))
            .WrapText = True: .VerticalAlignment = xlTop
        End With
        c.Range(c.Cells(5, 1), c.Cells(n + 4, 8)).VerticalAlignment = xlTop
        c.Range(c.Cells(5, 1), c.Cells(n + 4, 12)).Rows.AutoFit
    Next i
    TR_KURAL_SAYFA wb
    wb.Worksheets(1).Activate
    sonuc = AKSORA_EXCEL_BITIR(wb, AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("Transfer Listesi - " & Format$(Date, "dd.mm.yyyy")) & ".xlsx", False)
    AN_ONB_KAPAT
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(sonuc) > 0 Then application.StatusBar = "Masaüstüne kaydedildi: " & sonuc
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    AN_ONB_KAPAT
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ThisWorkbook.Activate
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "Transfer listesi Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

' Excel'e son sayfa: transfer listesinin hesap kurallari (organizasyonda listeyi okuyan herkes icin).
Private Sub TR_KURAL_SAYFA(ByVal wb As Workbook)
    Dim c As Worksheet, t As Variant, i As Long
    Set c = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    On Error Resume Next
    c.Name = "Hesap Kurallarý"
    On Error GoTo 0
    t = Array("TRANSFER LÝSTESÝ  |  Hesap kurallarý  |  AKSORA ile hazýrlanmýþtýr", "", _
        "1. Kaynaklar: stok sayfalarý (D/K depolarý + yüklenici depolarý), ATIL STOK SAP okumasý (MB51: giriþler, son 6 ay kullaným), SATINALMA KONTROLÜ (açýk talep / sipariþ).", _
        "2. ATIL stok: eldeki stok en yeni giriþten baþlayarak giriþlere daðýtýlýr; 24 aydan eski giriþten kalan kýsým atýldýr (HURDA ve ÇIKMA/BEDELSÝZ partiler hariç).", _
        "3. Açýk talep / sipariþ: her il önce KENDÝ atýl stoðunu kullanýr (talepler önce, sonra sipariþler); kalan belge için baþka illerin atýl stoðuna bakýlýr.", _
        "4. Baþka ile atýl gönderen il, D/K depolarýnda kendi 3 aylýk ihtiyacýný (son 6 ay ortalamasý x 3) tutar; nakil sonrasý kendisi kritik duruma düþmez.", _
        "5. Kritik stok: stoðu 3 aydan az yeten ve açýk belgelerle de 3 aya ulaþmayan il (KRÝTÝK: 1 aydan az, AZALIYOR: 1-3 ay). Eksik = 3 aylýk ihtiyaç - stok - açýk talep - açýk sipariþ.", _
        "6. Eksik önce diðer illerin kalan atýl stoðundan, yetmezse FAZLA stoktan karþýlanýr. Fazla stok = D/K stoðu - atýl kýsmý - 12 aylýk kendi ihtiyacý; açýk talebi / sipariþi olan il fazla saymaz.", _
        "7. Düzensiz kullaným (son 6 ayýn 3'ünden azýnda kullaným) kritik sayýlmaz. Adetli malzemede miktarlar tam sayýdýr.", _
        "8. Ayný atýl / fazla stok iki kez önerilmez (paylaþtýrmalý). Ayný rota ve malzeme tek satýrdýr; belgeler 'Ne yapýlacak' sütununda tek tek yazýlýr.", _
        "9. Kazanç = miktar x alan ilin AKSORA stok birim deðeri (stok deðeri / stok miktarý); alan ilde stok yoksa stoðu olan ilk ilin birim deðeri. Satýn alýnmayan tutardýr.", _
        "10. Liste en çok kazandýrandan baþlar. Her il sayfasý o ilin GÖNDERECEÐÝ (ve kendi deposundan kullanacaðý) kalemleri gösterir.", _
        "11. Baþlýktaki kazanç ikiye ayrýlýr: ATIL stoktan (24 aydan eski stoðun kullanýlmasý) ve FAZLA stoktan (atýl olmayan, 12 aylýk ihtiyacýn üstündeki stok). Atýl stok azaltma hedefi için 'atýl stoktan' tutarýna bakýlýr.")
    ' Kurallar 5. satirdan (Excel kitabi ilk 4 satiri baslik olarak sabitler).
    c.Cells(1, 1).Value2 = t(0)
    For i = 2 To UBound(t)
        c.Cells(i + 3, 1).Value2 = t(i)
    Next i
    c.Cells.Font.Name = "Aptos": c.Cells.Font.Size = 10
    c.Range("A1").Font.bold = True: c.Range("A1").Font.Size = 12
    c.Columns(1).ColumnWidth = 160
    c.Range("A5:A" & UBound(t) + 3).WrapText = True
End Sub

'---------- Yonetim Merkezi: analiz uyarilari ve kritik stok ozeti ----------
' Skor hesabindan once cagrilir (ADM_KUR). Veri yasi, fazla teslim, kritik stok ve bekleyen transfer kazanci.
Public Sub ADM_ANALIZ_UYARI(ByVal uy As Collection, ByVal secIl As String)
    Dim nIp As Long, tip As Double, nStokYok As Long, enAcil As String
    Dim ws As Worksheet, t0 As Double, t1 As Double, g As Long, saTarih As Date, sBilgi As String, kayit As Collection, x As Variant
    Dim nF As Long, tF As Double, an As Collection, okuma As Variant, nK As Long, tK As Double, liste As Collection, tt As Double, nT As Long
    Dim ilAd As String
    Set mAdmIsler = New Collection
    On Error GoTo son
    ilAd = IIf(Len(secIl) = 0, "Tüm iller", Y_IL_ADI(secIl))
    Set ws = ADM_WS(ATIL_KAYIT)
    If Not ws Is Nothing Then
        t0 = AN_EN_ESKI(ATIL_HUCRE_SAYI(ws.Range("D1").Value2), ATIL_HUCRE_SAYI(ws.Range("E1").Value2))
        If t0 > 0 Then
            g = Int(CDbl(Now)) - Int(t0)
            If g >= AN_ESKI_GUN Then
                ADM_UYAR uy, 2, "Malzeme • ATIL STOK SAP okumasý (MB51) " & g & " gün önce; atýl stok, transfer ve kritik stok eski veriyle hesaplanýyor.", "Malzeme | Analiz", "Analiz verisi"
                mAdmIsler.Add Array(60, "ATIL STOK'ta SAP'den oku (MB51): veri " & g & " gün eski, öneriler güncel deðil", 0#, "Malzeme > ATIL STOK")
            End If
        End If
    End If
    Set kayit = SA_KAYIT_OKU(saTarih, sBilgi)
    If kayit.Count > 0 Then
        g = Int(CDbl(Now)) - Int(CDbl(saTarih))
        If g >= AN_ESKI_GUN Then ADM_UYAR uy, 3, "Malzeme • SATINALMA KONTROL (ME5A / ME2N) " & g & " gün önce okundu.", "Malzeme | Analiz", "Analiz verisi"
        For Each x In SA_ANALIZ(kayit)
            If Len(secIl) = 0 Or ATIL_TESIS_IL(CStr(x(3))) = secIl Then
                If x(22) = "FAZLA TESLÝM ALINMIÞ" Then nF = nF + 1: tF = tF + Abs(x(20))
                If x(17) > 0.0005 Then nIp = nIp + 1: tip = tip + x(19)
            End If
        Next x
        If nIp > 0 Then mAdmIsler.Add Array(30, nIp & " açýk talep / sipariþi iptal et ya da azalt: ayný malzeme atýl stokta var", tip, "Malzeme > SATIN ALMA (tablo 2)")
        If nF > 0 Then mAdmIsler.Add Array(40, nF & " fazla teslim alýnmýþ sipariþ kalemi için iade / fatura kontrolü yap", tF, "Malzeme > SATIN ALMA (tablo 3)")
        If nF > 0 Then ADM_UYAR uy, 2, "Satýnalma • " & ilAd & ": " & nF & " sipariþ kalemi sipariþten FAZLA teslim alýnmýþ; iade / fatura kontrolü yapýlmalý.", "Malzeme | Satýnalma", "Fazla teslim"
    End If
    Set an = KS_ANALIZ(okuma, saTarih)
    For Each x In an
        If (Len(secIl) = 0 Or x(0) = secIl) Then
            If x(19) = "KRÝTÝK" Then nK = nK + 1
            If x(14) > 0.0005 Then tK = tK + x(16)
            If x(19) = "KRÝTÝK" And x(7) + x(8) <= 0.0005 And x(14) > 0.0005 Then
                nStokYok = nStokYok + 1
                If Len(enAcil) = 0 Then enAcil = CStr(x(5)) & " (" & x(1) & ")"
            End If
        End If
    Next x
    If nK > 0 Then mAdmIsler.Add Array(10, "Satýn almayý baþlat: " & nK & " malzemenin stoðu 1 aydan az yetiyor" & IIf(nStokYok > 0, ", " & nStokYok & " tanesinin stoðu yok (ör. " & enAcil & ")", ""), tK, "Malzeme > SATIN ALMA (tablo 1)")
    If nK > 0 Then ADM_UYAR uy, IIf(nK >= 50, 1, 2), "Kritik stok • " & ilAd & ": " & nK & " malzemenin stoðu 1 aydan az yetiyor; satýn alýnmasý gereken " & ADM_TL(tK) & ".", "Malzeme | Kritik stok", "Kritik stok"
    Set liste = AN_TRANSFERLER(saTarih, okuma)
    For Each x In liste
        If Len(secIl) = 0 Or x(0) = secIl Or x(1) = secIl Then nT = nT + 1: tt = tt + x(7)
    Next x
    If nT > 0 Then mAdmIsler.Add Array(20, nT & " stok naklini / atýl kullanýmýný uygula (satýn alma yerine)", tt, "Malzeme > TRANSFER LÝSTESÝ")
    If nT > 0 Then ADM_UYAR uy, 3, "Transfer • " & ilAd & ": " & nT & " transfer / atýl kullaným önerisi bekliyor; uygulanýrsa " & ADM_TL(tt) & " satýn alma yapýlmaz (TRANSFER LÝSTESÝ).", "Malzeme | Transfer", "Transfer"
son:
End Sub

' Birlestirilen eski analiz sayfasi (etiketliyse) silinir; ayni adli kullanici sayfasina dokunulmaz.
Private Sub AN_ESKI_SAYFA_SIL(ByVal ad As String, ByVal etiket As String)
    Dim ws As Worksheet, da As Boolean
    Set ws = ADM_WS(ad)
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range("BX1").Value2) <> etiket Then Exit Sub
    da = application.DisplayAlerts: application.DisplayAlerts = False
    On Error Resume Next
    ws.Visible = xlSheetVisible
    ws.Delete
    application.DisplayAlerts = da
    On Error GoTo 0
End Sub

' Stok suresi okunur metin: 1,9 ay -> "1 ay 27 gün"; 0,4 ay -> "12 gün"; 0 -> "Stok yok"; 24 ay ustu -> "2 yýl 3 ay".
Private Function AN_SURE_METNI(ByVal ay As Double) As String
    Dim g As Long, a As Long, d As Long, y As Long
    If ay <= 0 Then AN_SURE_METNI = "Stok yok": Exit Function
    g = CLng(Round(ay * 30, 0))
    If g < 1 Then AN_SURE_METNI = "1 günden az": Exit Function
    If g < 30 Then AN_SURE_METNI = g & " gün": Exit Function
    a = g \ 30: d = g Mod 30
    If a >= 24 Then
        y = a \ 12: a = a Mod 12
        AN_SURE_METNI = y & " yýl" & IIf(a > 0, " " & a & " ay", "")
    Else
        AN_SURE_METNI = a & " ay" & IIf(d > 0, " " & d & " gün", "")
    End If
End Function

' ATIL STOK "NE YAPILMALI": her atil / atila yaklasan kalem icin tek eylem satiri.
' Oncelik: 1 kendi ihtiyacinda kullan (acik talep/siparis), 2 transfer et (TRANSFER LISTESI ile ayni hesap), 3 once bunu kullan
' (ilde tuketiliyor: eski stok once), 4 beklet (baska il kullaniyor), 5 sat / hurda / iade degerlendir (hic kullanilmiyor),
' 6 once kullan (3 / 6 ay icinde atil olacak).
Private Function ATIL_ISLEM_HESAPLA(ByVal c As Collection, ByVal ilSec As String) As Collection
    Dim tr As Object, kd As Object, trM As Object, kayit As Object, okuma As Variant, sat As Date, ok2 As Variant, x As Variant
    Dim k As String, q As Double, bd As Double, kal As Double, isler As Collection, eylem As String, ayr As String, il2 As Variant
    Dim uy2 As String, s6 As Double, enIl As String, enS As Double, i As Long, n As Long, r As Long, a1 As Long, anah() As String
    Dim idx() As Long, sonuc() As Variant, o As Variant, top(1 To 6) As Double, adet(1 To 6) As Long, ad As Variant, kk As Variant
    Set tr = CreateObject("Scripting.Dictionary"): tr.CompareMode = vbTextCompare
    Set trM = CreateObject("Scripting.Dictionary"): trM.CompareMode = vbTextCompare
    Set kd = CreateObject("Scripting.Dictionary"): kd.CompareMode = vbTextCompare
    For Each x In AN_TRANSFERLER(sat, ok2)
        If x(15) > 0.0005 Then
            k = AKSORA_IL_TESIS(CStr(x(0)), CStr(x(2))) & "|" & CStr(x(3))
            If x(0) = x(1) Then
                kd(k) = ATIL_DS(kd, k) + x(15)
            Else
                tr(k) = ATIL_DS(tr, k) + x(15)
                trM(k) = IIf(trM.Exists(k), trM(k) & ", ", "") & Y_IL_ADI(CStr(x(1))) & " " & ADM_ADET(x(15))
            End If
        End If
    Next x
    Set kayit = ATIL_KAYIT_OKU(okuma)
    Set isler = New Collection
    For Each x In c
        If x(10) >= 1 And (ilSec = "TUM" Or x(0) = ilSec) Then
            k = CStr(x(2)) & "|" & CStr(x(3))
            If x(6) > 0 Then bd = x(8) / x(6) Else bd = 0
            q = 0
            If IsArray(x(20)) Then q = x(20)(3)
            kal = q
            If kal > 0.0005 And kd.Exists(k) Then
                AN_ISLEM_EKLE isler, x, 1, "KENDÝ ÝHTÝYACINDA KULLAN", application.Min(kal, kd(k)), bd, "Açýk talep / sipariþ var: iptal et, depodaki stoðu kullan"
                kal = kal - application.Min(kal, kd(k))
            End If
            If kal > 0.0005 And tr.Exists(k) Then
                AN_ISLEM_EKLE isler, x, 2, "TRANSFER ET", application.Min(kal, tr(k)), bd, ChrW(8594) & " " & trM(k) & "  (TRANSFER LÝSTESÝ)"
                kal = kal - application.Min(kal, tr(k))
            End If
            If kal > 0.0005 Then
                s6 = 0
                If kayit.Exists(k) Then s6 = kayit(k)(3)
                If s6 > 0.0005 Then
                    AN_ISLEM_EKLE isler, x, 3, "ÖNCE BUNU KULLAN", kal, bd, "Ýlde ayda ort. " & ADM_ADET(Round(s6 / 6, 1)) & " " & x(7) & " kullanýlýyor: yeni stoktan önce bu eski stok çýkýlsýn"
                Else
                    enIl = vbNullString: enS = 0
                    For Each il2 In ADM_ILLER()
                        If CStr(il2) <> CStr(x(0)) Then
                            uy2 = AKSORA_IL_TESIS(CStr(il2), CStr(x(1))) & "|" & CStr(x(3))
                            If kayit.Exists(uy2) Then If kayit(uy2)(3) > enS Then enS = kayit(uy2)(3): enIl = CStr(il2)
                        End If
                    Next il2
                    If enS > 0.0005 Then
                        AN_ISLEM_EKLE isler, x, 4, "BEKLET", kal, bd, Y_IL_ADI(enIl) & " ayda ort. " & ADM_ADET(Round(enS / 6, 1)) & " " & x(7) & " kullanýyor; ihtiyaç doðunca transfer"
                    Else
                        AN_ISLEM_EKLE isler, x, 5, "SAT / HURDA / ÝADE", kal, bd, "Son 6 ayda hiçbir ilde kullanýlmadý"
                    End If
                End If
            End If
            If IsArray(x(20)) Then
                ' Durum bazli (kartlarla ayni): 3 AY / 6 AY durumundaki malzemenin o kismi.
                If x(10) = 1 Or x(10) = 2 Then
                    If x(20)(x(10)) > 0.0000001 Then AN_ISLEM_EKLE isler, x, 6, "ÖNCE KULLAN", x(20)(x(10)), bd, "Atýla " & CStr(x(11))
                End If
            End If
        End If
    Next x
    Set ATIL_ISLEM_HESAPLA = isler
End Function

' Il bazinda ozet (Yonetim Merkezi atil tablosu): il kodu -> Array(kullanilabilir kalem (kendi ihtiyaci + transfer), sat/hurda kalem, sat/hurda TL)
Public Function ATIL_ISLEM_IL_OZET(ByVal c As Collection) As Object
    Dim d As Object, o As Variant, t As Variant
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    For Each o In ATIL_ISLEM_HESAPLA(c, "TUM")
        If d.Exists(CStr(o(13))) Then t = d(CStr(o(13))) Else t = Array(0#, 0#, 0#)
        If o(0) <= 2 Then t(0) = t(0) + 1
        If o(0) = 5 Then t(1) = t(1) + 1: t(2) = t(2) + o(7)
        d(CStr(o(13))) = t
    Next o
    Set ATIL_ISLEM_IL_OZET = d
End Function

Private Sub ATIL_ISLEM_CIZ(ByVal ws As Worksheet, ByVal c As Collection, ByVal ilSec As String)
    Dim isler As Collection, ayr As String, i As Long, n As Long, r As Long, a1 As Long, anah() As String
    Dim idx() As Long, sonuc() As Variant, o As Variant, top(1 To 6) As Double, adet(1 To 6) As Long, ad As Variant, kk As Variant
    Set isler = ATIL_ISLEM_HESAPLA(c, ilSec)
    n = isler.Count
    For Each o In isler
        top(o(0)) = top(o(0)) + o(7): adet(o(0)) = adet(o(0)) + 1
    Next o
    r = 12
    Y_BOLUM ws, r, "NE YAPILMALI  •  " & n & " satýr", "Her satýr tek iþ. Transferler TRANSFER LÝSTESÝ ile ayný hesap (ayný stok iki kez önerilmez).", 12
    ws.Rows(r).RowHeight = 30
    ' eylem ozeti (tek satir)
    r = r + 1
    ayr = vbNullString
    i = 0
    For Each ad In Array("Kendi ihtiyacýnda kullan", "Transfer et", "Önce bunu kullan", "Beklet", "Sat / hurda / iade", "Önce kullan (atýla yaklaþan)")
        i = i + 1
        If adet(i) > 0 Then ayr = ayr & IIf(Len(ayr) > 0, "     •     ", "") & ad & ": " & adet(i) & " kalem, " & AKSORA_SAYI_METNI(Round(top(i), 2), "#,##0.00") & " TL"
    Next ad
    ws.Cells(r, 1).Value2 = ayr
    ws.Cells(r, 1).Font.Size = 10: ws.Cells(r, 1).Font.bold = True: ws.Cells(r, 1).Font.Color = RGB(12, 45, 79)
    ws.Rows(r).RowHeight = 22
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Ýl", "Sistem", "Malzeme", "Kýsa metin", "Depo", "Miktar", _
        "Deðer", "Birim", "Ne yapýlmalý", "Durum", "En eski giriþ", "Ayrýntý")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If n = 0 Then
        ws.Cells(a1, 4).Value2 = "Atýl ya da atýla yaklaþan stok yok."
        ws.Cells(a1, 4).Font.Italic = True: ws.Cells(a1, 4).Font.Color = RGB(21, 128, 61)
        Exit Sub
    End If
    ReDim anah(1 To n): ReDim idx(1 To n)
    i = 0
    For Each o In isler
        i = i + 1: idx(i) = i
        anah(i) = CStr(o(0)) & I_SIRA_ANAHTAR(CDbl(o(7)))
    Next o
    Y_SIRALA anah, idx, 1, n
    ReDim sonuc(1 To n, 1 To 12)
    For i = 1 To n
        o = isler(idx(i))
        For kk = 1 To 12: sonuc(i, kk) = o(kk): Next kk
    Next i
    ws.Range(ws.Cells(a1, 2), ws.Cells(a1 + n - 1, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(a1, 8), ws.Cells(a1 + n - 1, 12)).NumberFormat = "@"
    ws.Range(ws.Cells(a1, 1), ws.Cells(a1 + n - 1, 12)).Value2 = sonuc
    r = a1 + n - 1
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(r, 12))
    ws.Range(ws.Rows(a1), ws.Rows(r)).RowHeight = 20
    ws.Range(ws.Cells(a1, 1), ws.Cells(r, 3)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 4), ws.Cells(r, 4)).IndentLevel = 1
    ws.Range(ws.Cells(a1, 5), ws.Cells(r, 5)).ShrinkToFit = True
    AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6))
    ws.Range(ws.Cells(a1, 6), ws.Cells(r, 6)).Font.bold = True
    ws.Range(ws.Cells(a1, 7), ws.Cells(r, 7)).NumberFormat = "#,##0.00 ""TL"""
    ws.Range(ws.Cells(a1, 8), ws.Cells(r, 11)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)).ShrinkToFit = True
    ws.Range(ws.Cells(a1, 12), ws.Cells(r, 12)).ShrinkToFit = True
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "KENDÝ ÝHTÝYACINDA KULLAN", RGB(220, 38, 38), RGB(255, 255, 255)
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "TRANSFER ET", RGB(35, 119, 204), RGB(255, 255, 255)
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "ÖNCE BUNU KULLAN", RGB(220, 252, 231), RGB(21, 128, 61)
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "BEKLET", RGB(241, 245, 249), RGB(71, 85, 105)
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "SAT / HURDA / ÝADE", RGB(237, 233, 254), RGB(91, 33, 182)
    Y_DURUM_KF ws.Range(ws.Cells(a1, 9), ws.Cells(r, 9)), "ÖNCE KULLAN", RGB(254, 243, 199), RGB(146, 64, 14)
    ATIL_DURUM_RENK ws.Range(ws.Cells(a1, 10), ws.Cells(r, 10))
    ws.Range(ws.Cells(a1 - 1, 1), ws.Cells(r, 12)).AutoFilter
    r = r + 2
    ws.Cells(r, 1).Value2 = "Atýl: stoðun 24 aydan eski giriþe ait kýsmý. Önce kullan: 18-24 ay arasý (3 / 6 ay içinde atýl olacak). Deðer: miktar x AKSORA stok birim deðeri."
    ws.Cells(r, 1).Font.Size = 9: ws.Cells(r, 1).Font.Color = RGB(71, 85, 105)
End Sub

' Eylem satiri: Array(0 oncelik, 1 il, 2 sistem, 3 malzeme, 4 tanim, 5 depo, 6 miktar, 7 deger, 8 birim, 9 eylem, 10 durum, 11 giris, 12 ayrinti, 13 il kodu)
Private Sub AN_ISLEM_EKLE(ByVal sat As Collection, ByVal x As Variant, ByVal sira As Long, ByVal eylem As String, ByVal q As Double, _
    ByVal bd As Double, ByVal ayrinti As String)
    If q <= 0.0005 Then Exit Sub
    sat.Add Array(sira, Y_IL_ADI(CStr(x(0))), CStr(x(1)), CStr(x(3)), CStr(x(4)), ATIL_DEPO_METIN(x(15)), Round(q, 3), q * bd, _
        CStr(x(7)), eylem, ATIL_DURUM_ADI(CLng(x(10))), CStr(x(9)), ayrinti, CStr(x(0)))
End Sub

' Yonetim Merkezi en ustte: BUGUN YAPILACAK 5 IS. Malzeme analiz isleri (tutarli) + diger birimlerin kritik / uyari maddeleri;
' oncelik: kritik stok, kritik uyarilar, transfer, gereksiz talep, fazla teslim, veri yasi, diger uyarilar. Donus: son satir.
Public Function ADM_YAPILACAK_CIZ(ByVal ws As Worksheet, ByVal r As Long, ByVal uy As Collection, ByVal ilMetin As String) As Long
    Dim liste As Collection, x As Variant, i As Long, j As Long, n As Long, a() As Variant, t As Variant, ilk As Long, kat As Object
    On Error GoTo son
    Set liste = New Collection
    Set kat = CreateObject("Scripting.Dictionary"): kat.CompareMode = vbTextCompare
    If Not mAdmIsler Is Nothing Then
        For Each x In mAdmIsler
            liste.Add x
        Next x
    End If
    Dim sev As Long
    For sev = 1 To 2
    For Each x In uy
        Select Case CStr(x(3))
            Case "Analiz verisi", "Kritik stok", "Fazla teslim", "Transfer"
                ' malzeme analiz isleri yukarida tutariyla
            Case Else
                ' Her konudan (demontaj, ISG, teminat...) en onemli tek madde: ilk 5 cesitli kalsin.
                If x(0) = sev And Not kat.Exists(CStr(x(3))) Then
                    kat(CStr(x(3))) = True
                    liste.Add Array(IIf(sev = 1, 15, 70), CStr(x(1)), 0#, CStr(x(2)))
                End If
        End Select
    Next x
    Next sev
    n = liste.Count
    ADM_BOLUM ws, r, ADM_ADRES(r, 2, r, 13), "BUGÜN YAPILACAK " & application.Min(5, n) & " ÝÞ   •   " & ilMetin & "   (en önemliden baþlayarak)"
    r = r + 1
    If n = 0 Then
        ADM_BLOK ws, ADM_ADRES(r, 2, r, 13), "Bekleyen önemli iþ yok.", RGB(220, 252, 231), RGB(21, 128, 61), 10, True, xlLeft
        ADM_YAPILACAK_CIZ = r
        Exit Function
    End If
    ReDim a(1 To n)
    i = 0
    For Each x In liste
        i = i + 1: a(i) = x
    Next x
    For i = 1 To n - 1
        For j = i + 1 To n
            If a(j)(0) < a(i)(0) Or (a(j)(0) = a(i)(0) And a(j)(2) > a(i)(2)) Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    ilk = r
    ADM_BASLIKLAR ws, r, 2, Array("No", "Yapýlacak iþ", "", "", "", "", "", "", "Tutar", "", "Nerede", "")
    ws.Range(ADM_ADRES(r, 3, r, 9)).Merge: ws.Range(ADM_ADRES(r, 10, r, 11)).Merge: ws.Range(ADM_ADRES(r, 12, r, 13)).Merge
    For i = 1 To application.Min(5, n)
        r = r + 1
        ws.Rows(r).RowHeight = IIf(Len(CStr(a(i)(1))) > 110, 34, 24)
        ws.Range(ADM_ADRES(r, 2, r, 13)).Interior.Color = IIf(i = 1, RGB(254, 242, 242), vbWhite)
        ws.Range(ADM_ADRES(r, 3, r, 9)).Merge: ws.Range(ADM_ADRES(r, 10, r, 11)).Merge: ws.Range(ADM_ADRES(r, 12, r, 13)).Merge
        ws.Cells(r, 2).Value2 = i
        ws.Cells(r, 3).NumberFormat = "@": ws.Cells(r, 3).Value2 = CStr(a(i)(1))
        If a(i)(2) > 0.005 Then ws.Cells(r, 10).Value2 = Round(a(i)(2), 2): ws.Cells(r, 10).NumberFormat = "#,##0.00 ""TL"""
        ws.Cells(r, 12).NumberFormat = "@": ws.Cells(r, 12).Value2 = CStr(a(i)(3))
        ws.Cells(r, 2).HorizontalAlignment = xlCenter: ws.Cells(r, 2).Font.bold = True: ws.Cells(r, 2).Font.Size = 12
        ws.Cells(r, 3).HorizontalAlignment = xlLeft: ws.Cells(r, 3).IndentLevel = 1: ws.Cells(r, 3).WrapText = True
        ws.Cells(r, 3).VerticalAlignment = xlCenter: ws.Cells(r, 3).Font.Size = 10
        ws.Cells(r, 3).Font.bold = (i = 1)
        ws.Cells(r, 10).HorizontalAlignment = xlRight: ws.Cells(r, 10).Font.bold = True
        ws.Cells(r, 12).HorizontalAlignment = xlCenter: ws.Cells(r, 12).ShrinkToFit = True: ws.Cells(r, 12).Font.Color = RGB(20, 103, 173)
    Next i
    ADM_KENAR ws.Range(ADM_ADRES(ilk, 2, r, 13)), True
    ADM_YAPILACAK_CIZ = r
    Exit Function
son:
    ADM_YAPILACAK_CIZ = r
End Function

'---------- PROJE MALZEME TAKIBI: SAP (MB51, /AKSORA_PRJ duzeni) ----------
' Ilin EPP uretim yeri; depo: D002 + ilin yuklenici depolari; kayit tarihi yil basi - bugun; hareket turu: hepsi.
' Donus: satirlar (1..n, 1..15): depo, PYP (satirin kendi proje stogu), karsi PYP, hareket turu, malzeme, tanim,
' birim, miktar (isaretli), tutar, kayit tarihi, belge basligi (hakedis), malzeme belgesi, kalem, ozel stok, hareket metni.
Public Function AKSORA_PRJ_MB51_OKU(ByVal il As String, ByRef bilgi As String) As Variant
    Dim ses As Object, msg As String, uy As String, dp() As String, x As Variant, n As Long, alv As Object, v As Variant
    Dim pop As Object, t As String, bos() As String, b0 As Double, bas As Date, son As Date
    uy = AKSORA_IL_TESIS(il, "EPP")
    ReDim dp(0 To 0): dp(0) = "D002"
    For Each x In AKSORA_IL_YUKLENICI(il)
        If Left$(CStr(x), 1) <> "Z" Then n = UBound(dp) + 1: ReDim Preserve dp(0 To n): dp(n) = CStr(x)
    Next x
    bas = DateSerial(Year(Date), 1, 1): son = Date
    Set ses = SAP_SESSION_AL("EPP", msg)
    If ses Is Nothing Then Err.Raise vbObjectError + 2601, , "SAP EPP oturumu bulunamadý. " & msg
    AKSORA_SAP_TESHIS_YAZ "Proje " & il & " | MB51 " & uy & " | depo " & Join(dp, ",") & " | " & Format$(bas, "dd.mm.yyyy") & " - " & Format$(son, "dd.mm.yyyy")
    ses.StartTransaction "MB51": ATIL_BEKLE ses
    If ses.FindById("wnd[0]/usr/ctxtWERKS-LOW", False) Is Nothing Then _
        Err.Raise vbObjectError + 2602, , "MB51 seçim ekraný açýlmadý: " & ATIL_SBAR(ses)
    ' Malzeme ve hareket turu: onceki secimler temizlenir (hepsi).
    ses.FindById("wnd[0]/usr/btn%_MATNR_%_APP_%-VALU_PUSH").Press: ATIL_BEKLE ses
    ATIL_COKLU_SIL ses
    ses.FindById("wnd[1]/tbar[0]/btn[8]").Press: ATIL_BEKLE ses
    ses.FindById("wnd[0]/usr/btn%_BWART_%_APP_%-VALU_PUSH").Press: ATIL_BEKLE ses
    ATIL_COKLU_SIL ses
    ses.FindById("wnd[1]/tbar[0]/btn[8]").Press: ATIL_BEKLE ses
    On Error Resume Next
    ses.FindById("wnd[0]/usr/ctxtMATNR-LOW").Text = vbNullString
    ses.FindById("wnd[0]/usr/ctxtMATNR-HIGH").Text = vbNullString
    ses.FindById("wnd[0]/usr/ctxtBWART-LOW").Text = vbNullString
    ses.FindById("wnd[0]/usr/ctxtBWART-HIGH").Text = vbNullString
    ses.FindById("wnd[0]/usr/ctxtWERKS-HIGH").Text = vbNullString
    On Error GoTo 0
    ses.FindById("wnd[0]/usr/ctxtWERKS-LOW").Text = uy
    ATIL_COKLU_PANO ses, "LGORT", dp
    ses.FindById("wnd[0]/usr/ctxtBUDAT-LOW").Text = Format$(bas, "dd.mm.yyyy")
    ses.FindById("wnd[0]/usr/ctxtBUDAT-HIGH").Text = Format$(son, "dd.mm.yyyy")
    ATIL_DUZ_LISTE ses, "Proje"
    ses.FindById("wnd[0]/usr/ctxtALV_DEF").Text = "/AKSORA_PRJ"
    b0 = Timer
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press
    ATIL_BEKLE ses
    AKSORA_SAP_TESHIS_YAZ "Proje " & il & " | sorgu " & AKSORA_SAYI_METNI(ATIL_GECEN(b0), "0.0") & " sn | " & ATIL_SBAR(ses)
    Set pop = ses.FindById("wnd[1]", False)
    If Not pop Is Nothing Then
        t = vbNullString
        On Error Resume Next
        t = pop.Text
        On Error GoTo 0
        ATIL_METIN_TOPLA pop, t, 0
        If ATIL_BOS_MESAJ(t) Then pop.SendVKey 0: ATIL_BEKLE ses: bilgi = "MB51: hareket yok": Exit Function
        Err.Raise vbObjectError + 2603, , "SAP penceresi: " & Trim$(t)
    End If
    Set alv = ses.FindById("wnd[0]/usr/cntlGRID1/shellcont/shell", False)
    If alv Is Nothing Then
        t = ATIL_SBAR(ses)
        If ATIL_BOS_MESAJ(t) Then bilgi = "MB51: hareket yok": Exit Function
        If InStr(Y_NORM(t), "DUZEN") > 0 Then Err.Raise vbObjectError + 2604, , _
            "MB51'de /AKSORA_PRJ düzeni bulunamadý (SAP: " & t & "). Düzeni 'Düz liste' görünümünde bu adla kaydedin."
        Err.Raise vbObjectError + 2605, , "MB51 sonuç vermedi: " & t
    End If
    v = AKSORA_ALV_METIN_AL(ses, alv, "PRJ_" & uy)
    If Not IsArray(v) Then Err.Raise vbObjectError + 2606, , "MB51 listesi okunamadý (yerel dosya). Ayrýntý: AKSORA_SAP_TESHIS.txt"
    AKSORA_PRJ_MB51_OKU = PRJ_MB51_COZ(v, uy, bilgi)
End Function

' MB51 listesi: sutunlar basliktan bulunur (sira onemli degil). Ara toplam (*) ve bos satirlar atlanir.
Private Function PRJ_MB51_COZ(ByRef v As Variant, ByVal uy As String, ByRef bilgi As String) As Variant
    Dim r As Long, c As Long, h As Long, a As String, k(1 To 16) As Long, sonuc() As Variant, n As Long, q As Double, tt As Double
    Dim mal As String, hb As String, i As Long, tr As Date, atla As Long, p1 As Long, p2 As Long, d1 As Long, d2 As Long
    For r = 1 To application.Min(UBound(v, 1), 40)
        For c = 1 To UBound(v, 2)
            If Y_NORM(CStr(v(r, c))) = "MALZEME" Then h = r: Exit For
        Next c
        If h > 0 Then Exit For
    Next r
    If h = 0 Then Err.Raise vbObjectError + 2607, , "MB51 listesinde 'Malzeme' sütunu bulunamadý (/AKSORA_PRJ düzenini kontrol edin)."
    For c = 1 To UBound(v, 2)
        a = Replace(Replace(Y_NORM(CStr(v(h, c))), ".", ""), "  ", " ")
        hb = hb & " | " & CStr(v(h, c))
        If k(1) = 0 And (a = "DPYR" Or a = "DEPO YERI") Then k(1) = c
        If k(2) = 0 And InStr(a, "PROJE YAPI PLANI") > 0 Then k(2) = c
        If a = "PYP OGESI" Then
            If p1 = 0 Then p1 = c Else If p2 = 0 Then p2 = c
        End If
        If k(4) = 0 And (a = "ITU" Or a = "HTU" Or a = "ISLEM TURU" Or a = "HAREKET TURU") Then k(4) = c
        If k(5) = 0 And a = "MALZEME" Then k(5) = c
        If k(6) = 0 And (InStr(a, "KISA METN") > 0 Or InStr(a, "KISA MTN") > 0 Or a = "TANIM" Or a = "MALZEME TANIMI" Or a = "KISA METIN") Then k(6) = c
        If k(7) = 0 And (a = "BIRIM" Or a = "TOB" Or a = "TEMEL OLCU BIRIMI") Then k(7) = c
        If k(8) = 0 And a = "MIKTAR" Then k(8) = c
        If k(9) = 0 And Left$(a, 5) = "TUTAR" Then k(9) = c
        If k(10) = 0 And (InStr(a, "KAYIT TARIHI") > 0 Or a = "KAYIT TRH") Then k(10) = c
        If k(11) = 0 And (InStr(a, "BELGE BASLIGI") > 0 Or InStr(a, "BLGBSLK") > 0 Or InStr(a, "BSLKMTN") > 0 Or InStr(a, "BASLIK METNI") > 0) Then k(11) = c
        If k(12) = 0 And (a = "MLZBLG" Or a = "MALZEME BELGESI") Then k(12) = c
        If k(13) = 0 And (a = "KLM" Or InStr(a, "BELGESI KLM") > 0 Or a = "KALEM") Then k(13) = c
        If k(14) = 0 And (InStr(a, "OZEL STOK") > 0 Or a = "O") Then k(14) = c
        If k(15) = 0 And ((InStr(a, "HAREKET TUR") > 0 And InStr(a, "METN") > 0) Or a = "HRKTUMTN") Then k(15) = c
        If k(16) = 0 And (a = "UY" Or a = "URETIM YERI") Then k(16) = c
    Next c
    ' Kisa basliklarda "Proje yapi plani ogesi" de "PYP ogesi" gorunur: iki sutun varsa daha dolu olan satirin kendi PYP'si,
    ' digeri karsi PYP (yalniz 415 gibi aktarimlarda dolu).
    If k(2) = 0 Then
        If p2 > 0 Then
            For r = h + 1 To UBound(v, 1)
                If Len(Trim$(CStr(v(r, p1)))) > 0 Then d1 = d1 + 1
                If Len(Trim$(CStr(v(r, p2)))) > 0 Then d2 = d2 + 1
            Next r
            If d2 > d1 Then k(2) = p2: k(3) = p1 Else k(2) = p1: k(3) = p2
        Else
            k(2) = p1
        End If
    ElseIf k(3) = 0 Then
        k(3) = p1
    End If
    AKSORA_SAP_TESHIS_YAZ "Proje | baþlýk (satýr " & h & ")" & hb & " | PYP süt=" & k(2) & " karþý=" & k(3)
    For i = 1 To 13
        If i <> 3 And i <> 6 And i <> 9 And i <> 11 And i <> 12 And i <> 13 And k(i) = 0 Then Err.Raise vbObjectError + 2608, , _
            "/AKSORA_PRJ düzeninde gerekli sütun eksik (" & Choose(i, "Depo yeri", "Proje yapý planý öðesi", "PYP öðesi", "ÝTü", "Malzeme", _
            "Malzeme kýsa metni", "Birim", "Miktar", "Tutar", "Kayýt tarihi", "Belge baþlýðý", "Malzeme belgesi", "Kalem") & "). Baþlýk:" & Left$(hb, 250)
    Next i
    ReDim sonuc(1 To application.Max(1, UBound(v, 1) - h), 1 To 15)
    For r = h + 1 To UBound(v, 1)
        mal = Y_KOD_NORM(v(r, k(5)))
        If Len(mal) = 0 Or Left$(Trim$(CStr(v(r, k(5)))), 1) = "*" Or Y_NORM(CStr(v(r, k(5)))) = "MALZEME" Then GoTo Sonraki
        If k(16) > 0 Then If Len(Trim$(CStr(v(r, k(16))))) > 0 And Trim$(CStr(v(r, k(16)))) <> uy Then atla = atla + 1: GoTo Sonraki
        If Not ATIL_SAYI_DENE(v(r, k(8)), q) Then atla = atla + 1: GoTo Sonraki
        tt = 0
        If k(9) > 0 Then If Not ATIL_SAYI_DENE(v(r, k(9)), tt) Then tt = 0
        tr = ATIL_TARIH(CStr(v(r, k(10))))
        n = n + 1
        sonuc(n, 1) = UCase$(Trim$(CStr(v(r, k(1)))))
        sonuc(n, 2) = UCase$(Trim$(CStr(v(r, k(2)))))
        If k(3) > 0 Then sonuc(n, 3) = UCase$(Trim$(CStr(v(r, k(3)))))
        sonuc(n, 4) = Trim$(CStr(v(r, k(4))))
        sonuc(n, 5) = mal
        If k(6) > 0 Then sonuc(n, 6) = Trim$(CStr(v(r, k(6))))
        sonuc(n, 7) = Trim$(CStr(v(r, k(7))))
        sonuc(n, 8) = q
        sonuc(n, 9) = tt
        sonuc(n, 10) = CDbl(tr)
        If k(11) > 0 Then sonuc(n, 11) = Trim$(CStr(v(r, k(11))))
        If k(12) > 0 Then sonuc(n, 12) = Trim$(CStr(v(r, k(12))))
        If k(13) > 0 Then sonuc(n, 13) = Trim$(CStr(v(r, k(13))))
        If k(14) > 0 Then sonuc(n, 14) = UCase$(Trim$(CStr(v(r, k(14)))))
        If k(15) > 0 Then sonuc(n, 15) = Trim$(CStr(v(r, k(15))))
Sonraki:
    Next r
    bilgi = "MB51: " & n & " hareket" & IIf(atla > 0, " (" & atla & " satýr atlandý)", "")
    AKSORA_SAP_TESHIS_YAZ "Proje | " & bilgi & " | liste satýrý: " & (UBound(v, 1) - h) & " | malzeme süt=" & k(5)
    If n = 0 Then
        For r = h + 1 To application.Min(UBound(v, 1), h + 3)
            hb = vbNullString
            For c = 1 To UBound(v, 2): hb = hb & " | " & CStr(v(r, c)): Next c
            AKSORA_SAP_TESHIS_YAZ "Proje | örnek satýr " & r & hb
        Next r
    End If
    If n = 0 Then Exit Function
    PRJ_MB51_COZ = PRJ_KIRP(sonuc, n)
End Function

Private Function PRJ_KIRP(ByRef a() As Variant, ByVal n As Long) As Variant
    Dim b() As Variant, r As Long, c As Long
    ReDim b(1 To n, 1 To UBound(a, 2))
    For r = 1 To n
        For c = 1 To UBound(a, 2): b(r, c) = a(r, c): Next c
    Next r
    PRJ_KIRP = b
End Function

' ==================== PROJE: ACIK SIPARISLER (ME2N) ====================
' Ilin EPP uretim yerinde teslim alinmamis siparisler (ME2N, WE101). Gunluk "acik SAS" mailinin SAP'den dogrudan hali.
' Donus (n, 1 To 12): belge, kalem, depo, malzeme, tanim, acik miktar, birim, teslim tarihi, belge tarihi, satici, net fiyat, PB.
Public Function AKSORA_PRJ_ME2N_OKU(ByVal il As String, ByRef bilgi As String) As Variant
    Dim ses As Object, msg As String, uy As String, g As Object, kol As Object, c As Collection, x As Variant, an As Variant
    Dim v() As Variant, n As Long, q As Double, fy As Double, sb As String, tip As String, td As Long
    an = Array("BELGE", "KALEM", "DEPO", "MAL", "TANIM", "ACIK", "BIRIM", "TESLIM", "TARIH", "KISI", "FIYAT", "PB")
    uy = AKSORA_IL_TESIS(il, "EPP")
    Set ses = SAP_SESSION_AL("EPP", msg)
    If ses Is Nothing Then Err.Raise vbObjectError + 2621, , "SAP EPP oturumu bulunamadý. " & msg
    SA_TX_AC ses, "ME2N", "wnd[0]/usr/ctxtLISTU", "EPP"
    SA_ALAN_BOSALT ses, "ctxtEN_EBELN-LOW": SA_ALAN_BOSALT ses, "ctxtEN_EBELN-HIGH"
    SA_ALAN_BOSALT ses, "ctxtEM_MATNR-LOW": SA_ALAN_BOSALT ses, "ctxtEM_MATNR-HIGH"
    SA_ALAN_BOSALT ses, "ctxtS_MATNR-LOW": SA_ALAN_BOSALT ses, "ctxtS_MATNR-HIGH"
    SA_YAZ ses, "wnd[0]/usr/ctxtLISTU", "ALV", "ME2N proje"
    ses.FindById("wnd[0]").SendVKey 0
    SA_YAZ ses, "wnd[0]/usr/ctxtSELPA-LOW", "WE101", "ME2N proje"
    SA_YAZ ses, "wnd[0]/usr/ctxtS_WERKS-LOW", uy, "ME2N proje"
    SA_ALAN_BOSALT ses, "ctxtS_WERKS-HIGH"
    SA_BAS ses, "wnd[0]/tbar[1]/btn[8]", "ME2N proje"
    Set g = SA_GRID_BUL(ses)
    If g Is Nothing Then
        On Error Resume Next
        sb = ses.FindById("wnd[0]/sbar").Text: tip = ses.FindById("wnd[0]/sbar").MessageType
        On Error GoTo 0
        AKSORA_SAP_TESHIS_YAZ "ME2N proje " & uy & " liste yok: " & sb
        If tip = "E" Or tip = "A" Then Err.Raise vbObjectError + 2622, , "ME2N: " & sb
        bilgi = "ME2N: açýk sipariþ yok"
        Exit Function
    End If
    If Not SA_KOLON_VAR(g, "EBELN") Then
        If SA_DUZEN_YUKLE(ses, g, "/AKSORA") Then Set g = SA_GRID_BUL(ses)
    End If
    Set kol = SA_KOLONLAR(g, Array( _
        Array("BELGE", "EBELN", "SATINALMA BELGESI|SAS"), Array("KALEM", "EBELP", "KALEM"), _
        Array("DEPO", "LGORT", "DPYR|DEPO YERI"), Array("MAL", "EMATN|MATNR", "MALZEME"), Array("TANIM", "TXZ01", "KISA METIN"), _
        Array("ACIK", "MGLIEF", "TSL.YAPILACAK|TESLIMATI YAPILACAK|TESLIMATI YAPILACAK (MIKTAR)|TESLIM EDILECEK"), _
        Array("BIRIM", "MEINS", "SOB|SAS OLCU BIRIMI"), _
        Array("TESLIM", "EINDT|SLFDT", "TESLIMAT TARIHI|TESLIM TARIHI|TSL.TARIHI|TESLIMAT TRH."), _
        Array("TARIH", "BEDAT", "BELGE TARIHI"), Array("KISI", "SUPERFIELD|NAME1|LIFNR", "SATICI/TESLIMAT YAPAN URT.YERI|SATICI"), _
        Array("FIYAT", "NETPR", "NET FIYAT"), Array("PB", "WAERS", "PB|PARA BIRIMI")), "ME2N proje")
    If Len(kol("MAL")) = 0 Or Len(kol("ACIK")) = 0 Then _
        Err.Raise vbObjectError + 2623, , "ME2N listesinde malzeme / teslimatý yapýlacak miktar sütunu bulunamadý (teþhis dosyasýnda sütunlar yazýlý)."
    Set c = SA_IZGARA_OKU(g, kol, an)
    On Error Resume Next
    ses.SendCommand "/n"
    On Error GoTo 0
    ReDim v(1 To application.Max(1, c.Count), 1 To 12)
    For Each x In c
        If ATIL_SAYI_DENE(x(5), q) Then
            If q > 0.0000001 Then
                n = n + 1
                v(n, 1) = x(0): v(n, 2) = x(1): v(n, 3) = UCase$(x(2)): v(n, 4) = Y_KOD_NORM(x(3)): v(n, 5) = x(4)
                v(n, 6) = q: v(n, 7) = x(6): v(n, 8) = PRJ_TARIH(x(7)): v(n, 9) = PRJ_TARIH(x(8)): v(n, 10) = x(9)
                If ATIL_SAYI_DENE(x(10), fy) Then v(n, 11) = fy Else v(n, 11) = 0#
                v(n, 12) = UCase$(x(11))
                If v(n, 8) > 0 Then td = td + 1
            End If
        End If
    Next x
    bilgi = "ME2N: " & n & " açýk sipariþ kalemi"
    If n > 0 And td = 0 Then bilgi = bilgi & " (teslim tarihi listede yok: sipariþ tarihi gösterilir)"
    AKSORA_SAP_TESHIS_YAZ "Proje | " & bilgi
    If n = 0 Then Exit Function
    AKSORA_PRJ_ME2N_OKU = PRJ_KIRP(v, n)
End Function

' Tarih metni (gg.aa.yyyy / yyyy-aa-gg / yyyyaagg) -> seri sayi; gelecek tarihler de gecerli. Gecersiz: 0.
Private Function PRJ_TARIH(ByVal t As String) As Double
    Dim g As Long, a As Long, y As Long
    t = Trim$(t)
    If t Like "##.##.####" Or t Like "##/##/####" Or t Like "##-##-####" Then
        g = CLng(Left$(t, 2)): a = CLng(Mid$(t, 4, 2)): y = CLng(Mid$(t, 7, 4))
    ElseIf t Like "####-##-##" Or t Like "####.##.##" Or t Like "####/##/##" Then
        y = CLng(Left$(t, 4)): a = CLng(Mid$(t, 6, 2)): g = CLng(Mid$(t, 9, 2))
    ElseIf t Like "########" Then
        y = CLng(Left$(t, 4)): a = CLng(Mid$(t, 5, 2)): g = CLng(Right$(t, 2))
    Else
        Exit Function
    End If
    If y < 1990 Or y > 2100 Or a < 1 Or a > 12 Or g < 1 Or g > 31 Then Exit Function
    If Month(DateSerial(y, a, g)) <> a Then Exit Function
    PRJ_TARIH = CDbl(DateSerial(y, a, g))
End Function
'---------- IHTIYAC BUL ----------
' Bir ilin ihtiyac listesi butun illerin D depolarinda aranir (SAP gerekmez: her gun yenilenen il stoklari).
' Kullanilabilir stok: hurda / demontaj / ariza / sokum (DM) depolari ve HURDA partisi disi.
' Oneri: eksik miktar once atil depodan, YENI partiden ve en cok stogu olan ilden (en az nakil).

Public Function AKSORA_IHTIYAC_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> IH_SAYFA Then Exit Function
    AKSORA_IHTIYAC_SAYFA = (CStr(sh.Range("BX1").Value2) = IH_ETIKET)
End Function

Public Sub AKSORA_IHTIYAC_AC()
    IH_DONUS_YAZ vbNullString
    IH_CALISTIR vbNullString, False, False
End Sub

Public Sub AKSORA_IH_DONUS_SIFIRLA()
    IH_DONUS_YAZ vbNullString
End Sub

Public Sub AKSORA_IHTIYAC_BUL()
    IH_CALISTIR vbNullString, True, False
End Sub

Public Sub AKSORA_IHTIYAC_IL_SEC()
    Dim il As String
    On Error Resume Next
    il = ThisWorkbook.Worksheets(IH_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    IH_CALISTIR il, True, False
End Sub

Public Sub AKSORA_IHTIYAC_TEMIZLE()
    If MsgBox("Ýhtiyaç listesi ve sonuçlar temizlensin mi?", vbQuestion + vbYesNo, "AKSORA | ÝHTÝYAÇ BUL") <> vbYes Then Exit Sub
    IH_CALISTIR vbNullString, False, True
End Sub

Private Sub IH_CALISTIR(ByVal il As String, ByVal ara As Boolean, ByVal temizle As Boolean)
    Dim ac As Boolean, no As Long, metin As String, mesaj As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    If ara Then mesaj = "Bütün illerin D depolarý taranýyor..." Else mesaj = "Ýhtiyaç sayfasý hazýrlanýyor..."
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÝHTÝYAÇ BUL", mesaj)
    On Error GoTo son
    IH_GOSTER il, ara, temizle
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Ýhtiyaç sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Function IH_CANLI() As String
    On Error Resume Next
    IH_CANLI = ADM_CANLI_IL(0)
End Function

Private Sub IH_GOSTER(ByVal il As String, ByVal ara As Boolean, ByVal temizle As Boolean)
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String, giris As Variant, i As Long, dolu As Boolean
    ev = application.EnableEvents: hesap = application.Calculation
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    Set ws = AN_SAYFA_KUR(IH_SAYFA, IH_ETIKET, TR_SAYFA)
    If Len(il) = 0 Then il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = IH_CANLI()
    If Len(il) = 0 Then il = "ARTVIN"
    giris = IH_GIRIS_OKU(ws)
    If temizle Then
        For i = 1 To IH_KALEM
            giris(i, 1) = vbNullString: giris(i, 2) = Empty
        Next i
    End If
    For i = 1 To IH_KALEM
        If Len(CStr(giris(i, 1))) > 0 Then dolu = True
    Next i
    IH_CIZ ws, il, giris, ara And dolu
    ws.Visible = xlSheetVisible
    mYonlendirme = True
    ws.Select Replace:=True
    mYonlendirme = False
    AKSORA_YATIRIM_GORUNUM ws
    On Error Resume Next
    If Not dolu Then ws.Cells(IH_SATIR1, 2).Select
    On Error GoTo Hata
Cikis:
    On Error Resume Next
    mYonlendirme = False
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "IH_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

' Ihtiyac satirlari: (i, 1) aranan metin, (i, 2) miktar.
Private Function IH_GIRIS_OKU(ByVal ws As Worksheet) As Variant
    Dim a() As Variant, v As Variant, i As Long
    ReDim a(1 To IH_KALEM, 1 To 2)
    For i = 1 To IH_KALEM
        a(i, 1) = vbNullString
    Next i
    If CStr(ws.Range("BX21").Value2) = "1" Then
        v = ws.Range(ws.Cells(IH_SATIR1, 2), ws.Cells(IH_SATIR1 + IH_KALEM - 1, 3)).Value2
        For i = 1 To IH_KALEM
            If Not IsError(v(i, 1)) Then a(i, 1) = Trim$(CStr(v(i, 1)))
            If Not IsError(v(i, 2)) Then a(i, 2) = v(i, 2)
        Next i
    End If
    IH_GIRIS_OKU = a
End Function

Private Sub IH_ILLER(ByVal il As String, ByRef iller() As String)
    Dim x As Variant, j As Long
    ReDim iller(0 To 4)
    iller(0) = il: j = 1
    For Each x In ADM_ILLER()
        If CStr(x) <> il And j <= 4 Then iller(j) = CStr(x): j = j + 1
    Next x
End Sub

Private Function IH_IL_SIRA(ByVal il As String, ByRef iller() As String) As Long
    Dim t As Long
    For t = 0 To 4
        If iller(t) = il Then IH_IL_SIRA = t: Exit Function
    Next t
    IH_IL_SIRA = 4
End Function

Private Function IH_DS(ByVal d As Object, ByVal k As String) As Double
    If d.Exists(k) Then IH_DS = CDbl(d(k))
End Function

Private Function IH_UYGUN(ByVal depoAd As String, ByVal parti As String) As Boolean
    Dim t As String
    t = " " & Y_NORM(depoAd) & " "
    If InStr(t, "HURDA") > 0 Or InStr(t, "DEMONTAJ") > 0 Or InStr(t, "ARIZA") > 0 Or InStr(t, " DM ") > 0 Then Exit Function
    ' Ihtiyac aramasi yalniz YENI partiyle yapilir (cikma / bedelsiz malzeme malzeme aramasindan bakilir).
    If InStr(Y_NORM(parti), "YENI") = 0 Then Exit Function
    IH_UYGUN = True
End Function

' SAP birimi -> okunur kisaltma (10 adet, 15 kg, 10 mt).
Private Function IH_BIRIM_ADI(ByVal b As String) As String
    Select Case UCase$(Trim$(b))
        Case "ADT", "AD", "ADET", "PC", "ST": IH_BIRIM_ADI = "adet"
        Case "M", "MT", "MTR": IH_BIRIM_ADI = "mt"
        Case "KG": IH_BIRIM_ADI = "kg"
        Case "TAK", "TKM", "SET": IH_BIRIM_ADI = "takým"
        Case "L", "LT": IH_BIRIM_ADI = "lt"
        Case "TON", "TO": IH_BIRIM_ADI = "ton"
        Case "M2": IH_BIRIM_ADI = "m2"
        Case "M3": IH_BIRIM_ADI = "m3"
        Case Else: IH_BIRIM_ADI = LCase$(Trim$(b))
    End Select
End Function

' Miktar hucresi sayi kalir; yaninda birimi yazar ve ortalanir.
Private Sub IH_MIKTAR_BICIM(ByVal alan As Range, ByVal birim As String)
    Dim c As Range, v As Variant, ek As String
    ek = IH_BIRIM_ADI(birim)
    If Len(ek) > 0 Then ek = " """ & Replace(ek, """", "") & """"
    For Each c In alan.Cells
        v = c.Value2
        If Not IsError(v) And Not IsEmpty(v) Then
            If VarType(v) <> vbString And IsNumeric(v) Then
                If Round(CDbl(v), 6) = Int(Round(CDbl(v), 6)) Then c.NumberFormat = "#,##0" & ek Else c.NumberFormat = "#,##0.###" & ek
            End If
        End If
    Next c
    alan.HorizontalAlignment = xlCenter
End Sub

Private Function IH_MIKTAR(ByVal x As Double) As String
    If Round(x, 6) = Int(Round(x, 6)) Then
        IH_MIKTAR = AKSORA_SAYI_METNI(x, "#,##0")
    Else
        IH_MIKTAR = AKSORA_SAYI_METNI(x, "#,##0.###")
    End If
End Function

' Butun illerin D depolari (Malzeme birimi: canli il stok sayfalari, diger iller gunluk il kaydi).
'   mal -> Array(0 tanim, 1 birim, 2 sozcukler, 3 il -> kullanilabilir miktar, 4 satirlar, 5 normal tanim)
'   satir: Array(0 il, 1 depo, 2 depo adi, 3 parti, 4 miktar, 5 deger, 6 kullanilabilir, 7 sistem)
' tarihler: il -> stok tarihi. sadeceTarih: stok okunmaz.
Private Function IH_STOK(ByVal tarihler As Object, ByVal sadeceTarih As Boolean) As Object
    Dim d As Object, il As Variant, kaynak As Variant, kx As Variant, sh As Worksheet, canli As String, t As Variant, tIl As Date
    Dim v As Variant, son As Long, i As Long, depo As String, mal As String, x As Double, o As Variant, tn As String
    Dim uygun As Boolean, parti As String, dAd As String, dIl As Object, c As Collection, rez As Object, rk As String, rk0 As Variant, al As Double, xo As Double
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    canli = IH_CANLI()
    ' Acik rezervasyonlar (SAP KONTROL / MB25) kullanilabilir stoktan duser (kopya: her okumada bastan).
    Set rez = CreateObject("Scripting.Dictionary"): rez.CompareMode = vbTextCompare
    If Not sadeceTarih Then
        On Error Resume Next
        For Each rk0 In AKSORA_SAPK_REZERV().keys: rez(CStr(rk0)) = AKSORA_SAPK_REZERV()(rk0): Next rk0
        On Error GoTo 0
    End If
    For Each il In ADM_ILLER()
        tIl = 0
        If CStr(il) = canli Then
            kaynak = Array("CDP_STOK", "EPP_STOK")
        Else
            kaynak = Array("_AKLIVE_" & il & "_CDP", "_AKLIVE_" & il & "_EPP")
        End If
        For Each kx In kaynak
            Set sh = ADM_WS(CStr(kx))
            If Not sh Is Nothing Then
                If CStr(il) = canli Then t = sh.Range("C2").Value Else t = sh.Range("A3").Value
                If Not IsError(t) Then
                    If IsDate(t) Then
                        If CDate(t) > tIl Then tIl = CDate(t)
                    End If
                End If
                son = 0
                If Not sadeceTarih Then son = AKSORA_SON_SATIR(sh, 7)
                If son >= 7 Then
                    v = sh.Range(sh.Cells(7, 1), sh.Cells(son, 11)).Value2
                    For i = 1 To UBound(v, 1)
                        If (i And 1023) = 0 Then AKSORA_BEKLE_NABIZ
                        depo = UCase$(I_TEMIZ(v(i, 2)))
                        If depo Like "D###" Then
                            mal = Y_KOD_NORM(v(i, 7))
                            x = I_SAYI(v(i, 9))
                            parti = UCase$(I_TEMIZ(v(i, 6))): dAd = I_TEMIZ(v(i, 3))
                            uygun = IH_UYGUN(dAd, parti)
                            xo = x
                            If Len(mal) > 0 And x > 0 And uygun And rez.Count > 0 Then
                                rk = I_TEMIZ(v(i, 1)) & "|" & depo & "|" & mal
                                If rez.Exists(rk) Then
                                    al = application.Min(x, CDbl(rez(rk)))
                                    If al > 0 Then x = x - al: rez(rk) = CDbl(rez(rk)) - al
                                End If
                            End If
                            If Len(mal) > 0 And x > 0.0005 And uygun Then
                                If Not d.Exists(mal) Then
                                    tn = I_TEMIZ(v(i, 8))
                                    d.Add mal, Array(tn, I_TEMIZ(v(i, 10)), AKSORA_AKILLI_SOZCUK(tn), _
                                        CreateObject("Scripting.Dictionary"), New Collection, Y_NORM(tn))
                                End If
                                o = d(mal)
                                Set c = o(4)
                                c.Add Array(CStr(il), depo, dAd, parti, x, I_SAYI(v(i, 11)) * x / xo, uygun, ATIL_SISTEM(I_TEMIZ(v(i, 1))))
                                If uygun Then
                                    Set dIl = o(3)
                                    dIl(CStr(il)) = IH_DS(dIl, CStr(il)) + x
                                End If
                            End If
                        End If
                    Next i
                End If
            End If
        Next kx
        tarihler(CStr(il)) = tIl
    Next il
    Set IH_STOK = d
End Function

' Akilli sozcuk eslemesi (AKSORA_AKILLI_ESLES ile ayni kural; tanim sozcukleri onceden hazir).
Private Function IH_ESLES(ByVal m As String, ByVal sz As Variant) As Boolean
    Dim x As Variant, var As Boolean
    If Not IsArray(sz) Then Exit Function
    If UBound(sz) < 0 Then Exit Function
    For Each x In sz
        If Len(x) > 0 Then
            If x Like "#*" Then
                If InStr(1, m, " " & x & " ", vbBinaryCompare) = 0 Then Exit Function
            ElseIf InStr(1, m, " " & x, vbBinaryCompare) = 0 Then
                If x = "TRAFO" Then
                    If InStr(1, m, " TRF ", vbBinaryCompare) = 0 Then Exit Function
                ElseIf x = "TRF" Then
                    If InStr(1, m, " TRAFO", vbBinaryCompare) = 0 Then Exit Function
                Else
                    Exit Function
                End If
            End If
            var = True
        End If
    Next x
    IH_ESLES = var
End Function

' Aranan: tam kod (10 hane), kodun bir parcasi (yalniz rakam) ya da ad (akilli sozcuk / metin parcasi).
Private Function IH_ESLESEN(ByVal d As Object, ByVal q As String) As Collection
    Dim c As Collection, qq As String, k As Variant, sz As Variant, o As Variant, qn As String, rakam As Boolean
    Set c = New Collection
    Set IH_ESLESEN = c
    qq = Replace(Replace(Trim$(q), " ", ""), ChrW(160), "")
    If Len(qq) = 0 Then Exit Function
    If Len(qq) >= 10 Then
        If Left$(qq, 10) Like "##########" Then
            If d.Exists(Left$(qq, 10)) Then c.Add Left$(qq, 10): Exit Function
        End If
    End If
    rakam = (Len(qq) >= 3 And Not (qq Like "*[!0-9]*"))
    sz = AKSORA_AKILLI_HAZIRLA(q)
    qn = Y_NORM(Trim$(q))
    For Each k In d.keys
        If rakam Then
            If InStr(1, CStr(k), qq, vbBinaryCompare) > 0 Then c.Add CStr(k)
        Else
            o = d(k)
            If IH_ESLES(CStr(o(2)), sz) Then
                c.Add CStr(k)
            ElseIf Len(qn) >= 3 Then
                If InStr(1, CStr(o(5)), qn, vbBinaryCompare) > 0 Then c.Add CStr(k)
            End If
        End If
    Next k
End Function

Private Function IH_DURUM(ByVal n As Double, ByVal own As Double, ByVal oth As Double, ByVal birim As String) As String
    If n > 0 Then
        If own >= n Then
            IH_DURUM = "KENDÝ DEPONDA VAR"
        ElseIf own + oth >= n Then
            IH_DURUM = "TRANSFERLE KARÞILANIR"
        ElseIf own + oth > 0 Then
            IH_DURUM = "KISMEN  •  eksik " & IH_MIKTAR(n - own - oth) & " " & IH_BIRIM_ADI(birim)
        Else
            IH_DURUM = "HÝÇBÝR ÝLDE YOK"
        End If
    ElseIf own > 0 Then
        IH_DURUM = "KENDÝ DEPONDA VAR"
    ElseIf oth > 0 Then
        IH_DURUM = "DÝÐER ÝLLERDE VAR"
    Else
        IH_DURUM = "HÝÇBÝR ÝLDE YOK"
    End If
End Function

Private Sub IH_RENK(ByVal du As String, ByRef zemin As Long, ByRef yazi As Long)
    Select Case Left$(du, 4)
        Case "KEND"
            zemin = RGB(219, 234, 254): yazi = RGB(30, 64, 175)
        Case "TRAN", "DÝÐE"
            zemin = RGB(220, 252, 231): yazi = RGB(21, 128, 61)
        Case "KISM"
            zemin = RGB(254, 243, 199): yazi = RGB(180, 83, 9)
        Case Else
            zemin = RGB(254, 226, 226): yazi = RGB(185, 28, 28)
    End Select
End Sub

' Eksik miktar icin oneri: satir sirasi -> alinacak miktar.
Private Function IH_ONERI(ByVal o As Variant, ByVal il As String, ByVal n As Double, ByVal own As Double) As Object
    Dim d As Object, c As Collection, k As Long, x As Variant, kalan As Double, sec As Long, en As Double, puan As Double
    Dim dIl As Object, al As Double, kul() As Boolean
    Set d = CreateObject("Scripting.Dictionary")
    Set IH_ONERI = d
    If n <= 0 Or own >= n Then Exit Function
    Set c = o(4): Set dIl = o(3)
    If c.Count = 0 Then Exit Function
    ReDim kul(1 To c.Count)
    kalan = n - own
    Do While kalan > 0.0005
        sec = 0: en = -1
        For k = 1 To c.Count
            If Not kul(k) Then
                x = c(k)
                If x(6) And CStr(x(0)) <> il Then
                    puan = IH_DS(dIl, CStr(x(0))) + CDbl(x(4)) / 1000000#
                    If InStr(Y_NORM(CStr(x(2))), "ATIL") > 0 Then puan = puan + 1E+12
                    If InStr(CStr(x(3)), "YENI") > 0 Then puan = puan + 100000000000#
                    If puan > en Then en = puan: sec = k
                End If
            End If
        Next k
        If sec = 0 Then Exit Do
        kul(sec) = True
        x = c(sec)
        al = CDbl(x(4))
        If al > kalan Then al = kalan
        d(sec) = al
        kalan = kalan - al
    Loop
End Function

Private Sub IH_MATRIS_EKLE(ByVal matris As Collection, ByVal no As Long, ByVal q As String, ByVal n As Double, ByVal mal As String, _
    ByVal o As Variant, ByRef iller() As String, ByVal du As String, ByVal enIyi As Boolean)
    Dim x(0 To 13) As Variant, t As Long, dIl As Object, oth As Double, m As Double
    Set dIl = o(3)
    x(0) = no: x(1) = q
    If n > 0 Then x(2) = n
    x(3) = mal: x(4) = o(0): x(5) = o(1)
    For t = 0 To 4
        m = IH_DS(dIl, iller(t))
        If t > 0 Then oth = oth + m
        If m > 0 Then x(6 + t) = m
    Next t
    If oth > 0 Then x(11) = oth
    x(12) = du: x(13) = enIyi
    matris.Add x
End Sub

' Depo satirlari: once onerilenler, sonra diger illerin kullanilabilir stogu, kendi ili, en sonda kullanilamayanlar.
Private Sub IH_DETAY_EKLE(ByVal detay As Collection, ByVal talep As Collection, ByVal no As Long, ByVal q As String, _
    ByVal mal As String, ByVal o As Variant, ByVal il As String, ByRef iller() As String, ByVal onr As Object, _
    ByVal alternatif As Boolean, ByVal tarihler As Object, ByRef nDet As Long)
    Dim c As Collection, k As Long, m As Long, x As Variant, anah() As String, sira() As Long, a As Long, b As Long, t As Long
    Dim y(0 To 13) As Variant, oneri As Double, bd As Double, s As Long, notu As String, renk As Long, tS As String
    Set c = o(4): m = c.Count
    If m = 0 Then Exit Sub
    ReDim anah(1 To m): ReDim sira(1 To m)
    For k = 1 To m
        x = c(k)
        oneri = 0
        If Not onr Is Nothing Then
            If onr.Exists(k) Then oneri = onr(k)
        End If
        s = IH_IL_SIRA(CStr(x(0)), iller)
        If oneri > 0 Then
            anah(k) = "0"
        ElseIf Not x(6) Then
            anah(k) = "3"
        ElseIf s = 0 Then
            anah(k) = "2"
        Else
            anah(k) = "1"
        End If
        anah(k) = anah(k) & s & Format$(99999999 - application.Min(99999999, Int(CDbl(x(4)))), "00000000")
        sira(k) = k
    Next k
    For a = 2 To m
        t = sira(a): tS = anah(t): b = a - 1
        Do While b >= 1
            If anah(sira(b)) <= tS Then Exit Do
            sira(b + 1) = sira(b): b = b - 1
        Loop
        sira(b + 1) = t
    Next a
    For a = 1 To m
        If nDet >= IH_MAKS_DETAY Then Exit For
        k = sira(a): x = c(k)
        oneri = 0
        If Not onr Is Nothing Then
            If onr.Exists(k) Then oneri = onr(k)
        End If
        s = IH_IL_SIRA(CStr(x(0)), iller)
        bd = 0
        If CDbl(x(4)) > 0 Then bd = CDbl(x(5)) / CDbl(x(4))
        renk = 0
        If oneri > 0 Then
            notu = "ÖNERÝLEN  •  " & IH_MIKTAR(oneri) & " " & IH_BIRIM_ADI(CStr(o(1))) & " isteyin": renk = 1
        ElseIf Not x(6) Then
            If InStr(Y_NORM(CStr(x(3))), "HURDA") > 0 Then notu = "Kullanýlamaz: hurda parti" Else notu = "Kullanýlamaz: hurda / demontaj / arýza / söküm deposu"
            renk = 3
        ElseIf s = 0 Then
            notu = "Kendi ilinde": renk = 2
        Else
            notu = "Alýnabilir"
        End If
        If x(6) Then
            If InStr(Y_NORM(CStr(x(2))), "ATIL") > 0 Then notu = notu & "  •  atýl stok (öncelikli)"
            If InStr(Y_NORM(CStr(x(3))), "CIKMA") > 0 Then
                notu = notu & "  •  çýkma malzeme"
                If renk = 0 Then renk = 4
            End If
        End If
        If alternatif Then
            notu = "Alternatif malzeme  •  " & notu
            If renk = 0 Then renk = 4
        End If
        y(0) = no
        y(1) = Y_IL_ADI(CStr(x(0))) & "  •  " & CStr(x(1)) & " " & CStr(x(2))
        y(2) = x(3): y(3) = mal: y(4) = o(0): y(5) = o(1): y(6) = x(4)
        y(7) = Empty: y(9) = Empty: y(10) = Empty
        If oneri > 0 Then y(7) = oneri: y(9) = Round(oneri * bd, 2)
        y(8) = Round(bd, 2)
        If tarihler.Exists(CStr(x(0))) Then
            If CDbl(tarihler(CStr(x(0)))) > 0 Then y(10) = CDbl(tarihler(CStr(x(0))))
        End If
        y(11) = x(7): y(12) = notu: y(13) = renk
        detay.Add y
        If oneri > 0 Then talep.Add Array(Y_IL_ADI(CStr(x(0))), CStr(x(1)) & " " & CStr(x(2)), x(7), mal, o(0), oneri, o(1), _
            Round(oneri * bd, 2), Y_IL_ADI(il), q)
        nDet = nDet + 1
    Next a
End Sub

' Ihtiyac satirinin kisa sonucu (nereden, ne kadar).
Private Function IH_OZET(ByVal o As Variant, ByVal il As String, ByRef iller() As String, ByVal onr As Object, _
    ByVal own As Double, ByVal oth As Double) As String
    Dim c As Collection, k As Variant, x As Variant, t As String, j As Long, dIl As Object, m As Double, b As String
    Set c = o(4): Set dIl = o(3): b = IH_BIRIM_ADI(CStr(o(1)))
    If onr.Count > 0 Then
        For Each k In onr.keys
            x = c(CLng(k))
            t = t & IIf(Len(t) > 0, ", ", "") & Y_IL_ADI(CStr(x(0))) & " " & CStr(x(1)) & ": " & IH_MIKTAR(CDbl(onr(k)))
        Next k
        t = "Ýsteyin  " & t & " " & b
        If own > 0 Then t = Y_IL_ADI(il) & " " & IH_MIKTAR(own) & " " & b & " var  •  " & t
    ElseIf own > 0 Then
        For j = 1 To c.Count
            x = c(j)
            If CStr(x(0)) = il And x(6) Then t = t & IIf(Len(t) > 0, ", ", "") & CStr(x(1)) & ": " & IH_MIKTAR(CDbl(x(4)))
        Next j
        t = Y_IL_ADI(il) & " " & IH_MIKTAR(own) & " " & b & "  (" & t & ")"
    ElseIf oth > 0 Then
        For j = 1 To 4
            m = IH_DS(dIl, iller(j))
            If m > 0 Then t = t & IIf(Len(t) > 0, ", ", "") & Y_IL_ADI(iller(j)) & " " & IH_MIKTAR(m)
        Next j
        t = "Diðer illerde " & IH_MIKTAR(oth) & " " & b & "  (" & t & ")"
    Else
        t = "Kullanýlabilir stok yok  •  satýn alma gerekir"
    End If
    IH_OZET = t
End Function

Private Sub IH_HESAPLA(ByVal il As String, ByVal giris As Variant, ByRef sonuc() As String, ByRef durum() As String, _
    ByVal matris As Collection, ByVal detay As Collection, ByVal talep As Collection, ByVal tarihler As Object, _
    ByRef iller() As String, ByRef kpi() As Long)
    Dim d As Object, i As Long, j As Long, q As String, n As Double, es As Collection, o As Variant, dIl As Object
    Dim m As Long, mx As Long, mal() As String, puan() As Double, own() As Double, oth() As Double, idx() As Long
    Dim a As Long, b As Long, t As Long, du As String, nDet As Long, onr As Object, bos As Object, qq As String
    Set d = IH_STOK(tarihler, False)
    For i = 1 To IH_KALEM
        q = Trim$(CStr(giris(i, 1)))
        If Len(q) > 0 Then
            kpi(1) = kpi(1) + 1
            n = 0
            If Not IsEmpty(giris(i, 2)) Then n = I_SAYI(giris(i, 2))
            If n < 0 Then n = 0
            Set es = IH_ESLESEN(d, q)
            m = es.Count
            If m = 0 Then
                durum(i) = "EÞLEÞEN MALZEME YOK"
                sonuc(i) = "Hiçbir ilin D depolarýnda eþleþen malzeme yok  •  kodu ya da adý kontrol edin (ör. 6161, nh00 63, 50 kva trafo)"
                kpi(4) = kpi(4) + 1
            Else
                ReDim mal(1 To m): ReDim puan(1 To m): ReDim own(1 To m): ReDim oth(1 To m): ReDim idx(1 To m)
                qq = Replace(q, " ", "")
                For j = 1 To m
                    mal(j) = CStr(es(j)): o = d(mal(j)): Set dIl = o(3)
                    own(j) = IH_DS(dIl, il)
                    oth(j) = 0
                    For t = 1 To 4
                        oth(j) = oth(j) + IH_DS(dIl, iller(t))
                    Next t
                    puan(j) = own(j) + oth(j)
                    If n > 0 Then
                        If own(j) >= n Then
                            puan(j) = puan(j) + 2E+15
                        ElseIf own(j) + oth(j) >= n Then
                            puan(j) = puan(j) + 1E+15
                        End If
                    End If
                    If StrComp(mal(j), qq, vbTextCompare) = 0 Then puan(j) = puan(j) + 4E+15
                    idx(j) = j
                Next j
                For a = 1 To m - 1
                    For b = a + 1 To m
                        If puan(idx(b)) > puan(idx(a)) Then t = idx(a): idx(a) = idx(b): idx(b) = t
                    Next b
                Next a
                ' Yalniz en uygun malzeme gosterilir (benzerleri listeyi kalabaliklastirmaz).
                mx = 1
                For a = 1 To mx
                    j = idx(a): o = d(mal(j))
                    du = IH_DURUM(n, own(j), oth(j), CStr(o(1)))
                    IH_MATRIS_EKLE matris, i, q, n, mal(j), o, iller, du, (a = 1)
                    If a = 1 Then durum(i) = du
                Next a
                j = idx(1): o = d(mal(j))
                Set onr = IH_ONERI(o, il, n, own(j))
                nDet = 0
                For a = 1 To mx
                    If a = 1 Then
                        IH_DETAY_EKLE detay, talep, i, q, mal(idx(a)), d(mal(idx(a))), il, iller, onr, False, tarihler, nDet
                    Else
                        IH_DETAY_EKLE detay, talep, i, q, mal(idx(a)), d(mal(idx(a))), il, iller, bos, True, tarihler, nDet
                    End If
                    If nDet >= IH_MAKS_DETAY Then Exit For
                Next a
                sonuc(i) = mal(j) & "  " & CStr(o(0)) & "  •  " & durum(i) & "  •  " & IH_OZET(o, il, iller, onr, own(j), oth(j))
                Select Case Left$(durum(i), 4)
                    Case "KEND": kpi(2) = kpi(2) + 1
                    Case "TRAN", "DÝÐE": kpi(3) = kpi(3) + 1
                    Case Else: kpi(4) = kpi(4) + 1
                End Select
            End If
        End If
    Next i
End Sub

Private Sub IH_CIZ(ByVal ws As Worksheet, ByVal il As String, ByVal giris As Variant, ByVal ara As Boolean)
    Dim s As Shape, w As Double, y As Double, kw As Double, bw As Double, i As Long, j As Long, r As Long, a1 As Long, n As Long
    Dim sonuc() As String, durum() As String, matris As Collection, detay As Collection, talep As Collection, tarihler As Object
    Dim iller() As String, kpi() As Long, x As Variant, veri() As Variant, ilv As Variant, bilgi As String, eski As Boolean
    Dim zemin As Long, yazi As Long, t As Double, sonR As Long
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO(IIf(Len(IH_DONUS()) > 0, "AKSORA_IHTIYAC_DON", "ANA_PANELE_DON"))
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | ÝHTÝYAÇ BUL  |  " & Y_IL_ADI(il) & " ihtiyacý, bütün illerin D depolarýnda"
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    Y_KOLONLAR ws, Array(40, 200, 80, 100, 250, 55, 95, 95, 95, 95, 95, 105, application.Max(150, w - 1305))
    ws.Range("BX20").Value2 = il
    ws.Range("BX21").Value2 = "1"
    Set matris = New Collection: Set detay = New Collection: Set talep = New Collection
    Set tarihler = CreateObject("Scripting.Dictionary")
    ReDim sonuc(1 To IH_KALEM): ReDim durum(1 To IH_KALEM): ReDim kpi(1 To 4)
    IH_ILLER il, iller
    If ara Then
        IH_HESAPLA il, giris, sonuc, durum, matris, detay, talep, tarihler, iller, kpi
    Else
        IH_STOK tarihler, True
    End If
    ' Kartlar
    ws.Range("BZ21").Value2 = kpi(1): ws.Range("BZ22").Value2 = kpi(2)
    ws.Range("BZ23").Value2 = kpi(3): ws.Range("BZ24").Value2 = kpi(4)
    ws.Range("BZ21:BZ24").NumberFormat = "#,##0"
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 30: ws.Rows(9).RowHeight = 18
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "ARANAN ÝHTÝYAÇ KALEMÝ", "$BZ$21", RGB(12, 45, 79)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "KENDÝ DEPOSUNDA VAR", "$BZ$22", RGB(35, 119, 204)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "DÝÐER ÝLLERDEN KARÞILANIR", "$BZ$23", RGB(39, 160, 94)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "EKSÝK / HÝÇBÝR ÝLDE YOK", "$BZ$24", RGB(220, 38, 38)
    ' Il secimi ve dugmeler
    y = ws.Rows(8).top + 1
    ws.Range("A8").Value2 = "ÝHTÝYACI OLAN ÝL"
    With ws.Range("A8").Font
        .Name = "Aptos": .Size = 9: .bold = True: .Color = RGB(12, 45, 79)
    End With
    ws.Range("A8").VerticalAlignment = xlCenter
    bw = 104: i = 0
    For Each ilv In ADM_ILLER()
        Set s = Y_DUGME(ws, "IH_IL_" & i, ATIL_IL_BUYUK(CStr(ilv)), 128 + i * (bw + 6), y, bw, 28, _
            IIf(CStr(ilv) = il, RGB(0, 125, 110), RGB(148, 163, 184)), "AKSORA_IHTIYAC_IL_SEC")
        s.AlternativeText = CStr(ilv)
        i = i + 1
    Next ilv
    Y_DUGME ws, "IH_EXCEL", "EXCEL'E AKTAR", w - 150, y, 150, 28, RGB(33, 115, 70), "AKSORA_IHTIYAC_EXCEL"
    Y_DUGME ws, "IH_TEMIZLE", "TEMÝZLE", w - 272, y, 110, 28, RGB(100, 116, 139), "AKSORA_IHTIYAC_TEMIZLE"
    Set s = Y_DUGME(ws, "IH_BUL", "BUL", w - 454, y, 170, 28, RGB(22, 163, 74), "AKSORA_IHTIYAC_BUL")
    s.TextFrame2.TextRange.Font.Size = 13
    ' Stok tarihleri
    bilgi = "Stok verisi (SAP gerekmez):  "
    For i = 0 To 4
        t = 0
        If tarihler.Exists(iller(i)) Then t = CDbl(tarihler(iller(i)))
        If t > 0 Then
            bilgi = bilgi & Y_IL_ADI(iller(i)) & " " & Format$(t, "dd.mm hh:nn") & "   "
            If Int(t) < Int(CDbl(Now)) Then eski = True
        Else
            bilgi = bilgi & Y_IL_ADI(iller(i)) & " veri yok   "
            eski = True
        End If
    Next i
    bilgi = bilgi & "•  Yalnýz YENÝ parti; hurda, demontaj, arýza ve söküm (DM) depolarý hariç (çýkma / bedelsiz: MALZEME ARAMA)"
    If AKSORA_SAPK_REZERV().Count > 0 Then bilgi = bilgi & "  •  Açýk rezervasyonlar düþüldü (MB25 " & SK_OKUMA_BILGI(SK_REZERV) & ")"
    If eski Then bilgi = ChrW(9888) & "  Bazý illerin stoðu bugün güncellenmedi   |   " & bilgi
    ws.Range("A9").Value2 = bilgi
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = Not eski: .bold = eski
        .Color = IIf(eski, RGB(185, 28, 28), RGB(100, 116, 139))
    End With
    ' 1) Ihtiyac listesi (yazilabilir)
    r = 11
    Y_BOLUM ws, r, "1) ÝHTÝYAÇ LÝSTESÝ  •  " & Y_IL_ADI(il), _
        "Kod, kodun bir bölümü ya da ad yazýn (ör. 6161, nh00 63, 50 kva trafo). Miktar isteðe baðlý. Sonra BUL.", 13
    ws.Rows(r).RowHeight = 30
    r = 12
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 13)), Array("#", "Ýhtiyaç (kod / ad)", "Miktar", _
        "Sonuç", "", "", "", "", "", "", "", "", "")
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 13)).Merge
    ws.Rows(r).RowHeight = 26
    a1 = IH_SATIR1
    sonR = a1 + IH_KALEM - 1
    ReDim veri(1 To IH_KALEM, 1 To 3)
    For i = 1 To IH_KALEM
        veri(i, 1) = i: veri(i, 2) = giris(i, 1): veri(i, 3) = giris(i, 2)
    Next i
    ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).NumberFormat = "@"
    ws.Range(ws.Cells(a1, 3), ws.Cells(sonR, 3)).NumberFormat = "General"
    ws.Range(ws.Cells(a1, 3), ws.Cells(sonR, 3)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 3)).Value2 = veri
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 13))
    ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 21
    ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).Font.Color = RGB(100, 116, 139)
    For i = 1 To IH_KALEM
        j = a1 + i - 1
        ws.Range(ws.Cells(j, 4), ws.Cells(j, 13)).Merge
        If Len(sonuc(i)) > 0 Then
            If Len(sonuc(i)) > 230 Then sonuc(i) = Left$(sonuc(i), 228) & ChrW(8230)
            ws.Cells(j, 4).Value2 = sonuc(i)
            IH_RENK durum(i), zemin, yazi
            ws.Cells(j, 4).Font.Color = yazi
            ws.Cells(j, 4).Font.bold = True
        End If
    Next i
    With ws.Range(ws.Cells(a1, 4), ws.Cells(sonR, 13))
        .ShrinkToFit = True: .IndentLevel = 1: .HorizontalAlignment = xlLeft
    End With
    With ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 3))
        .Locked = False
        .Interior.Color = RGB(255, 251, 235)
        .Font.bold = True: .Font.Size = 11
        With .Borders
            .LineStyle = xlContinuous: .Weight = xlHairline: .Color = RGB(230, 200, 120)
        End With
    End With
    ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).IndentLevel = 1
    r = sonR + 2
    If Not ara Then
        ws.Cells(r, 2).Value2 = "Ýhtiyaçlarý sarý alana yazýn ve BUL'a basýn. Sonuçta her ilin D depolarýndaki stok, depo bazýnda " & _
            "daðýlým ve eksik miktar için önerilen transfer çýkar."
        ws.Cells(r, 2).Font.Italic = True: ws.Cells(r, 2).Font.Color = RGB(100, 116, 139)
        r = r + 2
    End If
    ' 2) Illerdeki stok (matris)
    If matris.Count > 0 Then
        Y_BOLUM ws, r, "2) ÝLLERDEKÝ STOK  •  YENÝ parti, kullanýlabilir D depolarý", _
            "Boþ hücre: o ilde kullanýlabilir stok yok", 13
        ws.Rows(r).RowHeight = 30
        r = r + 1
        Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 13)), Array("#", "Ýhtiyaç", "Ýhtiyaç miktarý", "Malzeme", "Kýsa metin", "Birim", _
            ATIL_IL_BUYUK(iller(0)) & " (KENDÝ)", ATIL_IL_BUYUK(iller(1)), ATIL_IL_BUYUK(iller(2)), ATIL_IL_BUYUK(iller(3)), _
            ATIL_IL_BUYUK(iller(4)), "Diðer iller toplamý", "Durum")
        ws.Rows(r).RowHeight = 32
        a1 = r + 1
        n = matris.Count
        ReDim veri(1 To n, 1 To 13)
        i = 0
        For Each x In matris
            i = i + 1
            For j = 0 To 12
                veri(i, j + 1) = x(j)
            Next j
        Next x
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 4), ws.Cells(sonR, 6)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 13), ws.Cells(sonR, 13)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 13)).Value2 = veri
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 13))
        ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 22
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 4), ws.Cells(sonR, 4)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 6), ws.Cells(sonR, 6)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).ShrinkToFit = True
        ws.Range(ws.Cells(a1, 5), ws.Cells(sonR, 5)).ShrinkToFit = True
        i = 0
        For Each x In matris
            i = i + 1
            IH_MIKTAR_BICIM ws.Cells(a1 + i - 1, 3), CStr(x(5))
            IH_MIKTAR_BICIM ws.Range(ws.Cells(a1 + i - 1, 7), ws.Cells(a1 + i - 1, 12)), CStr(x(5))
            ' Giris tablosundaki miktar da ayni birimle yazilir.
            IH_MIKTAR_BICIM ws.Cells(IH_SATIR1 + CLng(x(0)) - 1, 3), CStr(x(5))
        Next x
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 12)).Font.bold = True
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 7)).Interior.Color = RGB(239, 246, 255)
        ws.Range(ws.Cells(a1, 12), ws.Cells(sonR, 12)).Font.Color = RGB(21, 128, 61)
        ws.Range(ws.Cells(a1, 13), ws.Cells(sonR, 13)).ShrinkToFit = True
        ws.Range(ws.Cells(a1, 13), ws.Cells(sonR, 13)).HorizontalAlignment = xlCenter
        i = 0
        For Each x In matris
            i = i + 1
            IH_RENK CStr(x(12)), zemin, yazi
            With ws.Cells(a1 + i - 1, 13)
                .Interior.Color = zemin: .Font.Color = yazi: .Font.bold = True
            End With
            If x(13) Then
                ws.Range(ws.Cells(a1 + i - 1, 4), ws.Cells(a1 + i - 1, 5)).Font.bold = True
            Else
                ws.Range(ws.Cells(a1 + i - 1, 2), ws.Cells(a1 + i - 1, 5)).Font.Color = RGB(100, 116, 139)
            End If
        Next x
        r = sonR + 2
    End If
    ' 3) Nereden alinir (depo bazinda)
    If detay.Count > 0 Then
        Y_BOLUM ws, r, "3) NEREDEN ALINIR  •  depo bazýnda stok ve önerilen transfer", _
            "Öneri: eksik miktar, önce atýl / YENÝ stoktan ve en çok stoðu olan ilden. Gönderen ilin kendi ihtiyacý teyit edilmeli.", 13
        ws.Rows(r).RowHeight = 30
        r = r + 1
        Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 13)), Array("#", "Ýl  •  Depo", "Parti", "Malzeme", "Kýsa metin", "Birim", _
            "Stokta", "Önerilen alým", "Birim deðer", "Önerilen tutar", "Stok tarihi", "Sistem", "Not")
        ws.Rows(r).RowHeight = 30
        a1 = r + 1
        n = detay.Count
        ReDim veri(1 To n, 1 To 13)
        i = 0
        For Each x In detay
            i = i + 1
            For j = 0 To 12
                veri(i, j + 1) = x(j)
            Next j
        Next x
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 6)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 12), ws.Cells(sonR, 13)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 13)).Value2 = veri
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 13))
        ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 21
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 3), ws.Cells(sonR, 4)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 6), ws.Cells(sonR, 6)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 11), ws.Cells(sonR, 12)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).ShrinkToFit = True
        ws.Range(ws.Cells(a1, 5), ws.Cells(sonR, 5)).ShrinkToFit = True
        ws.Range(ws.Cells(a1, 13), ws.Cells(sonR, 13)).ShrinkToFit = True
        i = 0
        For Each x In detay
            i = i + 1
            IH_MIKTAR_BICIM ws.Range(ws.Cells(a1 + i - 1, 7), ws.Cells(a1 + i - 1, 8)), CStr(x(5))
        Next x
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 8)).Font.bold = True
        ws.Range(ws.Cells(a1, 8), ws.Cells(sonR, 8)).Font.Color = RGB(21, 128, 61)
        ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 10)).NumberFormat = "#,##0.00 ""TL"""
        ws.Range(ws.Cells(a1, 10), ws.Cells(sonR, 10)).Font.bold = True
        ws.Range(ws.Cells(a1, 11), ws.Cells(sonR, 11)).NumberFormat = "dd.mm.yyyy hh:mm"
        i = 0
        For Each x In detay
            i = i + 1
            j = a1 + i - 1
            Select Case CLng(x(13))
                Case 1
                    ws.Cells(j, 13).Font.Color = RGB(21, 128, 61): ws.Cells(j, 13).Font.bold = True
                    ws.Range(ws.Cells(j, 1), ws.Cells(j, 13)).Interior.Color = RGB(240, 253, 244)
                Case 2
                    ws.Cells(j, 13).Font.Color = RGB(30, 64, 175)
                Case 3
                    ws.Range(ws.Cells(j, 1), ws.Cells(j, 13)).Font.Color = RGB(148, 163, 184)
                Case 4
                    ws.Cells(j, 13).Font.Color = RGB(180, 83, 9)
            End Select
        Next x
        ws.Range(ws.Cells(a1 - 1, 1), ws.Cells(sonR, 13)).AutoFilter
        r = sonR + 2
        If talep.Count > 0 Then
            t = 0
            For Each x In talep
                t = t + CDbl(x(7))
            Next x
            ws.Cells(r, 2).Value2 = "Önerilen transfer: " & talep.Count & " depo satýrý  •  " & AKSORA_SAYI_METNI(Round(t, 2), "#,##0.00") & _
                " TL deðerinde malzeme satýn alýnmadan karþýlanýr  •  EXCEL'E AKTAR: illere gönderilecek talep listesi"
            ws.Cells(r, 2).Font.bold = True: ws.Cells(r, 2).Font.Color = RGB(21, 128, 61)
            r = r + 1
        End If
    End If
    ws.Cells(r + 1, 1).Value2 = "Kendi deponda var: ihtiyaç kendi ilinizin kullanýlabilir D depolarýndan karþýlanýr.  Transferle karþýlanýr: eksik kýsým " & _
        "diðer illerden.  Kýsmen: bütün illerin stoðu yetmez, kalaný için satýn alma.  Çok sonuç çýkarsa aramayý daraltýn (kod ya da daha çok sözcük)."
    ws.Cells(r + 1, 1).Font.Size = 9: ws.Cells(r + 1, 1).Font.Color = RGB(71, 85, 105)
    Y_FILIGRAN ws
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Sub

' Excel: illere gonderilecek talep listesi + illerdeki stok + depo bazinda stok.
Public Sub AKSORA_IHTIYAC_EXCEL()
    Dim ws As Worksheet, il As String, giris As Variant, sonuc() As String, durum() As String, matris As Collection, detay As Collection
    Dim talep As Collection, tarihler As Object, iller() As String, kpi() As Long, wb As Workbook, ac As Boolean, ev As Boolean
    Dim veri() As Variant, x As Variant, n As Long, i As Long, j As Long, sayfa As Long, yol As String, no As Long, metin As String, t As Double
    Set ws = ADM_WS(IH_SAYFA)
    If ws Is Nothing Then Exit Sub
    il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = "ARTVIN"
    giris = IH_GIRIS_OKU(ws)
    AKSORA_DONUS_KAYDET True
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÝHTÝYAÇ BUL", "Excel hazýrlanýyor...", 0.1)
    ev = application.EnableEvents
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    Set matris = New Collection: Set detay = New Collection: Set talep = New Collection
    Set tarihler = CreateObject("Scripting.Dictionary")
    ReDim sonuc(1 To IH_KALEM): ReDim durum(1 To IH_KALEM): ReDim kpi(1 To 4)
    IH_ILLER il, iller
    IH_HESAPLA il, giris, sonuc, durum, matris, detay, talep, tarihler, iller, kpi
    If matris.Count = 0 Then
        application.EnableEvents = ev: application.ScreenUpdating = True
        If ac Then AKSORA_BEKLE_KAPAT
        MsgBox "Aktarýlacak sonuç yok: ihtiyaç listesine malzeme yazýp BUL'a basýn.", vbInformation, "AKSORA"
        Exit Sub
    End If
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    If talep.Count > 0 Then
        sayfa = sayfa + 1
        n = talep.Count: t = 0
        ReDim veri(1 To n, 1 To 10)
        i = 0
        For Each x In talep
            i = i + 1
            For j = 0 To 9
                veri(i, j + 1) = x(j)
            Next j
            t = t + CDbl(x(7))
        Next x
        AKSORA_EXCEL_SAYFA wb.Worksheets(sayfa), Array("Nereden (il)", "Depo", "Sistem", "Malzeme", "Kýsa metin", "Miktar", "Birim", _
            "Tutar (TL)", "Nereye (il)", "Ýhtiyaç"), veri, n, Array(13, 28, 8, 13, 42, 11, 7, 16, 13, 30), _
            Array("@", "@", "@", "0", "@", "General", "@", "#,##0.00 ""TL""", "@", "@"), _
            Array(xlCenter, xlLeft, xlCenter, xlCenter, xlLeft, xlRight, xlCenter, xlRight, xlCenter, xlLeft), _
            "ÝHTÝYAÇ BUL  |  " & Y_IL_ADI(il) & " için talep listesi  |  " & AKSORA_SAYI_METNI(Round(t, 2), "#,##0.00") & " TL", _
            "Gönderen ilin kendi ihtiyacý teyit edilmeli", "Talep Listesi", Empty
        For i = 1 To n
            IH_MIKTAR_BICIM wb.Worksheets(sayfa).Cells(i + 4, 6), CStr(veri(i, 7))
        Next i
    End If
    sayfa = sayfa + 1
    If sayfa > wb.Worksheets.Count Then wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    n = matris.Count
    ReDim veri(1 To n, 1 To 13)
    i = 0
    For Each x In matris
        i = i + 1
        For j = 0 To 12
            veri(i, j + 1) = x(j)
        Next j
    Next x
    AKSORA_EXCEL_SAYFA wb.Worksheets(sayfa), Array("#", "Ýhtiyaç", "Ýhtiyaç miktarý", "Malzeme", "Kýsa metin", "Birim", _
        Y_IL_ADI(iller(0)) & " (kendi)", Y_IL_ADI(iller(1)), Y_IL_ADI(iller(2)), Y_IL_ADI(iller(3)), Y_IL_ADI(iller(4)), _
        "Diðer iller toplamý", "Durum"), veri, n, Array(5, 24, 11, 13, 42, 7, 13, 12, 12, 12, 12, 13, 30), _
        Array("General", "@", "General", "0", "@", "@", "General", "General", "General", "General", "General", "General", "@"), _
        Array(xlCenter, xlLeft, xlRight, xlCenter, xlLeft, xlCenter, xlRight, xlRight, xlRight, xlRight, xlRight, xlRight, xlLeft), _
        "ÝHTÝYAÇ BUL  |  " & Y_IL_ADI(il) & "  |  illerdeki kullanýlabilir D depo stoðu", _
        "Hurda, demontaj, arýza ve söküm depolarý hariç", "Ýllerdeki Stok", Empty
    For i = 1 To n
        IH_MIKTAR_BICIM wb.Worksheets(sayfa).Cells(i + 4, 3), CStr(veri(i, 6))
        IH_MIKTAR_BICIM wb.Worksheets(sayfa).Range(wb.Worksheets(sayfa).Cells(i + 4, 7), wb.Worksheets(sayfa).Cells(i + 4, 12)), CStr(veri(i, 6))
    Next i
    sayfa = sayfa + 1
    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    n = detay.Count
    ReDim veri(1 To n, 1 To 13)
    i = 0
    For Each x In detay
        i = i + 1
        For j = 0 To 12
            veri(i, j + 1) = x(j)
        Next j
    Next x
    AKSORA_EXCEL_SAYFA wb.Worksheets(sayfa), Array("#", "Ýl / Depo", "Parti", "Malzeme", "Kýsa metin", "Birim", "Stokta", _
        "Önerilen alým", "Birim deðer (TL)", "Önerilen tutar (TL)", "Stok tarihi", "Sistem", "Not"), veri, n, _
        Array(5, 34, 12, 13, 42, 7, 11, 13, 15, 16, 16, 8, 40), _
        Array("General", "@", "@", "0", "@", "@", "General", "General", "#,##0.00 ""TL""", "#,##0.00 ""TL""", "dd.mm.yyyy hh:mm", "@", "@"), _
        Array(xlCenter, xlLeft, xlCenter, xlCenter, xlLeft, xlCenter, xlRight, xlRight, xlRight, xlRight, xlCenter, xlCenter, xlLeft), _
        "ÝHTÝYAÇ BUL  |  " & Y_IL_ADI(il) & "  |  depo bazýnda stok", "Bütün illerin D depolarý", "Depo Bazýnda", Empty
    For i = 1 To n
        IH_MIKTAR_BICIM wb.Worksheets(sayfa).Range(wb.Worksheets(sayfa).Cells(i + 4, 7), wb.Worksheets(sayfa).Cells(i + 4, 8)), CStr(veri(i, 6))
    Next i
    wb.Worksheets(1).Activate
    yol = AKSORA_EXCEL_BITIR(wb, AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("Ýhtiyaç Bul - " & Y_IL_ADI(il) & " - " & Format$(Date, "dd.mm.yyyy")) & ".xlsx", False)
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(yol) > 0 Then application.StatusBar = "Masaüstüne kaydedildi: " & yol
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ThisWorkbook.Activate
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "Ýhtiyaç listesi Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

' ATIL STOK: atil ve atila yaklasan (6 ay / 3 ay kaldi) butun malzemeler Excel'e: tum iller + her il ayri sayfa
' (once diger iller, en sonda kendi ili). Il kendisi incelesin diye transfer onerisi de yazilir.
Public Sub AKSORA_ATIL_EXCEL()
    Dim c As Collection, bilgi As Variant, x As Variant, wb As Workbook, ac As Boolean, ev As Boolean, no As Long, metin As String
    Dim satir() As Variant, anah() As String, idx() As Long, n As Long, i As Long, j As Long, sayfa As Long, kendi As String
    Dim iller As Collection, il As Variant, veri() As Variant, m As Long, top As Double, yol As String, ws As Worksheet, k As Long
    Dim isD As Object, o As Variant, ik As String, topAt As Double
    If AKSORA_V11_MESGUL Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    AKSORA_DONUS_KAYDET True
    ac = AKSORA_BEKLE_AC("AKSORA  |  ATIL STOK", "Atýl stok listesi Excel'e hazýrlanýyor...", 0.1)
    ev = application.EnableEvents
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    AN_ONB_AC
    Set c = ATIL_HESAPLA(bilgi)
    ' Ne yapilmali (ATIL STOK sayfasindaki NE YAPILMALI ile ayni hesap): il|sistem|malzeme -> eylemler
    Set isD = CreateObject("Scripting.Dictionary"): isD.CompareMode = vbTextCompare
    For Each o In ATIL_ISLEM_HESAPLA(c, "TUM")
        ik = CStr(o(13)) & "|" & CStr(o(2)) & "|" & CStr(o(3))
        isD(ik) = IIf(isD.Exists(ik), isD(ik) & "  •  ", "") & CStr(o(9)) & " " & ADM_ADET(o(6)) & " " & CStr(o(8)) & ": " & CStr(o(12))
    Next o
    AN_ONB_KAPAT
    For Each x In c
        If x(10) >= 1 Then n = n + 1
    Next x
    If n = 0 Then
        application.EnableEvents = ev: application.ScreenUpdating = True
        If ac Then AKSORA_BEKLE_KAPAT
        MsgBox "Atýl ya da atýla yaklaþan malzeme yok (önce SAP'DEN OKU (MB51)).", vbInformation, "AKSORA"
        Exit Sub
    End If
    ReDim satir(1 To n): ReDim anah(1 To n): ReDim idx(1 To n)
    For Each x In c
        If x(10) >= 1 Then
            i = i + 1: satir(i) = x: idx(i) = i
            anah(i) = CStr(x(0)) & "|" & CStr(9 - x(10)) & Format$(999999999999# - Round(x(22), 0), "000000000000") & CStr(x(3))
        End If
    Next x
    Y_SIRALA anah, idx, 1, n
    kendi = vbNullString
    kendi = AKSORA_AKTIF_IL()
    Set iller = New Collection
    iller.Add "TUM"
    For Each il In ADM_ILLER()
        If CStr(il) <> kendi Then iller.Add CStr(il)
    Next il
    If Len(kendi) > 0 Then iller.Add kendi
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    For Each il In iller
        m = 0: top = 0: topAt = 0
        For i = 1 To n
            x = satir(idx(i))
            If il = "TUM" Or CStr(x(0)) = il Then
                m = m + 1: top = top + Round(x(22), 2)
                If IsArray(x(19)) Then topAt = topAt + x(19)(3)
            End If
        Next i
        If m > 0 Then
            sayfa = sayfa + 1
            If sayfa > wb.Worksheets.Count Then wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
            Set ws = wb.Worksheets(sayfa)
            ReDim veri(1 To m, 1 To 17)
            j = 0
            For i = 1 To n
                x = satir(idx(i))
                If il = "TUM" Or CStr(x(0)) = il Then
                    j = j + 1
                    veri(j, 1) = Y_IL_ADI(CStr(x(0))): veri(j, 2) = x(1): veri(j, 3) = CStr(x(3)): veri(j, 4) = x(4)
                    veri(j, 5) = x(5): veri(j, 6) = ATIL_DEPO_METIN(x(15)): veri(j, 7) = x(6): veri(j, 8) = x(7)
                    ' Durum bazli (sayfa kartlariyla ayni): yalniz Durum basamaginin miktari ve degeri; genc kalan kisim ayri sutunda.
                    veri(j, 9) = Round(x(20)(CLng(x(10))), 3)
                    veri(j, 13 - CLng(x(10))) = CDbl(x(19)(CLng(x(10))))
                    If ATIL_GENC_DEGER(x) > 0.0000001 Then veri(j, 13) = ATIL_GENC_DEGER(x)
                    veri(j, 14) = CStr(x(9)) & IIf(Len(CStr(x(11))) > 0, "  •  " & CStr(x(11)), "")
                    veri(j, 15) = ATIL_DURUM_ADI(CLng(x(10)))
                    ik = CStr(x(0)) & "|" & CStr(x(1)) & "|" & CStr(x(3))
                    If isD.Exists(ik) Then veri(j, 16) = isD(ik) Else veri(j, 16) = vbNullString
                    veri(j, 17) = Mid$(ATIL_GENC_METIN(x), 6)
                End If
            Next i
            AKSORA_EXCEL_SAYFA ws, Array("Ýl", "Sistem", "Malzeme", "Taným", "Kategori", "Depolar (adet)", "Stok", "Birim", _
                "Durum miktarý", "Atýl deðer (TL)", "3 ay kaldý deðer (TL)", "6 ay kaldý deðer (TL)", _
                "Genç kalan kýsým deðeri (TL, kartlara girmez)", "Riskli giriþ  •  gün sayacý", "Durum", "Ne yapýlmalý (ATIL STOK sayfasýyla ayný)", _
                "Genç kalan kýsým"), veri, m, _
                Array(11, 7, 12, 36, 10, 26, 10, 6, 11, 16, 15, 15, 15, 26, 12, 64, 34), _
                Array("@", "@", "0", "@", "@", "@", "General", "@", "General", "#,##0.00 ""TL""", "#,##0.00 ""TL""", "#,##0.00 ""TL""", _
                    "#,##0.00 ""TL""", "@", "@", "@", "@"), _
                Array(xlCenter, xlCenter, xlCenter, xlLeft, xlCenter, xlLeft, xlRight, xlCenter, xlRight, xlRight, xlRight, xlRight, xlRight, _
                    xlLeft, xlCenter, xlLeft, xlLeft), _
                "ATIL STOK  |  " & IIf(il = "TUM", "Tüm iller", Y_IL_ADI(CStr(il))) & "  |  " & m & " kalem  |  atýl deðer " & _
                    AKSORA_SAYI_METNI(Round(topAt, 2), "#,##0.00") & " TL", _
                "Durum = stoðun en yaþlý kýsmý (atýl 24 ay+, 3 ay kaldý 21-24, 6 ay kaldý 18-21); deðer sütunlarý yalnýz o kýsým: toplamlar ATIL STOK kartlarýyla ayný  •  D, K ve yüklenici depolarý", _
                IIf(il = "TUM", "Tüm Ýller", Y_IL_ADI(CStr(il)) & IIf(CStr(il) = kendi, " (kendi)", "")), Empty
            AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(5, 7), ws.Cells(m + 4, 7))
            AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(5, 9), ws.Cells(m + 4, 9))
            ws.Range(ws.Cells(5, 13), ws.Cells(m + 4, 13)).Font.Color = RGB(100, 116, 139)
            For k = 1 To m
                Select Case CStr(veri(k, 15))
                    Case "ATIL": ws.Cells(k + 4, 15).Interior.Color = RGB(220, 38, 38): ws.Cells(k + 4, 15).Font.Color = vbWhite
                    Case "3 AY KALDI": ws.Cells(k + 4, 15).Interior.Color = RGB(253, 186, 116)
                    Case "6 AY KALDI": ws.Cells(k + 4, 15).Interior.Color = RGB(254, 240, 138)
                End Select
            Next k
            ws.Range(ws.Cells(5, 15), ws.Cells(m + 4, 15)).Font.bold = True
            ws.Range(ws.Cells(5, 9), ws.Cells(m + 4, 10)).Font.bold = True
            ws.Range(ws.Cells(5, 16), ws.Cells(m + 4, 16)).WrapText = True
        End If
    Next il
    wb.Worksheets(1).Activate
    yol = AKSORA_EXCEL_BITIR(wb, AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("Atýl Stok - Tüm Ýller - " & Format$(Date, "dd.mm.yyyy")) & ".xlsx", False)
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(yol) > 0 Then application.StatusBar = "Masaüstüne kaydedildi: " & yol
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    AN_ONB_KAPAT
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ThisWorkbook.Activate
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "Atýl stok Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

'---------- SAP KONTROL: yoldaki stok (MB5T), acik rezervasyonlar (MB25), malzeme veri kalitesi ----------
' SAP'ye kayit atilmaz; yalniz okunur. Okunan listeler gizli sayfalarda saklanir (_SAPK_YOLDA, _SAPK_REZERV).
'   yolda satiri : Array(0 sistem, 1 alan UY, 2 gonderen UY, 3 malzeme, 4 tanim, 5 miktar, 6 birim, 7 deger, 8 belge, 9 tarih)
'   rezerv satiri: Array(0 sistem, 1 UY, 2 depo, 3 malzeme, 4 tanim, 5 acik miktar, 6 birim, 7 ihtiyac tarihi, 8 rezervasyon, 9 alici)

Public Function AKSORA_SAPK_SAYFA(ByVal sh As Object) As Boolean
    If Not TypeOf sh Is Worksheet Then Exit Function
    If sh.Name <> SK_SAYFA Then Exit Function
    AKSORA_SAPK_SAYFA = (CStr(sh.Range("BX1").Value2) = SK_ETIKET)
End Function

Public Sub AKSORA_SAPK_AC()
    SK_CALISTIR vbNullString
End Sub

Public Sub AKSORA_SAPK_IL_SEC()
    Dim il As String
    On Error Resume Next
    il = ThisWorkbook.Worksheets(SK_SAYFA).Shapes(CStr(application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(il) = 0 Then il = "TUM"
    SK_CALISTIR il
End Sub

Private Sub SK_CALISTIR(ByVal il As String)
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  SAP KONTROL", "Yoldaki stok, rezervasyonlar ve malzeme verisi hazýrlanýyor...")
    On Error GoTo son
    SK_GOSTER il
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "SAP kontrol sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Sub SK_GOSTER(ByVal il As String)
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String
    ev = application.EnableEvents: hesap = application.Calculation
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    Set ws = AN_SAYFA_KUR(SK_SAYFA, SK_ETIKET, TR_SAYFA)
    If Len(il) = 0 Then il = CStr(ws.Range("BX20").Value2)
    If Len(il) = 0 Then il = "TUM"
    SK_CIZ ws, il
    ws.Visible = xlSheetVisible
    mYonlendirme = True
    ws.Select Replace:=True
    mYonlendirme = False
    AKSORA_YATIRIM_GORUNUM ws
Cikis:
    On Error Resume Next
    mYonlendirme = False
    application.DisplayAlerts = True
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "SK_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

'--- SAP okuma
Public Sub AKSORA_SAPK_OKU()
    Dim ac As Boolean, sis As Variant, ses As Object, h As String, uy() As String, il As Variant, i As Long
    Dim yolda As Collection, rez As Collection, hatalar As String, c As Collection, ev As Boolean, x As Variant
    If AKSORA_V11_MESGUL Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    If MsgBox("SAP'den okunacak (yalnýz okuma, kayýt atýlmaz):" & vbCrLf & vbCrLf & _
        "•  MB5T  –  iller arasý yoldaki stok" & vbCrLf & "•  MB25  –  açýk rezervasyonlar" & vbCrLf & vbCrLf & _
        "CDP ve EPP SAP oturumlarý açýk olmalý. Devam edilsin mi?", vbQuestion + vbYesNo, "AKSORA | SAP KONTROL") <> vbYes Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  SAP KONTROL", "SAP oturumu aranýyor...", 0.03)
    ev = application.EnableEvents
    application.EnableEvents = False: application.ScreenUpdating = False
    Set yolda = New Collection: Set rez = New Collection
    For Each sis In Array("CDP", "EPP")
        i = i + 1
        h = vbNullString
        Set ses = Nothing
        On Error Resume Next
        Set ses = SAP_SESSION_AL(CStr(sis), h)
        On Error GoTo 0
        If ses Is Nothing Then
            hatalar = hatalar & vbCrLf & sis & ": SAP oturumu bulunamadý " & h
        Else
            ReDim uy(0 To 4)
            Dim j As Long: j = 0
            For Each il In ADM_ILLER()
                uy(j) = AKSORA_IL_TESIS(CStr(il), CStr(sis)): j = j + 1
            Next il
            AKSORA_BEKLE_ILERLE 0.05 + 0.45 * (i - 1), sis & "  •  MB5T yoldaki stok okunuyor..."
            h = vbNullString
            Set c = SK_MB5T(ses, CStr(sis), uy, h)
            If Len(h) > 0 Then hatalar = hatalar & vbCrLf & sis & " MB5T: " & h
            If Not c Is Nothing Then
                For Each x In c: yolda.Add x: Next x
            End If
            AKSORA_BEKLE_ILERLE 0.25 + 0.45 * (i - 1), sis & "  •  MB25 açýk rezervasyonlar okunuyor..."
            h = vbNullString
            Set c = SK_MB25(ses, CStr(sis), uy, h)
            If Len(h) > 0 Then hatalar = hatalar & vbCrLf & sis & " MB25: " & h
            If Not c Is Nothing Then
                For Each x In c: rez.Add x: Next x
            End If
        End If
    Next sis
    AKSORA_BEKLE_ILERLE 0.95, "Kaydediliyor..."
    On Error Resume Next
    SK_KAYDET SK_YOLDA, yolda, 10, hatalar
    SK_KAYDET SK_REZERV, rez, 10, hatalar
    mSkRezerv = Empty
    On Error GoTo 0
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(hatalar) > 0 Then
        MsgBox "SAP okumasý tamamlandý; bazý adýmlar okunamadý:" & hatalar & vbCrLf & vbCrLf & _
            "Okunanlar kaydedildi. Ayrýntý: AKSORA_SAP_TESHIS.txt", vbExclamation, "AKSORA | SAP KONTROL"
    End If
    SK_CALISTIR vbNullString
End Sub

' Secim ekraninda alanin adi (ornek WERKS, S_WERKS, RM_WERKS): adi "...<anahtar>-LOW" ile biten giris alani; alanlar
' kutu / alt ekran icinde olabilir (ic ice aranir). Bulunamazsa ekrandaki giris alanlarinin adlari teshise yazilir.
Private Function SK_ALAN(ByVal ses As Object, ByVal anahtar As String, Optional ByVal haric As String, Optional ByVal etiket As String) As String
    Dim usr As Object, adlar As String, k As Variant
    ' Bilinen adlar once dogrudan denenir.
    For Each k In Array(anahtar, "S_" & anahtar, "SO_" & anahtar, "P_" & anahtar, "RM_" & anahtar)
        If Not ses.FindById("wnd[0]/usr/ctxt" & k & "-LOW", False) Is Nothing Then SK_ALAN = CStr(k): Exit Function
    Next k
    On Error Resume Next
    Set usr = ses.FindById("wnd[0]/usr")
    On Error GoTo 0
    If usr Is Nothing Then Exit Function
    SK_ALAN = SK_ALAN_ARA(usr, UCase$(anahtar), UCase$(haric), adlar, 0)
    If Len(SK_ALAN) = 0 Then AKSORA_SAP_TESHIS_YAZ "SAP kontrol " & etiket & " | " & anahtar & " alaný yok. Ekrandaki alanlar: " & Left$(adlar, 1500) & " | " & SK_EKRAN(ses)
End Function

' Ekran bilgisi (teshis): islem kodu, pencere basligi, durum cubugu, acik SAP penceresi.
Private Function SK_EKRAN(ByVal ses As Object) As String
    Dim t As String, p As Object
    On Error Resume Next
    t = "iþlem: " & ses.Info.Transaction & "  |  program: " & ses.Info.Program & "  |  baþlýk: " & ses.FindById("wnd[0]").Text & "  |  " & ATIL_SBAR(ses)
    Set p = ses.FindById("wnd[1]", False)
    If Not p Is Nothing Then
        Dim pt As String
        pt = p.Text
        ATIL_METIN_TOPLA p, pt, 0
        t = t & "  |  SAP penceresi: " & Left$(pt, 300)
    End If
    SK_EKRAN = t
End Function

' Islem acilir; SAP penceresi (yetki / islem yok) cikarsa metni hata olarak doner.
Private Function SK_ISLEM_AC(ByVal ses As Object, ByVal tx As String, ByVal etiket As String) As String
    Dim p As Object, t As String
    On Error Resume Next
    ses.FindById("wnd[0]/tbar[0]/okcd").Text = "/n" & tx
    ses.FindById("wnd[0]").SendVKey 0
    If Err.Number <> 0 Then Err.Clear: ses.StartTransaction tx
    On Error GoTo 0
    ATIL_BEKLE ses
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol " & etiket & " | açýldý: " & SK_EKRAN(ses)
    Set p = ses.FindById("wnd[1]", False)
    If Not p Is Nothing Then
        On Error Resume Next
        t = p.Text
        ATIL_METIN_TOPLA p, t, 0
        p.SendVKey 0: ATIL_BEKLE ses
        On Error GoTo 0
        SK_ISLEM_AC = "SAP penceresi: " & Trim$(Left$(t, 200))
        Exit Function
    End If
    t = ATIL_SBAR(ses)
    If InStr(t, "[E]") > 0 Or InStr(t, "[A]") > 0 Then SK_ISLEM_AC = "SAP: " & Trim$(t)
End Function

Private Function SK_ALAN_ARA(ByVal o As Object, ByVal anahtar As String, ByVal haric As String, ByRef adlar As String, ByVal derinlik As Long) As String
    Dim i As Long, n As Long, c As Object, ad As String, t As String
    If derinlik > 8 Then Exit Function
    On Error Resume Next
    n = -1: n = o.Children.Count
    For i = 0 To n - 1
        Set c = Nothing: Set c = o.Children(i)
        If Not c Is Nothing Then
            ad = vbNullString: ad = UCase$(c.Name): t = vbNullString: t = c.Type
            If t = "GuiCTextField" Or t = "GuiTextField" Then
                If Len(adlar) < 1500 Then adlar = adlar & IIf(Len(adlar) > 0, ", ", "") & c.Name
                If Right$(ad, Len(anahtar) + 4) = anahtar & "-LOW" Then
                    If Len(haric) = 0 Or InStr(ad, haric) = 0 Then SK_ALAN_ARA = Left$(c.Name, Len(c.Name) - 4): Exit Function
                End If
            End If
            If c.ContainerType Then
                SK_ALAN_ARA = SK_ALAN_ARA(c, anahtar, haric, adlar, derinlik + 1)
                If Len(SK_ALAN_ARA) > 0 Then Exit Function
            End If
        End If
    Next i
End Function

' Coklu secim (5 ilin uretim yerleri): MB51 ile ayni yol (secim ekrani kimlikleri duz: wnd[0]/usr/btn%_<alan>_%_APP_%-VALU_PUSH).
' MB5T: "Alan uretim yeri" (WERKS), MB25: "Uretim yeri" (WERKS). Diger alanlar SAP varsayilaninda kalir (MB25: Acik rezervasyonlar).
Private Sub SK_COKLU(ByVal ses As Object, ByVal alan As String, ByRef uy() As String)
    ATIL_COKLU_PANO ses, alan, uy
End Sub

Private Function SK_BUL(ByVal o As Object, ByVal ad As String, ByVal derinlik As Long) As Object
    Dim i As Long, n As Long, c As Object
    If derinlik > 8 Or o Is Nothing Then Exit Function
    On Error Resume Next
    n = -1: n = o.Children.Count
    For i = 0 To n - 1
        Set c = Nothing: Set c = o.Children(i)
        If Not c Is Nothing Then
            If UCase$(c.Name) = ad Then Set SK_BUL = c: Exit Function
            If c.ContainerType Then
                Set SK_BUL = SK_BUL(c, ad, derinlik + 1)
                If Not SK_BUL Is Nothing Then Exit Function
            End If
        End If
    Next i
End Function

' Calistir (F8), bos sonuc / SAP penceresi kontrolu, ALV tablosu metin olarak. Bos ise Empty.
Private Function SK_CALISTIR_AL(ByVal ses As Object, ByVal etiket As String, ByRef hata As String) As Variant
    Dim pop As Object, t As String, alv As Object
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press
    ATIL_BEKLE ses
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol " & etiket & " | " & ATIL_SBAR(ses)
    Set pop = ses.FindById("wnd[1]", False)
    If Not pop Is Nothing Then
        t = vbNullString
        On Error Resume Next
        t = pop.Text
        On Error GoTo 0
        ATIL_METIN_TOPLA pop, t, 0
        AKSORA_SAP_TESHIS_YAZ "SAP kontrol " & etiket & " | SAP penceresi: " & t
        On Error Resume Next
        pop.SendVKey 0: ATIL_BEKLE ses
        On Error GoTo 0
        If Not ATIL_BOS_MESAJ(t) Then hata = "SAP penceresi: " & Trim$(Left$(t, 150))
        Exit Function
    End If
    Set alv = SA_GRID_BUL(ses)
    If alv Is Nothing Then
        t = ATIL_SBAR(ses)
        If Not ATIL_BOS_MESAJ(t) Then hata = "liste ALV tablosu olarak açýlmadý (" & Trim$(t) & ")"
        Exit Function
    End If
    SK_CALISTIR_AL = AKSORA_ALV_METIN_AL(ses, alv, etiket)
    If Not IsArray(SK_CALISTIR_AL) Then hata = "liste okunamadý (yerel dosya)"
End Function

Private Function SK_BASLIK(ByVal v As Variant) As Long
    Dim r As Long, c As Long, a As String
    For r = 1 To application.Min(UBound(v, 1), 40)
        For c = 1 To UBound(v, 2)
            a = Y_NORM(CStr(v(r, c)))
            If a = "MALZEME" Or a = "MATERIAL" Then SK_BASLIK = r: Exit Function
        Next c
    Next r
End Function

' Basligi anahtarlardan birini iceren (haric kelimeleri icermeyen) ilk sutun; tam esitlik once.
Private Function SK_KOL(ByVal v As Variant, ByVal h As Long, ByVal anahtar As Variant, Optional ByVal haric As Variant) As Long
    Dim c As Long, a As String, k As Variant, z As Variant, ok As Boolean, tur As Long
    For tur = 1 To 2
        For c = 1 To UBound(v, 2)
            a = Y_NORM(CStr(v(h, c)))
            For Each k In anahtar
                If (tur = 1 And a = CStr(k)) Or (tur = 2 And InStr(a, CStr(k)) > 0) Then
                    ok = True
                    If IsArray(haric) Then
                        For Each z In haric
                            If InStr(a, CStr(z)) > 0 Then ok = False
                        Next z
                    End If
                    If ok Then SK_KOL = c: Exit Function
                End If
            Next k
        Next c
    Next tur
End Function

Private Function SK_HB(ByVal v As Variant, ByVal h As Long) As String
    Dim c As Long
    For c = 1 To UBound(v, 2): SK_HB = SK_HB & " | " & CStr(v(h, c)): Next c
End Function

Private Function SK_SAYI(ByVal v As Variant) As Double
    Dim x As Double
    If ATIL_SAYI_DENE(v, x) Then SK_SAYI = x
End Function

Private Function SK_MB5T(ByVal ses As Object, ByVal sis As String, ByRef uy() As String, ByRef hata As String) As Collection
    Dim c As Collection, alan As String, v As Variant, h As Long, r As Long
    Dim cM As Long, cA As Long, cG As Long, cQ As Long, cB As Long, cV As Long, cD As Long, cT As Long, cN As Long, q As Double
    Set c = New Collection
    Set SK_MB5T = c
    On Error GoTo Hata
    hata = SK_ISLEM_AC(ses, "MB5T", "MB5T_" & sis)
    If Len(hata) > 0 Then Exit Function
    alan = SK_ALAN(ses, "WERKS", "RESWK", "MB5T_" & sis)
    If Len(alan) = 0 Then hata = "seçim ekranýnda üretim yeri alaný bulunamadý (alan adlarý teþhiste)": Exit Function
    SK_COKLU ses, alan, uy
    v = SK_CALISTIR_AL(ses, "MB5T_" & sis, hata)
    If Not IsArray(v) Then Exit Function
    h = SK_BASLIK(v)
    If h = 0 Then hata = "listede 'Malzeme' sütunu yok": Exit Function
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol MB5T " & sis & " | baþlýk" & SK_HB(v, h)
    cM = SK_KOL(v, h, Array("MALZEME", "MATERIAL"))
    cG = SK_KOL(v, h, Array("SAGLAYAN", "GONDEREN", "SUPPLYING", "SAG.UY", "SAGLAYAN UY", "TEDARIK EDEN"))
    cA = SK_KOL(v, h, Array("UY", "URETIM YERI", "URETIM YR", "PLANT"), Array("SAGLAYAN", "GONDEREN", "SUPPLY", "TEDARIK"))
    cQ = SK_KOL(v, h, Array("YOLDA", "TRANSIT", "SEVK"), Array("DEGER", "VALUE", "TUTAR"))
    If cQ = 0 Then cQ = SK_KOL(v, h, Array("MIKTAR", "QUANTITY"), Array("DEGER", "VALUE"))
    cV = SK_KOL(v, h, Array("DEGER", "VALUE", "TUTAR"))
    cB = SK_KOL(v, h, Array("BIRIM", "TOB", "OLCU", "UNIT", "BRM"), Array("FIYAT", "PRICE", "DEGER"))
    cD = SK_KOL(v, h, Array("SATINALMA BELGESI", "SAS", "BELGE", "PURCHASING", "DOCUMENT"), Array("TARIH", "DATE", "KALEM"))
    cT = SK_KOL(v, h, Array("TARIH", "DATE"))
    cN = SK_KOL(v, h, Array("KISA METIN", "TANIM", "TEXT", "DESCRIPTION"))
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol MB5T " & sis & " | sütunlar: malzeme " & cM & ", alan " & cA & ", gönderen " & cG & ", miktar " & cQ & ", deðer " & cV & ", belge " & cD & ", tarih " & cT
    If cM = 0 Or cQ = 0 Then hata = "malzeme / miktar sütunu bulunamadý. Baþlýk:" & Left$(SK_HB(v, h), 200): Exit Function
    For r = h + 1 To UBound(v, 1)
        If (r And 2047) = 0 Then AKSORA_BEKLE_NABIZ
        If Len(Y_KOD_NORM(v(r, cM))) > 0 And Left$(Trim$(CStr(v(r, cM))), 1) <> "*" And Y_NORM(CStr(v(r, cM))) <> "MALZEME" Then
            q = SK_SAYI(v(r, cQ))
            If q > 0.0005 Then
                c.Add Array(sis, IIf(cA > 0, I_TEMIZ(v(r, IIf(cA > 0, cA, 1))), ""), IIf(cG > 0, I_TEMIZ(v(r, IIf(cG > 0, cG, 1))), ""), _
                    Y_KOD_NORM(v(r, cM)), IIf(cN > 0, I_TEMIZ(v(r, IIf(cN > 0, cN, 1))), ""), q, _
                    IIf(cB > 0, I_TEMIZ(v(r, IIf(cB > 0, cB, 1))), ""), IIf(cV > 0, SK_SAYI(v(r, IIf(cV > 0, cV, 1))), 0#), _
                    IIf(cD > 0, I_TEMIZ(v(r, IIf(cD > 0, cD, 1))), ""), IIf(cT > 0, CDbl(ATIL_TARIH(CStr(v(r, IIf(cT > 0, cT, 1))))), 0#))
            End If
        End If
    Next r
    Exit Function
Hata:
    hata = Err.Description
End Function

Private Function SK_MB25(ByVal ses As Object, ByVal sis As String, ByRef uy() As String, ByRef hata As String) As Collection
    Dim c As Collection, alan As String, v As Variant, h As Long, r As Long, q As Double, cek As Double
    Dim cM As Long, cU As Long, cD As Long, cQ As Long, cE As Long, cB As Long, cT As Long, cR As Long, cN As Long, cX As Long
    Set c = New Collection
    Set SK_MB25 = c
    On Error GoTo Hata
    hata = SK_ISLEM_AC(ses, "MB25", "MB25_" & sis)
    If Len(hata) > 0 Then Exit Function
    alan = SK_ALAN(ses, "WERKS", , "MB25_" & sis)
    If Len(alan) = 0 Then hata = "seçim ekranýnda üretim yeri alaný bulunamadý (alan adlarý teþhiste)": Exit Function
    SK_COKLU ses, alan, uy
    v = SK_CALISTIR_AL(ses, "MB25_" & sis, hata)
    If Not IsArray(v) Then Exit Function
    h = SK_BASLIK(v)
    If h = 0 Then hata = "listede 'Malzeme' sütunu yok": Exit Function
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol MB25 " & sis & " | baþlýk" & SK_HB(v, h)
    cM = SK_KOL(v, h, Array("MALZEME", "MATERIAL"))
    cU = SK_KOL(v, h, Array("UY", "URETIM YERI", "URETIM YR", "PLANT"))
    cD = SK_KOL(v, h, Array("DPYR", "DEPO YERI", "DEPO", "SLOC", "STORAGE"))
    cQ = SK_KOL(v, h, Array("IHTIYAC MIKTARI", "GEREKSINIM MIKTARI", "REQUIREMENT QTY", "REQMT QTY", "IHT.MIKTARI", "MIKTAR"), Array("CEKILEN", "ALINAN", "WITHDRAWN", "ONAYLANAN"))
    cE = SK_KOL(v, h, Array("CEKILEN", "ALINAN", "WITHDRAWN", "CIKISI YAPILAN"))
    cB = SK_KOL(v, h, Array("BIRIM", "TOB", "OLCU", "UNIT", "BRM"))
    cT = SK_KOL(v, h, Array("IHTIYAC TARIHI", "GEREKSINIM TARIHI", "REQUIREMENT DATE", "REQMTS DATE", "TARIH", "DATE"))
    cR = SK_KOL(v, h, Array("REZERVASYON", "RESERVATION", "REZ."))
    cN = SK_KOL(v, h, Array("KISA METIN", "TANIM", "TEXT", "DESCRIPTION"))
    cX = SK_KOL(v, h, Array("MALIYET YERI", "COST CENTER", "PYP", "WBS", "SIPARIS", "ORDER", "KABUL EDEN", "RECIPIENT", "ALICI"))
    AKSORA_SAP_TESHIS_YAZ "SAP kontrol MB25 " & sis & " | sütunlar: malzeme " & cM & ", ÜY " & cU & ", depo " & cD & ", ihtiyaç " & cQ & ", çekilen " & cE & ", tarih " & cT & ", rez " & cR
    If cM = 0 Or cQ = 0 Then hata = "malzeme / ihtiyaç miktarý sütunu bulunamadý. Baþlýk:" & Left$(SK_HB(v, h), 200): Exit Function
    For r = h + 1 To UBound(v, 1)
        If (r And 2047) = 0 Then AKSORA_BEKLE_NABIZ
        If Len(Y_KOD_NORM(v(r, cM))) > 0 And Left$(Trim$(CStr(v(r, cM))), 1) <> "*" And Y_NORM(CStr(v(r, cM))) <> "MALZEME" Then
            q = SK_SAYI(v(r, cQ)): cek = 0
            If cE > 0 Then cek = SK_SAYI(v(r, cE))
            If q - cek > 0.0005 Then
                c.Add Array(sis, IIf(cU > 0, I_TEMIZ(v(r, IIf(cU > 0, cU, 1))), ""), UCase$(IIf(cD > 0, I_TEMIZ(v(r, IIf(cD > 0, cD, 1))), "")), _
                    Y_KOD_NORM(v(r, cM)), IIf(cN > 0, I_TEMIZ(v(r, IIf(cN > 0, cN, 1))), ""), q - cek, _
                    IIf(cB > 0, I_TEMIZ(v(r, IIf(cB > 0, cB, 1))), ""), IIf(cT > 0, CDbl(ATIL_TARIH(CStr(v(r, IIf(cT > 0, cT, 1))))), 0#), _
                    IIf(cR > 0, I_TEMIZ(v(r, IIf(cR > 0, cR, 1))), ""), IIf(cX > 0, I_TEMIZ(v(r, IIf(cX > 0, cX, 1))), ""))
            End If
        End If
    Next r
    Exit Function
Hata:
    hata = Err.Description
End Function

'--- Kayit (gizli sayfa): A1 okuma zamani, A2 hatalar, 3. satirdan veri (ayni sistem okunamadiysa eski satirlari korunur)
Private Sub SK_KAYDET(ByVal ad As String, ByVal yeni As Collection, ByVal k As Long, ByVal hatalar As String)
    Dim ws As Worksheet, eski As Collection, x As Variant, n As Long, veri() As Variant, i As Long, j As Long, son As Long, v As Variant
    Dim okunan As Object
    Set ws = SK_VERI_SAYFA(ad)
    Set okunan = CreateObject("Scripting.Dictionary")
    For Each x In yeni: okunan(CStr(x(0))) = True: Next x
    ' Hatasiz okunan sistem satirlari (0 satir dahil) yenilenir; okunamayan sistemin eski satirlari kalir.
    For Each x In Array("CDP", "EPP")
        If InStr(hatalar, CStr(x) & " ") = 0 And InStr(hatalar, CStr(x) & ":") = 0 Then okunan(CStr(x)) = True
    Next x
    Set eski = SK_OKU(ad)
    n = yeni.Count
    For Each x In eski
        If Not okunan.Exists(CStr(x(0))) Then n = n + 1
    Next x
    ws.Cells.ClearContents
    ws.Range("A1").Value2 = Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Range("A2").Value2 = Mid$(Replace(hatalar, vbCrLf, " | "), 4)
    If n = 0 Then Exit Sub
    ReDim veri(1 To n, 1 To k)
    For Each x In yeni
        i = i + 1
        For j = 1 To k: veri(i, j) = x(j - 1): Next j
    Next x
    For Each x In eski
        If Not okunan.Exists(CStr(x(0))) Then
            i = i + 1
            For j = 1 To k: veri(i, j) = x(j - 1): Next j
        End If
    Next x
    ws.Range("A3").Resize(n, k).NumberFormat = "@"
    For j = 1 To k
        If (ad = SK_YOLDA And (j = 6 Or j = 8 Or j = 10)) Or (ad = SK_REZERV And (j = 6 Or j = 8)) Then ws.Range(ws.Cells(3, j), ws.Cells(n + 2, j)).NumberFormat = "General"
    Next j
    ws.Range("A3").Resize(n, k).Value2 = veri
End Sub

Private Function SK_VERI_SAYFA(ByVal ad As String) As Worksheet
    Dim ws As Worksheet, gor As Boolean
    Set ws = ADM_WS(ad)
    If ws Is Nothing Then
        Dim onceki As Object
        Set onceki = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = ad
        ws.Visible = xlSheetVeryHidden
        ' Yeni sayfa eklenince Excel baska sayfaya geciyordu: onceki sayfaya donulur.
        On Error Resume Next
        If Not onceki Is Nothing Then onceki.Activate
        On Error GoTo 0
    End If
    Set SK_VERI_SAYFA = ws
End Function

Private Function SK_OKU(ByVal ad As String) As Collection
    Dim ws As Worksheet, c As Collection, son As Long, v As Variant, r As Long, a() As Variant, j As Long, k As Long
    Set c = New Collection
    Set SK_OKU = c
    Set ws = ADM_WS(ad)
    If ws Is Nothing Then Exit Function
    son = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If son < 3 Then Exit Function
    k = 10
    v = ws.Range(ws.Cells(3, 1), ws.Cells(son, k)).Value2
    For r = 1 To UBound(v, 1)
        If Len(Trim$(CStr(v(r, 4)))) > 0 Then
            ReDim a(0 To k - 1)
            For j = 1 To k: a(j - 1) = v(r, j): Next j
            For j = 0 To k - 1
                If IsEmpty(a(j)) Then a(j) = vbNullString
            Next j
            c.Add a
        End If
    Next r
End Function

Private Function SK_OKUMA_BILGI(ByVal ad As String) As String
    Dim ws As Worksheet
    Set ws = ADM_WS(ad)
    If ws Is Nothing Then SK_OKUMA_BILGI = "okunmadý": Exit Function
    SK_OKUMA_BILGI = CStr(ws.Range("A1").Value2)
    If Len(SK_OKUMA_BILGI) = 0 Then SK_OKUMA_BILGI = "okunmadý"
End Function

' Acik rezervasyonlar: UY|depo|malzeme -> acik miktar (Ihtiyac Bul kullanilabilir stoktan duser).
Public Function AKSORA_SAPK_REZERV() As Object
    Dim d As Object, x As Variant, k As String
    If IsObject(mSkRezerv) Then Set AKSORA_SAPK_REZERV = mSkRezerv: Exit Function
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    On Error Resume Next
    For Each x In SK_OKU(SK_REZERV)
        k = CStr(x(1)) & "|" & UCase$(CStr(x(2))) & "|" & Y_KOD_NORM(x(3))
        d(k) = CDbl(d(k)) + CDbl(x(5))
    Next x
    On Error GoTo 0
    Set mSkRezerv = d
    Set AKSORA_SAPK_REZERV = d
End Function

'--- Malzeme veri kalitesi (SAP'siz, butun illerin stok listelerinden)
' Donus: Collection of Array(0 kontrol, 1 il, 2 depo, 3 malzeme, 4 tanim, 5 miktar, 6 birim, 7 deger, 8 aciklama)
Private Function SK_KALITE(ByVal ilSec As String, ByVal fiyat As Object) As Collection
    Dim c As Collection, il As Variant, kaynak As Variant, kx As Variant, sh As Worksheet, canli As String, v As Variant, son As Long, i As Long
    Dim mal As String, tn As String, depo As String, parti As String, q As Double, dg As Double, br As String, nt As Object, brm As Object
    Dim k As Variant, a As Variant, x As Variant, kod As Variant, mt As Object
    Set c = New Collection
    Set SK_KALITE = c
    Set nt = CreateObject("Scripting.Dictionary"): nt.CompareMode = vbTextCompare
    Set brm = CreateObject("Scripting.Dictionary"): brm.CompareMode = vbTextCompare
    Set mt = CreateObject("Scripting.Dictionary"): mt.CompareMode = vbTextCompare
    canli = IH_CANLI()
    For Each il In ADM_ILLER()
        If CStr(il) = canli Then
            kaynak = Array("CDP_STOK", "EPP_STOK", "ÝLÇE_STOK")
        Else
            kaynak = Array("_AKLIVE_" & il & "_CDP", "_AKLIVE_" & il & "_EPP", "_AKLIVE_" & il & "_ILC")
        End If
        For Each kx In kaynak
            Set sh = ADM_WS(CStr(kx))
            If Not sh Is Nothing Then
                son = AKSORA_SON_SATIR(sh, 7)
                If son >= 7 Then
                    v = sh.Range(sh.Cells(7, 1), sh.Cells(son, 11)).Value2
                    For i = 1 To UBound(v, 1)
                        If (i And 2047) = 0 Then AKSORA_BEKLE_NABIZ
                        mal = Y_KOD_NORM(v(i, 7)): q = I_SAYI(v(i, 9))
                        If Len(mal) > 0 And q > 0 Then
                            tn = I_TEMIZ(v(i, 8)): depo = UCase$(I_TEMIZ(v(i, 2))): parti = UCase$(I_TEMIZ(v(i, 6)))
                            dg = I_SAYI(v(i, 11)): br = UCase$(I_TEMIZ(v(i, 10)))
                            mt(mal) = tn
                            ' ayni kodun birimleri
                            If Not brm.Exists(mal) Then brm.Add mal, CreateObject("Scripting.Dictionary")
                            brm(mal)(br) = CStr(il) & " " & depo
                            ' ayni tanim (bosluk / noktalama farki olmadan) farkli kodlar
                            k = Replace(Replace(Replace(Replace(Y_NORM(Replace(tn, "IPTAL.", "")), " ", ""), ",", ""), ".", ""), "-", "")
                            If Len(k) >= 6 Then
                                If Not nt.Exists(k) Then nt.Add k, CreateObject("Scripting.Dictionary")
                                nt(k)(mal) = tn
                            End If
                            If ilSec = "TUM" Or CStr(il) = ilSec Then
                                If Left$(Y_NORM(tn), 6) = "IPTAL." Then
                                    c.Add Array("ÝPTAL KODLU STOK", Y_IL_ADI(CStr(il)), depo, mal, tn, q, br, dg, _
                                        "Kod iptal edilmiþ ama stokta: geçerli koda aktarýlmalý / düþüm bu koddan yapýlmamalý")
                                ElseIf InStr(parti, "YENI") > 0 And dg < 0.05 * q Then
                                    c.Add Array("FÝYATSIZ STOK", Y_IL_ADI(CStr(il)), depo, mal, tn, q, br, dg, _
                                        "YENÝ partide deðer yok / çok düþük: fiyat (deðerleme) kontrol edilmeli")
                                End If
                            End If
                        End If
                    Next i
                End If
            End If
        Next kx
    Next il
    For Each k In nt.keys
        If nt(k).Count > 1 Then
            a = vbNullString
            For Each kod In nt(k).keys: a = a & IIf(Len(a) > 0, ", ", "") & CStr(kod): Next kod
            For Each kod In nt(k).keys
                c.Add Array("AYNI TANIM, FARKLI KOD", "Tüm iller", "", CStr(kod), CStr(nt(k)(kod)), Empty, "", Empty, _
                    "Ayný isimli kodlar: " & a & "  •  sahada yanlýþ koddan düþüm riski")
            Next kod
        End If
    Next k
    For Each k In brm.keys
        If brm(k).Count > 1 Then
            a = vbNullString
            For Each x In brm(k).keys: a = a & IIf(Len(a) > 0, ", ", "") & CStr(x) & " (" & brm(k)(x) & ")": Next x
            c.Add Array("BÝRÝM TUTARSIZ", "Tüm iller", "", CStr(k), CStr(mt(k)), Empty, "", Empty, "Ayný kod farklý birimlerle: " & a)
        End If
    Next k
End Function

' Malzeme -> birim fiyat (butun illerin YENI partili stokundan); rezervasyon / yolda degeri icin.
Private Function SK_FIYAT() As Object
    Dim d As Object, tarih As Object, rr As Object, k As Variant, o As Variant, c As Collection, x As Variant, q As Double, dg As Double
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set tarih = CreateObject("Scripting.Dictionary")
    Set rr = IH_STOK(tarih, False)
    For Each k In rr.keys
        o = rr(k): Set c = o(4): q = 0: dg = 0
        For Each x In c
            q = q + CDbl(x(4)): dg = dg + CDbl(x(5))
        Next x
        If q > 0 Then d(CStr(k)) = Array(dg / q, CStr(o(0)), CStr(o(1)))
    Next k
    Set SK_FIYAT = d
End Function

Private Function SK_GUN(ByVal t As Variant) As Long
    If IsNumeric(t) Then
        If CDbl(t) > 0 Then SK_GUN = Int(CDbl(Now)) - Int(CDbl(t))
    End If
End Function

Private Sub SK_CIZ(ByVal ws As Worksheet, ByVal ilSec As String)
    Dim s As Shape, w As Double, y As Double, kw As Double, bw As Double, i As Long, j As Long, r As Long, a1 As Long, n As Long, sonR As Long
    Dim yolda As Collection, rez As Collection, kal As Collection, fiyat As Object, x As Variant, veri() As Variant, ilv As Variant
    Dim il As String, ilG As String, g As Long, dg As Double, tY As Double, nY As Long, nY7 As Long, nR As Long, nRg As Long, tR As Double
    Dim f As Variant, durum As String, bilgi As String, liste As Collection, o As Variant, da As Boolean
    da = application.DisplayAlerts
    application.DisplayAlerts = False
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("ANA_PANELE_DON")
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | SAP KONTROL  |  " & IIf(ilSec = "TUM", "Tüm Ýller", Y_IL_ADI(ilSec)) & "  |  yoldaki stok, rezervasyon, malzeme verisi"
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    Y_KOLONLAR ws, Array(140, 110, 70, 100, 280, 85, 60, 120, 120, 95, 70, application.Max(200, w - 1250))
    ws.Range("BX20").Value2 = ilSec
    Set fiyat = SK_FIYAT()
    ' Yoldaki stok
    Set liste = New Collection
    For Each x In SK_OKU(SK_YOLDA)
        il = ATIL_TESIS_IL(CStr(x(1))): ilG = ATIL_TESIS_IL(CStr(x(2)))
        If ilSec = "TUM" Or il = ilSec Or ilG = ilSec Then
            dg = SK_SAYI(x(7))
            If dg <= 0 And fiyat.Exists(Y_KOD_NORM(x(3))) Then dg = SK_SAYI(x(5)) * fiyat(Y_KOD_NORM(x(3)))(0)
            g = SK_GUN(x(9))
            liste.Add Array(x, il, ilG, dg, g)
            tY = tY + dg: nY = nY + 1
            If g >= 7 Then nY7 = nY7 + 1
        End If
    Next x
    Set yolda = liste
    ' Acik rezervasyonlar
    Set liste = New Collection
    For Each x In SK_OKU(SK_REZERV)
        il = ATIL_TESIS_IL(CStr(x(1)))
        If ilSec = "TUM" Or il = ilSec Then
            dg = 0
            If fiyat.Exists(Y_KOD_NORM(x(3))) Then dg = SK_SAYI(x(5)) * fiyat(Y_KOD_NORM(x(3)))(0)
            g = SK_GUN(x(7))
            liste.Add Array(x, il, "", dg, g)
            tR = tR + dg: nR = nR + 1
            If g > 30 Then nRg = nRg + 1
        End If
    Next x
    Set rez = liste
    Set kal = SK_KALITE(ilSec, fiyat)
    ' Kartlar
    ws.Range("BZ21").Value2 = ADM_TL(tY) & "  •  " & nY & " kalem"
    ws.Range("BZ22").Value2 = nY7 & " kalem"
    ws.Range("BZ23").Value2 = nR & " kalem  •  " & ADM_TL(tR)
    ws.Range("BZ24").Value2 = nRg & " kalem"
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 30: ws.Rows(9).RowHeight = 18
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "YOLDAKÝ STOK (MB5T)", "$BZ$21", RGB(35, 119, 204)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "7 GÜNDEN UZUN YOLDA – GÝRÝÞ YAPILMALI", "$BZ$22", RGB(220, 38, 38)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "AÇIK REZERVASYON (MB25)", "$BZ$23", RGB(124, 58, 237)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "30 GÜNÜ GEÇEN REZERVASYON", "$BZ$24", RGB(234, 88, 12)
    For i = 1 To 4
        Set s = Y_SEKIL(ws, "Y_KPI_DEGER_" & i)
        If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 14
    Next i
    y = ws.Rows(8).top + 1
    bw = 108: i = 0
    For Each ilv In Array("TUM", "ARTVIN", "TRABZON", "GUMUSHANE", "GIRESUN", "RIZE")
        Set s = Y_DUGME(ws, "SK_IL_" & i, IIf(CStr(ilv) = "TUM", "TÜM ÝLLER", ATIL_IL_BUYUK(CStr(ilv))), i * (bw + 6), y, bw, 28, _
            IIf(CStr(ilv) = ilSec, RGB(0, 125, 110), RGB(148, 163, 184)), "AKSORA_SAPK_IL_SEC")
        s.AlternativeText = CStr(ilv)
        i = i + 1
    Next ilv
    Y_DUGME ws, "SK_EXCEL", "EXCEL'E AKTAR", w - 150, y, 150, 28, RGB(33, 115, 70), "AKSORA_SAPK_EXCEL"
    Y_DUGME ws, "SK_SAP", "SAP'DEN OKU (MB5T + MB25)", w - 150 - 12 - 210, y, 210, 28, RGB(12, 45, 79), "AKSORA_SAPK_OKU"
    bilgi = "MB5T okumasý: " & SK_OKUMA_BILGI(SK_YOLDA) & "   |   MB25 okumasý: " & SK_OKUMA_BILGI(SK_REZERV) & _
        "   |   Malzeme verisi: illerin günlük stok listelerinden (SAP gerekmez)   |   SAP'ye kayýt atýlmaz, yalnýz okunur"
    On Error Resume Next
    If Len(CStr(SK_VERI_HATA(SK_YOLDA))) > 0 Then bilgi = ChrW(9888) & "  Son okumada: " & SK_VERI_HATA(SK_YOLDA) & "   |   " & bilgi
    On Error GoTo 0
    ws.Range("A9").Value2 = bilgi
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = (Left$(bilgi, 1) <> ChrW(9888)): .bold = (Left$(bilgi, 1) = ChrW(9888))
        .Color = IIf(Left$(bilgi, 1) = ChrW(9888), RGB(185, 28, 28), RGB(100, 116, 139))
    End With
    ' 1) Yoldaki stok
    r = 11
    Y_BOLUM ws, r, "1) YOLDAKÝ STOK  •  " & nY & " kalem  •  " & ADM_TL(tY), _
        "Gönderen ilin stoðundan düþtü, alan ilde giriþ yapýlmadý. 7 gün ve üstü: alan il giriþi unutmuþ olabilir.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Alan il (ÜY)", "Gönderen il (ÜY)", "Sistem", "Malzeme", "Kýsa metin", _
        "Yoldaki miktar", "Birim", "Deðer", "Belge", "Tarih", "Gün", "Durum")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If yolda.Count = 0 Then
        ws.Cells(a1, 1).Value2 = IIf(SK_OKUMA_BILGI(SK_YOLDA) = "okunmadý", "Henüz okunmadý: SAP'DEN OKU (MB5T + MB25).", "Yoldaki stok yok.")
        ws.Cells(a1, 1).Font.Italic = True: ws.Cells(a1, 1).Font.Color = RGB(100, 116, 139)
        r = a1 + 2
    Else
        n = application.Min(yolda.Count, 800)
        ReDim veri(1 To n, 1 To 12)
        i = 0
        For Each o In SK_SIRALI(yolda, 4)
            i = i + 1: If i > n Then Exit For
            x = o(0)
            veri(i, 1) = IIf(Len(o(1)) > 0, Y_IL_ADI(CStr(o(1))), "") & " (" & x(1) & ")"
            veri(i, 2) = IIf(Len(o(2)) > 0, Y_IL_ADI(CStr(o(2))), "") & IIf(Len(CStr(x(2))) > 0, " (" & x(2) & ")", "")
            veri(i, 3) = x(0): veri(i, 4) = x(3): veri(i, 5) = x(4)
            If Len(CStr(veri(i, 5))) = 0 And fiyat.Exists(Y_KOD_NORM(x(3))) Then veri(i, 5) = fiyat(Y_KOD_NORM(x(3)))(1)
            veri(i, 6) = SK_SAYI(x(5)): veri(i, 7) = x(6)
            If Len(CStr(veri(i, 7))) = 0 And fiyat.Exists(Y_KOD_NORM(x(3))) Then veri(i, 7) = fiyat(Y_KOD_NORM(x(3)))(2)
            veri(i, 8) = Round(o(3), 2): veri(i, 9) = x(8)
            If SK_SAYI(x(9)) > 0 Then veri(i, 10) = SK_SAYI(x(9)): veri(i, 11) = o(4)
            If o(4) >= 7 Then
                veri(i, 12) = "GÝRÝÞ YAPILMALI"
            ElseIf o(4) >= 3 Then
                veri(i, 12) = "TAKÝP EDÝN"
            Else
                veri(i, 12) = "YOLDA"
            End If
        Next o
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 7)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 9)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 12), ws.Cells(sonR, 12)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 12)).Value2 = veri
        SK_TABLO ws, a1, sonR
        ws.Range(ws.Cells(a1, 10), ws.Cells(sonR, 10)).NumberFormat = "dd.mm.yyyy"
        For i = 1 To n
            SK_DURUM_RENK ws.Cells(a1 + i - 1, 12)
        Next i
        ws.Range(ws.Cells(a1 - 1, 1), ws.Cells(sonR, 12)).AutoFilter
        r = sonR + 2
    End If
    ' 2) Acik rezervasyonlar
    Y_BOLUM ws, r, "2) AÇIK REZERVASYONLAR  •  " & nR & " kalem  •  " & ADM_TL(tR), _
        "Ýhtiyaç tarihi geçmiþ ve çekilmemiþ rezervasyonlar stoðu kilitliyor: kullanýlacaksa çekin, kullanýlmayacaksa kapatýn.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Ýl (ÜY)", "Depo", "Sistem", "Malzeme", "Kýsa metin", _
        "Açýk miktar", "Birim", "Deðer (stok fiyatýyla)", "Rezervasyon", "Ýhtiyaç tarihi", "Gecikme (gün)", "Durum / alýcý")
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If rez.Count = 0 Then
        ws.Cells(a1, 1).Value2 = IIf(SK_OKUMA_BILGI(SK_REZERV) = "okunmadý", "Henüz okunmadý: SAP'DEN OKU (MB5T + MB25).", "Açýk rezervasyon yok.")
        ws.Cells(a1, 1).Font.Italic = True: ws.Cells(a1, 1).Font.Color = RGB(100, 116, 139)
        r = a1 + 2
    Else
        n = application.Min(rez.Count, 1500)
        ReDim veri(1 To n, 1 To 12)
        i = 0
        For Each o In SK_SIRALI(rez, 4)
            i = i + 1: If i > n Then Exit For
            x = o(0)
            veri(i, 1) = IIf(Len(o(1)) > 0, Y_IL_ADI(CStr(o(1))), "") & " (" & x(1) & ")"
            veri(i, 2) = x(2): veri(i, 3) = x(0): veri(i, 4) = x(3): veri(i, 5) = x(4)
            If Len(CStr(veri(i, 5))) = 0 And fiyat.Exists(Y_KOD_NORM(x(3))) Then veri(i, 5) = fiyat(Y_KOD_NORM(x(3)))(1)
            veri(i, 6) = SK_SAYI(x(5)): veri(i, 7) = x(6)
            If Len(CStr(veri(i, 7))) = 0 And fiyat.Exists(Y_KOD_NORM(x(3))) Then veri(i, 7) = fiyat(Y_KOD_NORM(x(3)))(2)
            veri(i, 8) = Round(o(3), 2): veri(i, 9) = x(8)
            If SK_SAYI(x(7)) > 0 Then veri(i, 10) = SK_SAYI(x(7))
            If o(4) > 0 Then veri(i, 11) = o(4)
            If o(4) > 30 Then
                durum = "TARÝHÝ GEÇTÝ – ÇEK / KAPAT"
            ElseIf o(4) > 0 Then
                durum = "TARÝHÝ GEÇTÝ"
            Else
                durum = "AÇIK"
            End If
            veri(i, 12) = durum & IIf(Len(CStr(x(9))) > 0, "  •  " & x(9), "")
        Next o
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 7)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 9)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 12), ws.Cells(sonR, 12)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 12)).Value2 = veri
        SK_TABLO ws, a1, sonR
        ws.Range(ws.Cells(a1, 10), ws.Cells(sonR, 10)).NumberFormat = "dd.mm.yyyy"
        For i = 1 To n
            SK_DURUM_RENK ws.Cells(a1 + i - 1, 12)
        Next i
        ws.Range(ws.Cells(a1 - 1, 1), ws.Cells(sonR, 12)).AutoFilter
        r = sonR + 2
    End If
    ' 3) Malzeme veri kalitesi
    Y_BOLUM ws, r, "3) MALZEME VERÝ KALÝTESÝ  •  " & kal.Count & " bulgu", _
        "Ýptal kodlu stok, fiyatsýz YENÝ stok, ayný isimli farklý kodlar, ayný kodun farklý birimleri. Sahada yanlýþ koddan düþümün kaynaðý.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)), Array("Kontrol", "Ýl", "Depo", "Malzeme", "Kýsa metin", _
        "Miktar", "Birim", "Deðer", "Açýklama", "", "", "")
    ws.Range(ws.Cells(r, 9), ws.Cells(r, 12)).Merge
    ws.Rows(r).RowHeight = 30
    a1 = r + 1
    If kal.Count = 0 Then
        ws.Cells(a1, 1).Value2 = "Bulgu yok."
        ws.Cells(a1, 1).Font.Italic = True: ws.Cells(a1, 1).Font.Color = RGB(100, 116, 139)
        r = a1 + 2
    Else
        n = application.Min(kal.Count, 1500)
        ReDim veri(1 To n, 1 To 12)
        i = 0
        For Each x In kal
            i = i + 1: If i > n Then Exit For
            For j = 0 To 7: veri(i, j + 1) = x(j): Next j
            If Not IsEmpty(x(7)) Then veri(i, 8) = Round(CDbl(x(7)), 2)
            veri(i, 9) = x(8)
        Next x
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 5)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 7)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 12)).Value2 = veri
        For i = 1 To n
            ws.Range(ws.Cells(a1 + i - 1, 9), ws.Cells(a1 + i - 1, 12)).Merge
        Next i
        SK_TABLO ws, a1, sonR
        ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 12)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).Font.Color = RGB(180, 83, 9)
        r = sonR + 2
    End If
    Y_FILIGRAN ws
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
    application.DisplayAlerts = da
End Sub

Private Function SK_VERI_HATA(ByVal ad As String) As String
    Dim ws As Worksheet
    Set ws = ADM_WS(ad)
    If ws Is Nothing Then Exit Function
    SK_VERI_HATA = CStr(ws.Range("A2").Value2)
    Set ws = ADM_WS(SK_REZERV)
    If Not ws Is Nothing Then
        If Len(SK_VERI_HATA) = 0 Then SK_VERI_HATA = CStr(ws.Range("A2").Value2)
    End If
End Function

' Liste (Array(veri, il, ilG, deger, gun)) gune gore azalan, sonra degere gore.
Private Function SK_SIRALI(ByVal c As Collection, ByVal kol As Long) As Collection
    Dim anah() As String, idx() As Long, n As Long, i As Long, x As Variant, s As Collection, ar() As Variant
    Set s = New Collection
    Set SK_SIRALI = s
    n = c.Count
    If n = 0 Then Exit Function
    ReDim anah(1 To n): ReDim idx(1 To n): ReDim ar(1 To n)
    For Each x In c
        i = i + 1: idx(i) = i: ar(i) = x
        anah(i) = Format$(99999 - application.Max(0, application.Min(99999, CLng(x(kol)))), "00000") & Format$(999999999999# - Round(CDbl(x(3)), 0), "000000000000")
    Next x
    Y_SIRALA anah, idx, 1, n
    For i = 1 To n: s.Add ar(idx(i)): Next i
End Function

Private Sub SK_TABLO(ByVal ws As Worksheet, ByVal a1 As Long, ByVal sonR As Long)
    Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 12))
    ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 20
    ws.Range(ws.Cells(a1, 1), ws.Cells(sonR, 1)).Font.bold = True
    ws.Range(ws.Cells(a1, 3), ws.Cells(sonR, 4)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 7), ws.Cells(sonR, 7)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 11)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(a1, 5), ws.Cells(sonR, 5)).ShrinkToFit = True
    ws.Range(ws.Cells(a1, 12), ws.Cells(sonR, 12)).ShrinkToFit = True
    AKSORA_V13_MIKTAR_BICIMI ws.Range(ws.Cells(a1, 6), ws.Cells(sonR, 6))
    ws.Range(ws.Cells(a1, 6), ws.Cells(sonR, 6)).Font.bold = True
    ws.Range(ws.Cells(a1, 8), ws.Cells(sonR, 8)).NumberFormat = "#,##0.00 ""TL"""
End Sub

Private Sub SK_DURUM_RENK(ByVal c As Range)
    Dim t As String
    t = CStr(c.Value2)
    c.Font.bold = True: c.HorizontalAlignment = xlCenter
    If Left$(t, 15) = "GÝRÝÞ YAPILMALI" Or Left$(t, 12) = "TARÝHÝ GEÇTÝ" And InStr(t, "KAPAT") > 0 Then
        c.Interior.Color = RGB(254, 226, 226): c.Font.Color = RGB(185, 28, 28)
    ElseIf Left$(t, 10) = "TAKÝP EDÝN" Or Left$(t, 12) = "TARÝHÝ GEÇTÝ" Then
        c.Interior.Color = RGB(254, 243, 199): c.Font.Color = RGB(180, 83, 9)
    Else
        c.Interior.Color = RGB(219, 234, 254): c.Font.Color = RGB(30, 64, 175)
    End If
End Sub

Public Sub AKSORA_SAPK_EXCEL()
    Dim ws As Worksheet, wb As Workbook, ac As Boolean, ev As Boolean, no As Long, metin As String, yol As String
    Dim kaynak As Range, son As Long, ilSec As String
    Set ws = ADM_WS(SK_SAYFA)
    If ws Is Nothing Then Exit Sub
    ilSec = CStr(ws.Range("BX20").Value2)
    AKSORA_DONUS_KAYDET True
    ac = AKSORA_BEKLE_AC("AKSORA  |  SAP KONTROL", "Excel hazýrlanýyor...", 0.2)
    ev = application.EnableEvents
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    ' Sayfadaki uc tablo oldugu gibi (bicimleriyle) yeni kitaba kopyalanir.
    son = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If son < 12 Then son = 12
    AKSORA_DONUS_KAYDET
    Set wb = Workbooks.Add(xlWBATWorksheet)
    ws.Range(ws.Cells(11, 1), ws.Cells(son, 12)).Copy
    wb.Worksheets(1).Range("A4").PasteSpecial xlPasteColumnWidths
    wb.Worksheets(1).Range("A4").PasteSpecial xlPasteAll
    application.CutCopyMode = False
    With wb.Worksheets(1)
        .Name = "SAP Kontrol"
        .Range("A1").Value2 = "SAP KONTROL  |  " & IIf(ilSec = "TUM" Or Len(ilSec) = 0, "Tüm iller", Y_IL_ADI(ilSec)) & "  |  yoldaki stok, açýk rezervasyon, malzeme verisi"
        .Range("A1").Font.bold = True: .Range("A1").Font.Size = 12
        .Range("A2").Value2 = "Hazýrlama: " & Format$(Now, "dd.mm.yyyy hh:nn") & "  |  " & CStr(ws.Range("A9").Value2) & "  |  AKSORA"
        .Range("A2").Font.Size = 9: .Range("A2").Font.Color = RGB(89, 89, 89)
        .Range("A1").Select
    End With
    yol = AKSORA_EXCEL_BITIR(wb, AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("SAP Kontrol - " & IIf(ilSec = "TUM" Or Len(ilSec) = 0, "Tüm Ýller", Y_IL_ADI(ilSec)) & " - " & Format$(Date, "dd.mm.yyyy")) & ".xlsx", False)
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    If Len(yol) > 0 Then application.StatusBar = "Masaüstüne kaydedildi: " & yol
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    application.CutCopyMode = False
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ThisWorkbook.Activate
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "SAP kontrol Excel'e aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

' STOK / DEMONTAJ KONTROLU ekranindaki iki tarih icin demontaj eksikleri: her ilce ayri Excel (ilce adiyla)
' ve tum ilceler tek dosya; masaustunde tek klasore kaydedilir (mail ile gonderilmeye hazir).
Public Sub AKSORA_ILCE_DEMONTAJ_AKTAR()
    Dim ws As Worksheet, il As String, eskiT As String, yeniT As String, liste As Collection, ac As Boolean, ev As Boolean
    Dim gruplar As Object, k As Variant, c As Collection, x As Variant, veri() As Variant, i As Long, j As Long, n As Long
    Dim klasor As String, ust As String, ok As Long, Hata As String, toplam As Double, no As Long, metin As String
    Dim bas As Variant, gen As Variant, bicim As Variant, hiza As Variant, sonuc As String, sira As Long, kodlar() As String, t As String
    On Error GoTo Hata
    Set ws = AKSORA_SAYFA("I_STOK_KARÞILAÞTIRMA")
    il = UCase$(Trim$(CStr(ws.Range("BX22").Value2)))
    eskiT = Trim$(CStr(ws.Range("B6").Value2)): yeniT = Trim$(CStr(ws.Range("I6").Value2))
    If Len(il) = 0 Or Len(eskiT) = 0 Or Len(yeniT) = 0 Or eskiT = yeniT Then
        MsgBox "Karþýlaþtýrma için iki farklý tarih seçiniz (en az iki farklý günde ilçe stok güncellemesi gerekir).", vbInformation, "AKSORA"
        Exit Sub
    End If
    ac = AKSORA_BEKLE_AC("AKSORA  |  DEMONTAJ EKSÝKLERÝ", Y_IL_ADI(il) & "  •  demontaj eksikleri hesaplanýyor...", 0.05)
    ev = application.EnableEvents
    application.EnableEvents = False: application.ScreenUpdating = False
    Set liste = I_DEM_EKSIK(il, eskiT, yeniT, True)
    If liste.Count = 0 Then
        application.EnableEvents = ev: application.ScreenUpdating = True
        If ac Then AKSORA_BEKLE_KAPAT
        MsgBox "Seçilen tarihler arasýnda (" & eskiT & " - " & yeniT & ") demontaj giriþi eksik ya da farklý kesit / tür yerine girilmiþ kritik malzeme yok.", vbInformation, "AKSORA"
        Exit Sub
    End If
    Set gruplar = CreateObject("Scripting.Dictionary"): gruplar.CompareMode = vbTextCompare
    For Each x In liste
        If Not gruplar.Exists(x(0)) Then gruplar.Add x(0), New Collection
        gruplar(x(0)).Add x
        toplam = toplam + x(9)
    Next x
    klasor = AKSORA_MASAUSTU() & application.PathSeparator & _
        AKSORA_DOSYA_ADI("AKSORA - " & Y_IL_ADI(il) & " - Demontaj Eksikleri - " & Left$(yeniT, 10))
    If Not AKSORA_KLASOR_HAZIRLA(klasor) Then Err.Raise vbObjectError + 9701, , "Klasör oluþturulamadý: " & klasor
    bas = Array("Depo", "Ýlçe", "Malzeme", "Malzeme kýsa metni", "Kategori", "Kullanýlan (azalan)", "Demontajý girilen", _
        "Eksik", "Birim", "Eksik deðer (TL)", "Durum", "Açýklama")
    gen = Array(8, 18, 13, 44, 11, 12, 12, 10, 8, 14, 13, 30)
    bicim = Array("@", "@", "0", "@", "@", "General", "General", "General", "@", "#,##0.00 ""TL""", "@", "@")
    hiza = Array(xlCenter, xlLeft, xlCenter, xlLeft, xlCenter, xlRight, xlRight, xlRight, xlCenter, xlRight, xlCenter, xlLeft)
    ReDim kodlar(1 To gruplar.Count)
    For Each k In gruplar.keys
        n = n + 1: kodlar(n) = CStr(k)
    Next k
    For i = 1 To n - 1
        For j = i + 1 To n
            If kodlar(j) < kodlar(i) Then t = kodlar(i): kodlar(i) = kodlar(j): kodlar(j) = t
        Next j
    Next i
    ' her ilce ayri dosya; sonra tum ilceler
    For sira = 1 To n + 1
        If sira <= n Then Set c = gruplar(kodlar(sira)) Else Set c = liste
        ReDim veri(1 To c.Count, 1 To 12)
        i = 0
        For Each x In c
            i = i + 1
            veri(i, 1) = x(0): veri(i, 2) = x(1): veri(i, 3) = x(2): veri(i, 4) = x(3): veri(i, 5) = x(4)
            veri(i, 6) = Round(x(5), 3): veri(i, 7) = Round(x(6), 3): veri(i, 8) = Round(x(7), 3)
            veri(i, 9) = x(8): veri(i, 10) = x(9): veri(i, 11) = x(10)
            If UBound(x) >= 12 Then veri(i, 12) = x(12)
        Next x
        If sira <= n Then
            t = c(1)(1)
            AKSORA_BEKLE_ILERLE 0.1 + 0.85 * (sira - 1) / (n + 1), sira & " / " & n & "  •  " & t
            ust = "DEMONTAJ GÝRÝÞÝ YAPILMAYAN MALZEMELER  |  " & Y_IL_ADI(il) & "  |  " & t & " (" & kodlar(sira) & ")  |  " & eskiT & "  -  " & yeniT
            sonuc = AKSORA_EXCEL_TABLO(bas, veri, c.Count, gen, bicim, hiza, ust, "Kritik: trafo, pano, armatür, kablo, direk, hücre", _
                t, klasor & application.PathSeparator & AKSORA_DOSYA_ADI(t) & ".xlsx", True, Array(4, 3, 1))
        Else
            AKSORA_BEKLE_ILERLE 0.96, "Tüm ilçeler tek dosya..."
            ust = "DEMONTAJ GÝRÝÞÝ YAPILMAYAN MALZEMELER  |  " & Y_IL_ADI(il) & "  |  Tüm ilçeler  |  " & eskiT & "  -  " & yeniT
            sonuc = AKSORA_EXCEL_TABLO(bas, veri, c.Count, gen, bicim, hiza, ust, "Toplam eksik deðer: " & Y_TL(toplam), _
                "Tüm ilçeler", klasor & application.PathSeparator & "00 - Tüm Ýlçeler.xlsx", True, Array(2, 4, 3))
        End If
        If Len(sonuc) > 0 Then ok = ok + 1 Else Hata = Hata & vbCrLf & IIf(sira <= n, t, "Tüm Ýlçeler")
        ThisWorkbook.Activate: ws.Activate
    Next sira
    application.EnableEvents = ev: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    MsgBox n & " ilçe için demontaj eksikleri Excel'e aktarýldý (" & liste.Count & " kalem, " & Y_TL(toplam) & ")." & vbCrLf & _
        "Ayrýca tüm ilçeler tek dosyada: 00 - Tüm Ýlçeler." & _
        IIf(Len(Hata) > 0, vbCrLf & vbCrLf & "Kaydedilemeyenler:" & Hata, "") & vbCrLf & vbCrLf & "Klasör: " & klasor, _
        IIf(Len(Hata) > 0, vbExclamation, vbInformation), "AKSORA  |  DEMONTAJ EKSÝKLERÝ"
    If ok > 0 Then AKSORA_KLASOR_AC klasor
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    ThisWorkbook.Activate: ws.Activate
    application.EnableEvents = True: application.ScreenUpdating = True
    If ac Then AKSORA_BEKLE_KAPAT
    On Error GoTo 0
    MsgBox "Demontaj eksikleri aktarýlamadý." & vbCrLf & vbCrLf & metin & " (" & no & ")", vbExclamation, "AKSORA"
End Sub

'==========================================================
' IRSALIYE SAYFASI: bono ile otomatik cikis / e-irsaliye / giris (is akisi modSAP: IRS_CALISTIR)
' Giris hucreleri C12:E17 (birlesik). TC hucresi baslatinca silinir (TC yalniz gizli hafizada).
'==========================================================
Public Sub AKSORA_IRSALIYE_AC()
    Dim ac As Boolean, no As Long, metin As String
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Sub
    ac = AKSORA_BEKLE_AC("AKSORA  |  ÝRSALÝYE", "Ýrsaliye sayfasý hazýrlanýyor...")
    On Error GoTo son
    IR_GOSTER True
son:
    no = Err.Number: metin = Err.Description
    If ac Then AKSORA_BEKLE_KAPAT
    If no <> 0 Then MsgBox "Ýrsaliye sayfasý açýlamadý: " & metin, vbExclamation, "AKSORA"
End Sub

Private Sub IR_GOSTER(ByVal sec As Boolean)
    Dim ws As Worksheet, ev As Boolean, hesap As XlCalculation, no As Long, metin As String, giris As Variant
    ev = application.EnableEvents: hesap = application.Calculation
    On Error GoTo Hata
    application.EnableEvents = False: application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    Set ws = AN_SAYFA_KUR(IR_SAYFA, IR_ETIKET, SK_SAYFA)
    On Error Resume Next
    IRS_HAFIZA_HAZIRLA
    On Error GoTo Hata
    giris = IR_GIRIS_OKU(ws)
    IR_CIZ ws, giris
    If sec Then
        ws.Visible = xlSheetVisible
        mYonlendirme = True
        ws.Select Replace:=True
        mYonlendirme = False
        AKSORA_YATIRIM_GORUNUM ws
        ws.Range("C13").Select
    End If
Cikis:
    On Error Resume Next
    mYonlendirme = False
    application.Calculation = hesap
    application.EnableEvents = ev: application.ScreenUpdating = True
    On Error GoTo 0
    If no <> 0 Then Err.Raise no, "IR_GOSTER", metin
    Exit Sub
Hata:
    no = Err.Number: metin = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    Resume Cikis
End Sub

' Giris hucreleri (yeniden cizimde korunur; TC haric).
Private Function IR_GIRIS_OKU(ByVal ws As Worksheet) As Variant
    Dim a(0 To 6) As String, i As Long
    If CStr(ws.Range("BX2").Value2) = "FORM7" Then
        For i = 0 To 6
            a(i) = Trim$(CStr(ws.Cells(12 + i, 3).Value2))
        Next i
    End If
    IR_GIRIS_OKU = a
End Function

Private Sub IR_CIZ(ByVal ws As Worksheet, ByVal giris As Variant)
    Dim s As Shape, w As Double, y As Double, kw As Double, i As Long, r As Long, a1 As Long, sonR As Long, n As Long
    Dim wsG As Worksheet, wsH As Worksheet, gSon As Long, hSon As Long, veri() As Variant, durum As String
    Dim nTam As Long, nYarim As Long, nBugun As Long, etiket As Variant, ipucu As Variant, da As Boolean, liste As String
    da = application.DisplayAlerts
    application.DisplayAlerts = False
    ws.Unprotect ""
    Y_SAYFA_SIFIRLA ws
    For i = ws.Shapes.Count To 1 Step -1
        If InStr(ws.Shapes(i).Name, "FILIGRAN") > 0 Then ws.Shapes(i).Delete
    Next i
    Set s = Y_SEKIL(ws, "btnAnaPanelDon")
    If Not s Is Nothing Then s.AlternativeText = vbNullString: s.OnAction = BIRIM_MAKRO("ANA_PANELE_DON")
    Y_YAZ Y_SEKIL(ws, "AKT1_RAPOR_BASLIK"), "AKSORA | ÝRSALÝYE  |  bono ile otomatik çýkýþ – e-irsaliye – giriþ"
    Set s = Y_SEKIL(ws, "AKT1_RAPOR_UST_ZEMIN")
    If s Is Nothing Then w = 1544 Else w = s.Width
    Y_KOLONLAR ws, Array(36, 190, 150, 110, 120, 130, 130, 120, 110, 150, 120, application.Max(160, w - 1366))
    On Error Resume Next
    Set wsG = ThisWorkbook.Worksheets("_IRS_GECMIS")
    Set wsH = ThisWorkbook.Worksheets("_IRS_HAFIZA")
    On Error GoTo 0
    If Not wsG Is Nothing Then
        gSon = wsG.Cells(wsG.Rows.Count, 2).End(xlUp).Row
        For i = 2 To gSon
            durum = CStr(wsG.Cells(i, 8).Value2)
            If durum = "TAMAM" Then nTam = nTam + 1 Else nYarim = nYarim + 1
            If Left$(CStr(wsG.Cells(i, 1).Value2), 10) = Format$(Date, "dd.mm.yyyy") Then nBugun = nBugun + 1
        Next i
    End If
    If Not wsH Is Nothing Then hSon = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row
    ' Kartlar
    ws.Range("BZ21").Value2 = nTam & " bono"
    ws.Range("BZ22").Value2 = nYarim & " bono"
    ws.Range("BZ23").Value2 = nBugun & " bono"
    ws.Range("BZ24").Value2 = application.Max(0, hSon - 1) & " hedef"
    ws.Range(ws.Rows(3), ws.Rows(6)).RowHeight = 16.95
    ws.Rows(7).RowHeight = 10: ws.Rows(8).RowHeight = 8: ws.Rows(9).RowHeight = 18: ws.Rows(10).RowHeight = 8
    y = ws.Rows(3).top + 1
    kw = (w - 3 * 12) / 4
    Y_KPI ws, 1, 0, y, kw, 63.7, "TAMAMLANAN BONO", "$BZ$21", RGB(0, 125, 110)
    Y_KPI ws, 2, kw + 12, y, kw, 63.7, "YARIM KALAN – DEVAM ETTÝRÝLEBÝLÝR", "$BZ$22", RGB(234, 88, 12)
    Y_KPI ws, 3, 2 * (kw + 12), y, kw, 63.7, "BUGÜN ÝÞLENEN", "$BZ$23", RGB(35, 119, 204)
    Y_KPI ws, 4, 3 * (kw + 12), y, kw, 63.7, "HAFIZADAKÝ HEDEF / TALEP EDEN", "$BZ$24", RGB(124, 58, 237)
    For i = 1 To 4
        Set s = Y_SEKIL(ws, "Y_KPI_DEGER_" & i)
        If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 14
    Next i
    ws.Range("A9").Value2 = "Ýþlem türünü seç, bono numarasýný (irsaliyeliyse þoför, TC, plaka) yaz, BAÞLAT'a bas. AKSORA: ME29N onay › ZMC114 form › MIGO çýkýþ › e-irsaliye (2 kopyayý sen basarsýn) › MIGO giriþ." & _
        "   |   Yarým kalan bono: numarasýný yazýp BAÞLAT, kaldýðý yerden sürer.   |   Sen onaylamadan SAP'ye kayýt atýlmaz."
    With ws.Range("A9").Font
        .Name = "Aptos": .Size = 9: .Italic = True: .Color = RGB(100, 116, 139)
    End With
    ' 1) Form
    r = 11
    Y_BOLUM ws, r, "1) YENÝ ÝÞLEM", "Sarý kutularý doldur. 'Otomatik' yazanlarý boþ býrakabilirsin: bonodaki depoya göre hafýzadan gelir.", 12
    ws.Rows(r).RowHeight = 30
    etiket = Array("Ýþlem türü", "Bono no (belge no)", "Hedef / talep eden birim", "Talep eden kiþi (alýcý)", "Þoför ad soyad", "Þoför TC kimlik no", "Araç plakasý")
    ipucu = Array("ÝRSALÝYELÝ: e-irsaliye kesilir.  ÝRSALÝYESÝZ: ambarlar arasý aktarým, sadece çýkýþ 351 + giriþ 101 (þoför/TC/plaka gerekmez).", _
        "Zorunlu. 10 hane, ör. 4910024535 (yarým kalan bono da buradan sürer).", _
        "Otomatik: bonodaki depodan (ör. MERKEZ KA). Yeni bir hedefse yaz; bir kez yazman yeter.", _
        "Otomatik: hedefin hafýzadaki kiþisi (ör. N.ÖZTÜRK). Deðiþtirmek istersen yaz.", _
        "Ýrsaliyeli iþlemde zorunlu. Her seferinde deðiþir.", _
        "Ýrsaliyeli iþlemde zorunlu (boþsa son kullanýlan sorulur). Baþlatýnca bu kutudan silinir; yalnýz gizli hafýzada, maskeli tutulur.", _
        "Ýrsaliyeli iþlemde zorunlu. Ör. 34ABC123 (boþluk ve tire otomatik silinir).")
    For i = 0 To 6
        r = 12 + i
        ws.Rows(r).RowHeight = 26
        ws.Cells(r, 2).Value2 = etiket(i)
        With ws.Cells(r, 2)
            .Font.Name = "Aptos": .Font.Size = 11: .Font.bold = True: .Font.Color = RGB(12, 45, 79)
            .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .IndentLevel = 1
        End With
        With ws.Range(ws.Cells(r, 3), ws.Cells(r, 5))
            .Merge
            .NumberFormat = "@"
            .Interior.Color = RGB(255, 249, 219)
            .Font.Name = "Aptos": .Font.Size = 12: .Font.bold = True: .Font.Color = RGB(30, 41, 59)
            .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
            .Locked = False
            .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(230, 200, 120)
        End With
        If i <> 5 Then ws.Cells(r, 3).Value2 = giris(i)
        ws.Cells(r, 6).Value2 = ipucu(i)
        With ws.Range(ws.Cells(r, 6), ws.Cells(r, 9))
            .Merge
            .Font.Name = "Aptos": .Font.Size = 9: .Font.Italic = True: .Font.Color = RGB(100, 116, 139)
            .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1: .WrapText = True
        End With
    Next i
    ws.Range("BX2").Value2 = "FORM7"
    If Len(CStr(ws.Range("C12").Value2)) = 0 Then ws.Range("C12").Value2 = "ÝRSALÝYELÝ"
    On Error Resume Next
    With ws.Range("C12:E12").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="ÝRSALÝYELÝ,ÝRSALÝYESÝZ (ambar aktarýmý)"
        .IgnoreBlank = True: .InCellDropdown = True
    End With
    On Error GoTo 0
    ' Hedef kutusunda hafizadaki hedefler acilir liste (yazmak da serbest).
    If hSon >= 2 Then
        For i = 2 To hSon
            If Len(liste) + Len(CStr(wsH.Cells(i, 1).Value2)) < 240 Then liste = liste & IIf(Len(liste) > 0, ",", "") & Replace(CStr(wsH.Cells(i, 1).Value2), ",", " ")
        Next i
        If Len(liste) > 0 Then
            On Error Resume Next
            With ws.Range("C14:E14").Validation
                .Delete
                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=liste
                .IgnoreBlank = True: .InCellDropdown = True: .ShowError = False
            End With
            On Error GoTo 0
        End If
    End If
    y = ws.Rows(12).top
    Y_DUGME ws, "IR_BASLAT", "BAÞLAT", ws.Columns(10).Left, y, ws.Columns(10).Width + ws.Columns(11).Width, ws.Rows(12).Height * 2 - 4, RGB(0, 125, 110), "AKSORA_IRS_BASLAT"
    Set s = Y_SEKIL(ws, "IR_BASLAT")
    If Not s Is Nothing Then s.TextFrame2.TextRange.Font.Size = 16
    Y_DUGME ws, "IR_TEMIZLE", "TEMÝZLE", ws.Columns(10).Left, ws.Rows(14).top + 2, ws.Columns(10).Width + ws.Columns(11).Width, ws.Rows(14).Height - 4, RGB(148, 163, 184), "AKSORA_IRS_TEMIZLE"
    Y_DUGME ws, "IR_YENILE", "YENÝLE", ws.Columns(10).Left, ws.Rows(15).top + 2, ws.Columns(10).Width + ws.Columns(11).Width, ws.Rows(15).Height - 4, RGB(12, 45, 79), "AKSORA_IRS_YENILE"
    For Each etiket In Array("IR_BASLAT", "IR_TEMIZLE", "IR_YENILE")
        Set s = Y_SEKIL(ws, CStr(etiket))
        If Not s Is Nothing Then s.Placement = xlMove
    Next etiket
    ' 2) Gecmis
    r = 20
    ws.Rows(19).RowHeight = 12
    Y_BOLUM ws, r, "2) ÝÞLEM GEÇMÝÞÝ  •  " & (nTam + nYarim) & " bono", "En yeni üstte. Yarým kalan: bono numarasýný yukarý yazýp BAÞLAT.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 2), ws.Cells(r, 12)), Array("Tarih", "Bono", "Hedef", "Kalem", "Çýkýþ belgesi", "Ýrsaliye no", _
        "Giriþ belgesi", "Þoför", "Plaka", "Durum", "")
    ws.Range(ws.Cells(r, 11), ws.Cells(r, 12)).Merge
    ws.Rows(r).RowHeight = 28
    a1 = r + 1
    n = 0
    If gSon >= 2 Then n = application.Min(gSon - 1, 300)
    If n = 0 Then
        ws.Cells(a1, 2).Value2 = "Henüz iþlem yok. Ýlk bonoyu yukarýdan baþlat."
        ws.Cells(a1, 2).Font.Italic = True: ws.Cells(a1, 2).Font.Color = RGB(100, 116, 139)
        r = a1 + 2
    Else
        ReDim veri(1 To n, 1 To 10)
        For i = 1 To n
            veri(i, 1) = CStr(wsG.Cells(gSon - i + 1, 1).Value2)
            veri(i, 2) = CStr(wsG.Cells(gSon - i + 1, 2).Value2)
            veri(i, 3) = CStr(wsG.Cells(gSon - i + 1, 3).Value2)
            veri(i, 4) = CStr(wsG.Cells(gSon - i + 1, 4).Value2)
            veri(i, 5) = CStr(wsG.Cells(gSon - i + 1, 5).Value2)
            veri(i, 6) = CStr(wsG.Cells(gSon - i + 1, 6).Value2)
            veri(i, 7) = CStr(wsG.Cells(gSon - i + 1, 7).Value2)
            veri(i, 8) = CStr(wsG.Cells(gSon - i + 1, 9).Value2)
            veri(i, 9) = CStr(wsG.Cells(gSon - i + 1, 10).Value2)
            veri(i, 10) = IRS_DURUM_METNI(CStr(wsG.Cells(gSon - i + 1, 8).Value2)) & _
                IIf(CStr(wsG.Cells(gSon - i + 1, 11).Value2) = "IRSALIYESIZ", "  •  irsaliyesiz", "")
        Next i
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 12)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 11)).Value2 = veri
        For i = a1 To sonR
            ws.Range(ws.Cells(i, 11), ws.Cells(i, 12)).Merge
        Next i
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 12))
        ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 20
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 10)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(a1, 4), ws.Cells(sonR, 4)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(a1, 9), ws.Cells(sonR, 9)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(a1, 3), ws.Cells(sonR, 3)).Font.bold = True
        For i = a1 To sonR
            With ws.Cells(i, 11)
                .Font.bold = True: .HorizontalAlignment = xlCenter: .ShrinkToFit = True
                If Left$(CStr(.Value2), 10) = "TAMAMLANDI" Then
                    .Interior.Color = RGB(220, 252, 231): .Font.Color = RGB(21, 128, 61)
                Else
                    .Interior.Color = RGB(254, 243, 199): .Font.Color = RGB(180, 83, 9)
                End If
            End With
        Next i
        r = sonR + 2
    End If
    ' 3) Hafiza (TC gosterilmez)
    Y_BOLUM ws, r, "3) HAFIZA  •  hedef ve talep eden kiþi", "Bir kez öðrenilir, sonraki bonolarda otomatik gelir. TC burada gösterilmez.", 12
    ws.Rows(r).RowHeight = 30
    r = r + 1
    Y_BASLIK_SATIRI ws.Range(ws.Cells(r, 2), ws.Cells(r, 7)), Array("Hedef (baþlýk metni)", "Talep eden kiþi (alýcý)", "Depo kodu", "", "Son þoför", "Son plaka")
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 5)).Merge
    ws.Rows(r).RowHeight = 28
    a1 = r + 1
    If hSon < 2 Then
        ws.Cells(a1, 2).Value2 = "Hafýza boþ: ilk bonoda hedef ve talep eden kiþi bir kez sorulur."
        ws.Cells(a1, 2).Font.Italic = True: ws.Cells(a1, 2).Font.Color = RGB(100, 116, 139)
    Else
        n = hSon - 1
        ReDim veri(1 To n, 1 To 6)
        For i = 1 To n
            veri(i, 1) = CStr(wsH.Cells(i + 1, 1).Value2)
            veri(i, 2) = CStr(wsH.Cells(i + 1, 2).Value2)
            veri(i, 3) = Replace(CStr(wsH.Cells(i + 1, 3).Value2), ";", ", ")
            veri(i, 5) = CStr(wsH.Cells(i + 1, 4).Value2)
            veri(i, 6) = CStr(wsH.Cells(i + 1, 6).Value2)
        Next i
        sonR = a1 + n - 1
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 7)).NumberFormat = "@"
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 7)).Value2 = veri
        For i = a1 To sonR
            ws.Range(ws.Cells(i, 4), ws.Cells(i, 5)).Merge
        Next i
        Y_TABLO_GOVDE ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 7))
        ws.Range(ws.Rows(a1), ws.Rows(sonR)).RowHeight = 20
        ws.Range(ws.Cells(a1, 2), ws.Cells(sonR, 2)).Font.bold = True
        ws.Range(ws.Cells(a1, 4), ws.Cells(sonR, 4)).ShrinkToFit = True
    End If
    Y_FILIGRAN ws
    ws.Range(ws.Rows(16), ws.Rows(18)).Hidden = IR_IRSALIYESIZ(CStr(ws.Range("C12").Value2))
    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
    application.DisplayAlerts = da
End Sub

Private Function IR_IRSALIYESIZ(ByVal tur As String) As Boolean
    IR_IRSALIYESIZ = (InStr(1, tur, "AKTARIM", vbTextCompare) > 0 Or InStr(tur, "SÝZ") > 0 Or InStr(1, tur, "SIZ", vbTextCompare) > 0)
End Function

' Form hucresi degisince (BuCalismaKitabi.Workbook_SheetChange): buyuk harf, hedeften alici, ture gore satir gizleme.
Public Sub AKSORA_IRS_DEGISTI(ByVal hedef As Range)
    Dim ws As Worksheet, r As Long, v As String, yeni As String, ev As Boolean, alici As String, gizle As Boolean
    Set ws = hedef.Worksheet
    If Intersect(hedef, ws.Range("C12:E18")) Is Nothing Then Exit Sub
    ev = application.EnableEvents
    application.EnableEvents = False
    On Error Resume Next
    For r = 12 To 18
        If Not Intersect(hedef, ws.Range(ws.Cells(r, 3), ws.Cells(r, 5))) Is Nothing Then
            v = CStr(ws.Cells(r, 3).Value2)
            If r = 12 Then
                gizle = IR_IRSALIYESIZ(v)
                If ws.Rows(16).Hidden <> gizle Then
                    ws.Unprotect ""
                    ws.Range(ws.Rows(16), ws.Rows(18)).Hidden = gizle
                    ws.Protect Password:="", DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True, AllowFiltering:=True
                    ws.EnableSelection = xlNoRestrictions
                End If
            Else
                yeni = IRS_BUYUK_HARF(v)
                If r = 13 Or r = 17 Then yeni = Replace(yeni, " ", "")
                If yeni <> v Then ws.Cells(r, 3).Value2 = yeni
                If r = 14 And Len(yeni) > 0 Then
                    alici = IRS_HEDEF_ALICI(yeni)
                    If Len(alici) > 0 Then ws.Cells(15, 3).Value2 = alici
                End If
            End If
        End If
    Next r
    On Error GoTo 0
    application.EnableEvents = ev
End Sub

Public Sub AKSORA_IRS_BASLAT()
    Dim ws As Worksheet, g(0 To 6) As String, i As Long, tamam As Boolean, ev As Boolean, irsz As Boolean
    Set ws = ADM_WS(IR_SAYFA)
    If ws Is Nothing Then Exit Sub
    For i = 0 To 6
        g(i) = Trim$(CStr(ws.Cells(12 + i, 3).Value2))
    Next i
    If Len(g(1)) = 0 Then
        MsgBox "Bono numarasýný yaz.", vbExclamation, "AKSORA | ÝRSALÝYE"
        ws.Range("C13").Select
        Exit Sub
    End If
    irsz = IR_IRSALIYESIZ(g(0))
    ' TC ekranda kalmaz: okununca kutudan silinir.
    ev = application.EnableEvents: application.EnableEvents = False
    ws.Range("C17").Value2 = vbNullString
    application.EnableEvents = ev
    tamam = IRS_CALISTIR(g(1), g(2), g(3), g(4), g(5), g(6), irsz)
    If tamam Then
        ev = application.EnableEvents: application.EnableEvents = False
        For i = 1 To 6
            ws.Cells(12 + i, 3).Value2 = vbNullString
        Next i
        application.EnableEvents = ev
    End If
    On Error Resume Next
    IR_GOSTER False
    ws.Range("C13").Select
    On Error GoTo 0
End Sub

Public Sub AKSORA_IRS_TEMIZLE()
    Dim ws As Worksheet, i As Long, ev As Boolean
    Set ws = ADM_WS(IR_SAYFA)
    If ws Is Nothing Then Exit Sub
    ev = application.EnableEvents: application.EnableEvents = False
    For i = 1 To 6
        ws.Cells(12 + i, 3).Value2 = vbNullString
    Next i
    ws.Range("C12").Value2 = "ÝRSALÝYELÝ"
    application.EnableEvents = ev
    AKSORA_IRS_DEGISTI ws.Range("C12")
    ws.Range("C13").Select
End Sub

Public Sub AKSORA_IRS_YENILE()
    On Error Resume Next
    IR_GOSTER False
    On Error GoTo 0
End Sub
