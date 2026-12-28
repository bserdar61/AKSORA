Attribute VB_Name = "modSAP"
Option Explicit

Private mSAPDetay As Object

' --- Otomatik cikis / e-irsaliye / giris (bono) ---
Private Declare PtrSafe Sub IRS_Sleep Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
Private Const IRS_HAFIZA As String = "_IRS_HAFIZA"
Private Const IRS_GECMIS As String = "_IRS_GECMIS"
Private Const IRS_BUKRS As String = "7150"
Private Const IRS_DENEME_SAYI As Long = 3
Private Const IRS_ADIMLAR As String = "BASLADI,ONAY,FORM,CIKIS,CIKIS_CIKTI,IRSALIYE,IRS_NO,GIRIS,TAMAM"

'==========================================================
' AKSORA
' modSAP
'
' MERKEZÝ SAP BAÐLANTI MOTORU
'
' Sistemler:
' CDP -> SystemName = CDP
' EPP -> SystemName = EPP
'
' Amaç:
' - SAP GUI açýk mý kontrol etmek
' - Tüm açýk SAP baðlantýlarýný taramak
' - Ýstenen sistemi (CDP / EPP) özellikle bulmak
' - Yanlýþ SAP oturumunun kullanýlmasýný engellemek
' - Kullanýcý bilgisi göstermemek
'
' Bu modül þu aþamada:
' - MB52 çalýþtýrmaz
' - SAP ekranýna veri yazmaz
' - Excel stok verisine dokunmaz
'==========================================================

'==========================================================
' HEDEF SAP SESSION AL
'
' Örnek:
'
' Set session = SAP_SESSION_AL("CDP", hata)
' Set session = SAP_SESSION_AL("EPP", hata)
'
' HedefSistem boþ býrakýlýrsa kullanýlabilir ilk
' SAP oturumunu döndürür.
'==========================================================
Private mCDPSession As Object
Private mEPPSession As Object

Public Sub SAP_OTURUM_ONBELLEK_TEMIZLE()
    Set mCDPSession = Nothing
    Set mEPPSession = Nothing
End Sub

Private Function SAP_ONBELLEK_GECERLI( _
    ByVal Oturum As Object, _
    ByVal BeklenenSistem As String) As Boolean

    Dim GercekSistem As String
    On Error GoTo Cikis
    If Oturum Is Nothing Then Exit Function
    GercekSistem = UCase$(Trim$(CStr(Oturum.Info.SystemName)))
    If GercekSistem <> BeklenenSistem Then Exit Function
    SAP_ONBELLEK_GECERLI = True
Cikis:
End Function

Public Function SAP_SESSION_AL( _
Optional ByVal HedefSistem As String = "", _
Optional ByRef hataMesaji As String = "") As Object

Dim SapGuiAuto As Object
Dim SAPApp As Object
Dim SAPConnection As Object
Dim SAPSession As Object

Dim BaglantiSayisi As Long
Dim OturumSayisi As Long

Dim SistemAdi As String

Dim i As Long
Dim j As Long

On Error GoTo Hata

hataMesaji = vbNullString
' Yayin (izleme) kopyasinda SAP'ye baglanilmaz.
If AKSORA_YAYIN_MODU() Then
    hataMesaji = "Bu AKSORA yayýn kopyasýdýr (izleme modu); SAP güncellemesi kapalýdýr."
    Set SAP_SESSION_AL = Nothing
    Exit Function
End If
HedefSistem = UCase$(Trim$(HedefSistem))

' Ayný SAP oturumunu yeniden kullan; kopmuþsa normal taramaya dön.
Select Case HedefSistem
    Case "CDP"
        If SAP_ONBELLEK_GECERLI(mCDPSession, "CDP") Then
            Set SAP_SESSION_AL = mCDPSession
            Exit Function
        End If
        Set mCDPSession = Nothing
    Case "EPP"
        If SAP_ONBELLEK_GECERLI(mEPPSession, "EPP") Then
            Set SAP_SESSION_AL = mEPPSession
            Exit Function
        End If
        Set mEPPSession = Nothing
End Select

'======================================================
' 1. SAP GUI NESNESÝNÝ AL
'======================================================

Set SapGuiAuto = Nothing

On Error Resume Next

Err.Clear
Set SapGuiAuto = GetObject("SAPGUI")

If Err.Number <> 0 Then
    Err.Clear
    Set SapGuiAuto = Nothing
End If

On Error GoTo Hata

If SapGuiAuto Is Nothing Then

    hataMesaji = "SAP GUI açýk deðil."

    Set SAP_SESSION_AL = Nothing
    Exit Function

End If

'======================================================
' 2. SAP SCRIPTING ENGINE
'======================================================

Set SAPApp = Nothing

On Error Resume Next

Err.Clear
Set SAPApp = SapGuiAuto.GetScriptingEngine

If Err.Number <> 0 Then

    Err.Clear
    Set SAPApp = Nothing

End If

On Error GoTo Hata

If SAPApp Is Nothing Then

    hataMesaji = _
        "SAP GUI açýk ancak Scripting Engine'e baðlanýlamadý."

    Set SAP_SESSION_AL = Nothing
    Exit Function

End If

'======================================================
' 3. BAÐLANTI SAYISINI AL
'======================================================

BaglantiSayisi = 0

On Error Resume Next

Err.Clear
BaglantiSayisi = SAPApp.Children.Count

If Err.Number <> 0 Then

    Err.Clear
    BaglantiSayisi = 0

End If

On Error GoTo Hata

If BaglantiSayisi <= 0 Then

    hataMesaji = _
        "SAP GUI açýk ancak aktif SAP baðlantýsý bulunamadý."

    Set SAP_SESSION_AL = Nothing
    Exit Function

End If

'======================================================
' 4. TÜM BAÐLANTILARI VE OTURUMLARI TARA
'======================================================

For i = 0 To BaglantiSayisi - 1

    Set SAPConnection = Nothing

    On Error Resume Next

    Err.Clear

    Set SAPConnection = _
        SAPApp.Children(CLng(i))

    If Err.Number <> 0 Then

        Err.Clear
        Set SAPConnection = Nothing

    End If

    On Error GoTo Hata

    If Not SAPConnection Is Nothing Then

        OturumSayisi = 0

        On Error Resume Next

        Err.Clear
        OturumSayisi = _
            SAPConnection.Children.Count

        If Err.Number <> 0 Then

            Err.Clear
            OturumSayisi = 0

        End If

        On Error GoTo Hata

        If OturumSayisi > 0 Then

            For j = 0 To OturumSayisi - 1

                Set SAPSession = Nothing

                On Error Resume Next

                Err.Clear

                Set SAPSession = _
                    SAPConnection.Children(CLng(j))

                If Err.Number <> 0 Then

                    Err.Clear
                    Set SAPSession = Nothing

                End If

                On Error GoTo Hata

                If Not SAPSession Is Nothing Then

                    SistemAdi = vbNullString

                    On Error Resume Next

                    Err.Clear
                    SistemAdi = _
                        CStr(SAPSession.Info.SystemName)

                    If Err.Number <> 0 Then

                        Err.Clear
                        SistemAdi = vbNullString

                    End If

                    On Error GoTo Hata

                    SistemAdi = _
                        UCase$(Trim$(SistemAdi))

                    '----------------------------------
                    ' Hedef belirtilmediyse ilk
                    ' kullanýlabilir Session'ý döndür.
                    '----------------------------------
                    If Len(HedefSistem) = 0 Then

                        Set SAP_SESSION_AL = SAPSession
                        Exit Function

                    End If

                    '----------------------------------
                    ' Ýstenen sistem bulundu.
                    '----------------------------------
                    If SistemAdi = HedefSistem Then

                        If HedefSistem = "CDP" Then Set mCDPSession = SAPSession
                        If HedefSistem = "EPP" Then Set mEPPSession = SAPSession
                        Set SAP_SESSION_AL = SAPSession
                        Exit Function

                    End If

                End If

            Next j

        End If

    End If

Next i

'======================================================
' 5. HEDEF BULUNAMADI
'======================================================

If Len(HedefSistem) > 0 Then

    hataMesaji = _
        HedefSistem & _
        " SAP sistemi açýk deðil veya aktif oturum bulunamadý."

Else

    hataMesaji = _
        "Kullanýlabilir aktif SAP oturumu bulunamadý."

End If

Set SAP_SESSION_AL = Nothing

Exit Function

Hata:

hataMesaji = _
    "SAP baðlantýsý kontrol edilirken hata oluþtu." & _
    vbCrLf & _
    "Hata No: " & Err.Number & _
    vbCrLf & _
    "Açýklama: " & Err.Description

Set SAP_SESSION_AL = Nothing

End Function

'==========================================================
' BELÝRLÝ BÝR SAP SÝSTEMÝ AÇIK MI?
'
' Örnek:
' SAP_SISTEM_ACIK_MI("CDP")
' SAP_SISTEM_ACIK_MI("EPP")
'==========================================================
Public Function SAP_SISTEM_ACIK_MI( _
ByVal HedefSistem As String) As Boolean

Dim SAPSession As Object
Dim hataMesaji As String

On Error GoTo Hata

Set SAPSession = _
    SAP_SESSION_AL(HedefSistem, hataMesaji)

SAP_SISTEM_ACIK_MI = _
    Not SAPSession Is Nothing

Exit Function

Hata:

SAP_SISTEM_ACIK_MI = False

End Function

'==========================================================
' HERHANGÝ BÝR SAP BAÐLANTISI VAR MI?
'==========================================================
Public Function SAP_BAGLANTI_VAR_MI() As Boolean

Dim SAPSession As Object
Dim hataMesaji As String

On Error GoTo Hata

Set SAPSession = _
    SAP_SESSION_AL("", hataMesaji)

SAP_BAGLANTI_VAR_MI = _
    Not SAPSession Is Nothing

Exit Function

Hata:

SAP_BAGLANTI_VAR_MI = False

End Function

'==========================================================
' SAP SÝSTEM TESTÝ
'
' HedefSistem:
' CDP veya EPP
'==========================================================
Public Sub SAP_SISTEM_TEST( _
ByVal HedefSistem As String)

Dim SAPSession As Object
Dim hataMesaji As String

Dim SistemAdi As String
Dim ClientNo As String
Dim Transaction As String

Dim GecenSure As Double

On Error GoTo Hata

HedefSistem = _
    UCase$(Trim$(HedefSistem))

If HedefSistem <> "CDP" And _
   HedefSistem <> "EPP" Then

    MsgBox _
        "Geçersiz SAP sistem adý." & _
        vbCrLf & vbCrLf & _
        "Geçerli deðerler: CDP veya EPP", _
        vbExclamation, _
        "AKSORA"

    Exit Sub

End If

CORE_ISLEM_BASLAT _
    HedefSistem & " SAP baðlantý kontrolü"

CORE_DURUM _
    HedefSistem & _
    " SAP oturumu aranýyor..."

Set SAPSession = _
    SAP_SESSION_AL(HedefSistem, hataMesaji)

If SAPSession Is Nothing Then

    GecenSure = CORE_ISLEM_BITIR()

    MsgBox _
        HedefSistem & _
        " SAP baðlantýsý bulunamadý." & _
        vbCrLf & vbCrLf & _
        hataMesaji, _
        vbExclamation, _
        "AKSORA - SAP"

    Exit Sub

End If

SistemAdi = vbNullString
ClientNo = vbNullString
Transaction = vbNullString

On Error Resume Next

SistemAdi = _
    CStr(SAPSession.Info.SystemName)

ClientNo = _
    CStr(SAPSession.Info.Client)

Transaction = _
    CStr(SAPSession.Info.Transaction)

On Error GoTo Hata

GecenSure = CORE_ISLEM_BITIR()

MsgBox _
    HedefSistem & _
    " SAP baðlantýsý baþarýyla bulundu." & _
    vbCrLf & vbCrLf & _
    "Sistem     : " & SistemAdi & vbCrLf & _
    "Client     : " & ClientNo & vbCrLf & _
    "Ýþlem      : " & Transaction & vbCrLf & _
    "Kontrol    : " & _
    AKSORA_SAYI_METNI(GecenSure, "0.00") & " sn", _
    vbInformation, _
    "AKSORA - " & HedefSistem

Exit Sub

Hata:

hataMesaji = Err.Description

GecenSure = CORE_ISLEM_BITIR()

MsgBox _
    HedefSistem & _
    " SAP baðlantý testi sýrasýnda hata oluþtu." & _
    vbCrLf & vbCrLf & _
    "Hata No: " & Err.Number & _
    vbCrLf & _
    "Açýklama: " & hataMesaji, _
    vbCritical, _
    "AKSORA"

End Sub

'==========================================================
' CDP TEST
'
' Alt + F8 listesinde görünmesi için parametresiz
' test prosedürü.
'==========================================================
Public Function SAP_DURUM_METNI( _
ByVal HedefSistem As String) As String

If SAP_SISTEM_ACIK_MI(HedefSistem) Then

    SAP_DURUM_METNI = _
        UCase$(Trim$(HedefSistem)) & " BAÐLI"

Else

    SAP_DURUM_METNI = _
        UCase$(Trim$(HedefSistem)) & " BAÐLI DEÐÝL"

End If

End Function


Public Function AKSORA_SAP_BLOK_BOYU(ByVal alv As Object) As Long
    Dim gorunen As Long
    AKSORA_SAP_BLOK_BOYU = 30
    On Error GoTo Cikis
    gorunen = CLng(alv.VisibleRowCount)
    If gorunen < 1 Then Exit Function
    If gorunen > 60 Then gorunen = 60
    AKSORA_SAP_BLOK_BOYU = gorunen
Cikis:
End Function

Public Sub AKSORA_SAP_OLCUM_KAYDET(ByVal il As String, ByVal adim As Long, _
    ByVal satir As Long, ByVal ToplamSure As Double, ByVal kontrolSure As Double)
    On Error Resume Next
    If mSAPDetay Is Nothing Then Set mSAPDetay = CreateObject("Scripting.Dictionary")
    mSAPDetay(il & "|" & CStr(adim)) = Array(satir, ToplamSure, kontrolSure)
    On Error GoTo 0
End Sub

Public Sub AKSORA_SAP_HIZ_OLC()
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Then Exit Sub
    Set mSAPDetay = CreateObject("Scripting.Dictionary")
    AKSORA_BUTUN_ILLERI_GUNCELLE
    AKSORA_SAP_HIZ_RAPORU
End Sub

Public Sub AKSORA_SAP_HIZ_RAPORU()
    Dim il As Variant, etiket As Variant, veri As Variant, adim As Long
    Dim n As Long, adet As Long, sure As Double, kontrol As Double, metin As String
    If mSAPDetay Is Nothing Then
        MsgBox "Önce AKSORA_SAP_HIZ_OLC komutuyla ölçümlü güncelleme yapýn.", vbInformation, "AKSORA | SAP Ölçümü"
        Exit Sub
    End If
    If mSAPDetay.Count = 0 Then
        MsgBox "Ölçülen baþarýlý SAP adýmý yok. Güncelleme iptal edilmiþ veya baþarýsýz olmuþ olabilir.", vbInformation, "AKSORA | SAP Ölçümü"
        Exit Sub
    End If
    etiket = Array("Normal CDP", "Normal EPP", "Ýlçe CDP", "Ýlçe EPP", "Yüklenici CDP", "Yüklenici EPP")
    metin = "Baþarýlý adýmlarýn toplamý (5 il):" & vbCrLf
    Debug.Print "ÝL | ADIM | SATIR | SAP OKUYUCU sn | EK VERÝ KONTROLÜ sn"
    For adim = 1 To 6
        n = 0: adet = 0: sure = 0: kontrol = 0
        For Each il In Array("ARTVIN", "RIZE", "TRABZON", "GUMUSHANE", "GIRESUN")
            If mSAPDetay.Exists(CStr(il) & "|" & CStr(adim)) Then
                veri = mSAPDetay(CStr(il) & "|" & CStr(adim))
                n = n + CLng(veri(0)): sure = sure + CDbl(veri(1))
                kontrol = kontrol + CDbl(veri(2)): adet = adet + 1
                Debug.Print CStr(il) & " | " & CStr(etiket(adim - 1)) & " | " & veri(0) & _
                    " | " & AKSORA_SAYI_METNI(veri(1), "0.000") & " | " & AKSORA_SAYI_METNI(veri(2), "0.000")
            End If
        Next il
        metin = metin & vbCrLf & CStr(etiket(adim - 1)) & ": " & AKSORA_SAYI_METNI(sure, "0.1") & _
            " sn / " & AKSORA_SAYI_METNI(n, "#,##0") & " satýr (" & adet & "/5)"
    Next adim
    metin = metin & vbCrLf & vbCrLf & "Ayrýntýlar Ctrl+G penceresinde. Eksik adýmlar toplama dahil deðil."
    MsgBox metin, vbInformation, "AKSORA | SAP Adým Süreleri"
End Sub


'==========================================================
' OTOMATIK CIKIS / E-IRSALIYE / GIRIS (stok nakil siparisi = bono)
' Kullanici: bono no, sofor, TC, plaka. Gerisi AKSORA:
' ME29N onay -> ZMC114 form -> MIGO cikis -> ZMMP113 -> e-irsaliye
' -> (kullanici 2 kopya basar) -> irsaliye no (MIGO goruntule) -> MIGO giris -> ZMMP113.
' Hafiza (_IRS_HAFIZA): hedef metni, alici, depo, son sofor/TC/plaka (gizli sayfa).
' Gecmis (_IRS_GECMIS): her bononun son tamamlanan adimi; yarim kalan kaldigi yerden surer,
' kaydedilmis bir adim asla tekrar kaydedilmez.
'==========================================================
' Sayfadaki BASLAT dugmesi cagirir (modAKSORA_ANALIZ: IRSALIYE sayfasi).
' hedefG / aliciG / tcG bos olabilir: hafizadan gelir. Donus: True = bono tamamlandi.
Public Function IRS_CALISTIR(ByVal bono As String, ByVal hedefG As String, ByVal aliciG As String, _
    ByVal soforG As String, ByVal tcG As String, ByVal plakaG As String, Optional ByVal irsaliyesiz As Boolean = False) As Boolean
    Dim ses As Object, hata As String, r As Long, k As Long
    Dim hedef As String, alici As String, depo As String, sofor As String, tc As String, plaka As String
    Dim durum As String, cikis As String, irsNo As String, giris As String, kalem As Long, t As String
    Dim deneme As Boolean, wsH As Worksheet, wsG As Worksheet, hr As Long
    If AKSORA_V11_MESGUL Or AKSORA_V13_GECIS Or AKSORA_V13_ACILIS Or AKSORA_ATIL_CALISIYOR Then Exit Function
    On Error GoTo Hata
    bono = Replace(Trim$(bono), " ", "")
    If Not bono Like "##########" Then
        MsgBox "Bono numarasý 10 haneli olmalý (ör. 4910024535).", vbExclamation, "AKSORA | ÝRSALÝYE"
        Exit Function
    End If
    Set wsH = IRS_SAYFA(IRS_HAFIZA, Array("Hedef", "Alýcý", "Depo", "Son þoför", "Son TC", "Son plaka"))
    Set wsG = IRS_SAYFA(IRS_GECMIS, Array("Tarih", "Bono", "Hedef", "Kalem", "Çýkýþ belgesi", "Ýrsaliye no", "Giriþ belgesi", "Durum", "Þoför", "Plaka", "Tür"))
    If Len(CStr(wsG.Range("K1").Value2)) = 0 Then IRS_YAZ wsG, 1, 11, "Tür"
    deneme = (CLng(Val(CStr(wsH.Range("H1").Value2))) < IRS_DENEME_SAYI)
    r = IRS_GECMIS_BUL(wsG, bono)
    If r > 0 Then
        durum = CStr(wsG.Cells(r, 8).Value2)
        If durum = "TAMAM" Then
            MsgBox "Bu bono daha önce tamamlanmýþ." & vbCrLf & "Çýkýþ: " & wsG.Cells(r, 5).Value2 & "   Ýrsaliye: " & wsG.Cells(r, 6).Value2 & "   Giriþ: " & wsG.Cells(r, 7).Value2, vbInformation, "AKSORA | ÝRSALÝYE"
            Exit Function
        End If
    End If
    Set ses = SAP_SESSION_AL("CDP", hata)
    If ses Is Nothing Then
        MsgBox "SAP (CDP) oturumu bulunamadý." & vbCrLf & hata, vbExclamation, "AKSORA | ÝRSALÝYE"
        Exit Function
    End If
    If r > 0 Then
        If MsgBox("Bu bono yarým kalmýþ. Son tamamlanan adým: " & IRS_ADIM_ADI(durum) & vbCrLf & vbCrLf & _
            "Kaldýðý yerden devam edilsin mi? (Tamamlanmýþ adýmlar tekrar yapýlmaz.)", vbYesNo + vbQuestion, "AKSORA | ÝRSALÝYE") <> vbYes Then Exit Function
        hedef = CStr(wsG.Cells(r, 3).Value2): kalem = CLng(Val(CStr(wsG.Cells(r, 4).Value2)))
        cikis = CStr(wsG.Cells(r, 5).Value2): irsNo = CStr(wsG.Cells(r, 6).Value2): giris = CStr(wsG.Cells(r, 7).Value2)
        sofor = CStr(wsG.Cells(r, 9).Value2): plaka = CStr(wsG.Cells(r, 10).Value2)
        irsaliyesiz = (CStr(wsG.Cells(r, 11).Value2) = "IRSALIYESIZ")
        hr = IRS_HEDEF_BUL(wsH, hedef)
        If hr > 0 Then alici = CStr(wsH.Cells(hr, 2).Value2): tc = CStr(wsH.Cells(hr, 5).Value2)
        If Len(aliciG) > 0 Then alici = IRS_BUYUK(aliciG)
        If Len(alici) = 0 Then
            MsgBox "Bu hedefin alýcýsý hafýzada yok: sayfada 'Talep eden kiþi' alanýný doldur.", vbExclamation, "AKSORA | ÝRSALÝYE"
            Exit Function
        End If
        If Right$(durum, 1) = "?" Then
            durum = IRS_YARIM_COZ(wsG, r, durum)
            If Len(durum) = 0 Then Exit Function
            cikis = CStr(wsG.Cells(r, 5).Value2): giris = CStr(wsG.Cells(r, 7).Value2)
        End If
        If IRS_ADIM_NO(durum) < IRS_ADIM_NO("IRSALIYE") And Not irsaliyesiz Then
            If Len(soforG) > 0 Then sofor = soforG
            If Len(plakaG) > 0 Then plaka = plakaG
            If Not IRS_SURUCU_DOGRULA(sofor, tcG, tc, plaka) Then Exit Function
            IRS_YAZ wsG, r, 9, sofor: IRS_YAZ wsG, r, 10, plaka
            If hr > 0 Then IRS_YAZ wsH, hr, 5, tc
        End If
    Else
        sofor = soforG: plaka = plakaG
        If Not irsaliyesiz And (Len(sofor) = 0 Or Len(plakaG) = 0) Then
            MsgBox "Þoför adý soyadý ve plaka gerekli.", vbExclamation, "AKSORA | ÝRSALÝYE"
            Exit Function
        End If
        Application.StatusBar = "AKSORA: bono okunuyor (ME29N)..."
        IRS_ME29N_AC ses, bono
        depo = IRS_DEPO_OKU(ses)
        IRS_GERI ses
        Application.StatusBar = False
        If Len(hedefG) > 0 Then
            hr = IRS_HEDEF_YAZILI(wsH, IRS_BUYUK(hedefG), aliciG, depo)
        Else
            hr = IRS_HEDEF_SEC(wsH, depo)
        End If
        If hr = 0 Then Exit Function
        If Len(aliciG) > 0 Then IRS_YAZ wsH, hr, 2, IRS_BUYUK(aliciG)
        hedef = CStr(wsH.Cells(hr, 1).Value2): alici = CStr(wsH.Cells(hr, 2).Value2)
        tc = CStr(wsH.Cells(hr, 5).Value2)
        If irsaliyesiz Then
            sofor = vbNullString: plaka = vbNullString
            t = "ÝÞLEM: ÝRSALÝYESÝZ (ambarlar arasý aktarým, 351 / 101)" & vbCrLf & vbCrLf & _
                "Bono:  " & bono & vbCrLf & "Hedef:  " & hedef & IIf(Len(depo) > 0, "   (depo " & depo & ")", "") & vbCrLf & _
                "Talep eden (alýcý):  " & alici & vbCrLf & vbCrLf & _
                "AKSORA þunlarý yapacak:" & vbCrLf & "1) ME29N bono onayý   2) ZMC114 form çýktýsý" & vbCrLf & _
                "3) MIGO çýkýþ + çýktý   4) MIGO giriþ + çýktý" & vbCrLf & "E-irsaliye KESÝLMEZ." & vbCrLf & vbCrLf & _
                IIf(deneme, "Deneme dönemi: her Kaydet'ten önce ekraný sana gösterip soracak." & vbCrLf & vbCrLf, "") & "Onaylýyor musun?"
        Else
            If Not IRS_SURUCU_DOGRULA(sofor, tcG, tc, plaka) Then Exit Function
            t = "ÝÞLEM: ÝRSALÝYELÝ" & vbCrLf & vbCrLf & _
            "Bono:  " & bono & vbCrLf & "Hedef:  " & hedef & IIf(Len(depo) > 0, "   (depo " & depo & ")", "") & vbCrLf & _
            "Talep eden (alýcý):  " & alici & vbCrLf & "Þoför:  " & sofor & vbCrLf & "TC:  " & IRS_MASKE(tc) & vbCrLf & "Plaka:  " & plaka & vbCrLf & vbCrLf & _
            "AKSORA þunlarý yapacak:" & vbCrLf & "1) ME29N bono onayý   2) ZMC114 form çýktýsý" & vbCrLf & _
            "3) MIGO çýkýþ + çýktý   4) E-irsaliye (2 kopyayý sen basacaksýn)" & vbCrLf & "5) MIGO giriþ + çýktý" & vbCrLf & vbCrLf & _
            IIf(deneme, "Deneme dönemi: her Kaydet'ten önce ekraný sana gösterip soracak." & vbCrLf & vbCrLf, "") & "Onaylýyor musun?"
        End If
        If MsgBox(t, vbYesNo + vbQuestion + vbDefaultButton2, "AKSORA | ÝRSALÝYE – ONAY") <> vbYes Then Exit Function
        If Not irsaliyesiz Then IRS_YAZ wsH, hr, 4, sofor: IRS_YAZ wsH, hr, 5, tc: IRS_YAZ wsH, hr, 6, plaka
        r = wsG.Cells(wsG.Rows.Count, 2).End(xlUp).Row + 1
        IRS_YAZ wsG, r, 1, Format$(Now, "dd.mm.yyyy hh:nn"): IRS_YAZ wsG, r, 2, "'" & bono: IRS_YAZ wsG, r, 3, hedef
        IRS_YAZ wsG, r, 9, sofor: IRS_YAZ wsG, r, 10, plaka
        IRS_YAZ wsG, r, 11, IIf(irsaliyesiz, "IRSALIYESIZ", "IRSALIYELI")
        durum = "BASLADI": IRS_YAZ wsG, r, 8, durum
    End If

    For k = IRS_ADIM_NO(durum) + 1 To IRS_ADIM_NO("TAMAM")
        Select Case IRS_ADIM(k)
            Case "ONAY"
                Application.StatusBar = "AKSORA: bono onayý (ME29N)..."
                t = IRS_ONAYLA(ses, bono, deneme)
                If Len(t) > 0 Then
                    If MsgBox("Bono otomatik onaylanamadý:" & vbCrLf & t & vbCrLf & vbCrLf & _
                        "Bonoyu ME29N'de kendin onayla, sonra Evet'e bas; AKSORA devam eder." & vbCrLf & "Hayýr: dur.", vbYesNo + vbExclamation, "AKSORA | ÝRSALÝYE") <> vbYes Then GoTo IrsDur
                End If
            Case "FORM"
                Application.StatusBar = "AKSORA: stok nakil formu çýktýsý (ZMC114)..."
                IRS_YAZDIR ses, "ZMC114", "P_EBELN", bono
            Case "CIKIS"
                Application.StatusBar = "AKSORA: MIGO çýkýþ..."
                cikis = IRS_MIGO_KAYDET(ses, "A07", bono, hedef, alici, "", deneme, kalem, 0, wsG, r)
                IRS_YAZ wsG, r, 4, kalem: IRS_YAZ wsG, r, 5, "'" & cikis
            Case "CIKIS_CIKTI"
                Application.StatusBar = "AKSORA: çýkýþ belgesi çýktýsý (ZMMP113)..."
                IRS_YAZDIR ses, "ZMMP113", "P_MBLNR", cikis
            Case "IRSALIYE"
                If Not irsaliyesiz Then
                    Application.StatusBar = "AKSORA: e-irsaliye..."
                    IRS_EIRSALIYE ses, cikis, plaka, tc, sofor, wsG, r
                End If
            Case "IRS_NO"
                If Not irsaliyesiz Then
                    Application.StatusBar = "AKSORA: irsaliye numarasý okunuyor (MIGO)..."
                    irsNo = IRS_IRSALIYE_NO(ses, cikis)
                    If Len(irsNo) = 0 Then GoTo IrsDur
                    IRS_YAZ wsG, r, 6, irsNo
                End If
            Case "GIRIS"
                Application.StatusBar = "AKSORA: MIGO giriþ..."
                giris = IRS_MIGO_KAYDET(ses, "A01", bono, hedef, alici, irsNo, deneme, 0, kalem, wsG, r)
                IRS_YAZ wsG, r, 7, "'" & giris
            Case "TAMAM"
                Application.StatusBar = "AKSORA: giriþ belgesi çýktýsý (ZMMP113)..."
                IRS_YAZDIR ses, "ZMMP113", "P_MBLNR", giris
                IRS_YAZ wsH, 1, 8, CLng(Val(CStr(wsH.Range("H1").Value2))) + 1
        End Select
        IRS_YAZ wsG, r, 8, IRS_ADIM(k)
    Next k
    Application.StatusBar = False
    MsgBox "Bono tamamlandý." & vbCrLf & vbCrLf & "Çýkýþ belgesi:  " & cikis & vbCrLf & "Ýrsaliye no:  " & IIf(irsaliyesiz, "(irsaliyesiz aktarým)", irsNo) & vbCrLf & _
        "Giriþ belgesi:  " & giris & vbCrLf & "Kalem:  " & kalem, vbInformation, "AKSORA | ÝRSALÝYE"
    IRS_CALISTIR = True
    Exit Function
IrsDur:
    Application.StatusBar = False
    MsgBox "Durduruldu. Ayný bono numarasýyla tekrar baþlatýnca kaldýðý yerden devam eder.", vbInformation, "AKSORA | ÝRSALÝYE"
    Exit Function
Hata:
    t = Err.Description
    Application.StatusBar = False
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE hata | bono " & bono & " | " & t
    MsgBox "Ýþlem durdu:" & vbCrLf & t & vbCrLf & vbCrLf & _
        "Tamamlanan adýmlar kayýtlý. Ayný bono numarasýyla tekrar baþlatýnca kaldýðý yerden devam eder.", vbExclamation, "AKSORA | ÝRSALÝYE"
End Function

' Sayfa icin: durum kodunun okunur metni.
Public Function IRS_DURUM_METNI(ByVal durum As String) As String
    If durum = "TAMAM" Then IRS_DURUM_METNI = "TAMAMLANDI": Exit Function
    IRS_DURUM_METNI = "YARIM: " & IRS_ADIM_ADI(durum)
End Function

' Sayfada yazilan hedef: hafizada varsa o satir, yoksa yeni satir (alici gerekli).
Private Function IRS_HEDEF_YAZILI(ByVal ws As Worksheet, ByVal hedef As String, ByVal aliciG As String, ByVal depo As String) As Long
    Dim r As Long
    r = IRS_HEDEF_BUL(ws, hedef)
    If r = 0 Then
        If Len(aliciG) = 0 Then
            MsgBox "'" & hedef & "' hafýzada yok: 'Talep eden kiþi (alýcý)' alanýný da doldur (ör. N.ÖZTÜRK).", vbExclamation, "AKSORA | ÝRSALÝYE"
            Exit Function
        End If
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        IRS_YAZ ws, r, 1, hedef: IRS_YAZ ws, r, 2, IRS_BUYUK(aliciG)
    End If
    If Len(depo) > 0 Then
        If InStr(1, ";" & CStr(ws.Cells(r, 3).Value2) & ";", ";" & depo & ";", vbTextCompare) = 0 Then
            IRS_YAZ ws, r, 3, IIf(Len(CStr(ws.Cells(r, 3).Value2)) > 0, CStr(ws.Cells(r, 3).Value2) & ";", "") & depo
        End If
    End If
    IRS_HEDEF_YAZILI = r
End Function

' Sayfadan gelen sofor / TC / plaka: bicim kontrolu. tcG bossa sonTc (hafiza) onayla kullanilir.
Private Function IRS_SURUCU_DOGRULA(ByRef sofor As String, ByVal tcG As String, ByRef tc As String, ByRef plaka As String) As Boolean
    Dim s As String
    sofor = IRS_BUYUK(sofor)
    If Len(sofor) < 3 Then MsgBox "Þoför adý soyadý gerekli.", vbExclamation, "AKSORA | ÝRSALÝYE": Exit Function
    s = Replace(Trim$(tcG), " ", "")
    If Len(s) = 0 Then
        If Len(tc) <> 11 Then MsgBox "Þoförün TC numarasýný yaz.", vbExclamation, "AKSORA | ÝRSALÝYE": Exit Function
        If MsgBox("TC boþ: bu hedefte son kullanýlan TC (" & IRS_MASKE(tc) & ") kullanýlsýn mý?" & vbCrLf & "Þoför: " & sofor, _
            vbYesNo + vbQuestion, "AKSORA | ÝRSALÝYE") <> vbYes Then Exit Function
    Else
        If Not IRS_TC_GECERLI(s) Then
            If MsgBox("TC numarasý geçersiz görünüyor (11 hane ve kontrol hanesi tutmuyor)." & vbCrLf & "Yine de bu numara kullanýlsýn mý?", _
                vbYesNo + vbExclamation + vbDefaultButton2, "AKSORA | ÝRSALÝYE") <> vbYes Then Exit Function
        End If
        tc = s
    End If
    s = Replace(Replace(IRS_BUYUK(plaka), " ", ""), "-", "")
    If Len(s) = 0 Then MsgBox "Plaka gerekli.", vbExclamation, "AKSORA | ÝRSALÝYE": Exit Function
    If Not ((s Like "##[A-Z]#*" Or s Like "##[A-Z][A-Z]#*" Or s Like "##[A-Z][A-Z][A-Z]#*") And Len(s) >= 5 And Len(s) <= 9) Then
        If MsgBox("Plaka biçimi alýþýlmýþýn dýþýnda: " & s & vbCrLf & "Yine de kullanýlsýn mý?", vbYesNo + vbExclamation + vbDefaultButton2, "AKSORA | ÝRSALÝYE") <> vbYes Then Exit Function
    End If
    plaka = s
    IRS_SURUCU_DOGRULA = True
End Function

' --- adimlar ---
Private Function IRS_ADIM(ByVal k As Long) As String
    IRS_ADIM = Split(IRS_ADIMLAR, ",")(k)
End Function

Private Function IRS_ADIM_NO(ByVal ad As String) As Long
    Dim a As Variant, i As Long
    a = Split(IRS_ADIMLAR, ",")
    For i = 0 To UBound(a)
        If a(i) = ad Then IRS_ADIM_NO = i: Exit Function
    Next i
    IRS_ADIM_NO = 0
End Function

Private Function IRS_ADIM_ADI(ByVal ad As String) As String
    Select Case ad
        Case "BASLADI": IRS_ADIM_ADI = "baþlatýldý (henüz SAP iþlemi yok)"
        Case "ONAY": IRS_ADIM_ADI = "bono onayý"
        Case "FORM": IRS_ADIM_ADI = "stok nakil formu çýktýsý"
        Case "CIKIS": IRS_ADIM_ADI = "MIGO çýkýþ"
        Case "CIKIS_CIKTI": IRS_ADIM_ADI = "çýkýþ belgesi çýktýsý"
        Case "IRSALIYE": IRS_ADIM_ADI = "e-irsaliye"
        Case "IRS_NO": IRS_ADIM_ADI = "irsaliye numarasý"
        Case "GIRIS": IRS_ADIM_ADI = "MIGO giriþ"
        Case "CIKIS?": IRS_ADIM_ADI = "MIGO çýkýþ Kaydet'e basýldý, belge no okunamadý"
        Case "GIRIS?": IRS_ADIM_ADI = "MIGO giriþ Kaydet'e basýldý, belge no okunamadý"
        Case "IRSALIYE?": IRS_ADIM_ADI = "e-irsaliye çalýþtýrýldý, sonucu kesin deðil"
        Case Else: IRS_ADIM_ADI = ad
    End Select
End Function

' Kaydet'e basildiktan sonra kesilen adim: kullanicidan SAP'deki sonucu ister. Donus: yeni durum ("" = dur).
Private Function IRS_YARIM_COZ(ByVal wsG As Worksheet, ByVal r As Long, ByVal durum As String) As String
    Dim no As String
    Select Case durum
        Case "CIKIS?", "GIRIS?"
            no = IRS_SOR("Önceki denemede " & IIf(durum = "CIKIS?", "ÇIKIÞ", "GÝRÝÞ") & " için Kaydet'e basýldý ama belge numarasý okunamadý." & vbCrLf & vbCrLf & _
                "SAP'de (MB51) kontrol et:" & vbCrLf & "- Kaydedildiyse belge numarasýný yaz." & vbCrLf & "- Kaydedilmediyse 0 yaz (adým tekrar yapýlýr).", "")
            If Len(no) = 0 Then Exit Function
            If no = "0" Then
                IRS_YARIM_COZ = IRS_ADIM(IRS_ADIM_NO(Left$(durum, Len(durum) - 1)) - 1)
            ElseIf Len(IRS_BELGE_NO(no)) = 10 Then
                IRS_YAZ wsG, r, IIf(durum = "CIKIS?", 5, 7), "'" & IRS_BELGE_NO(no)
                IRS_YARIM_COZ = Left$(durum, Len(durum) - 1)
            Else
                MsgBox "Belge numarasý 10 haneli olmalý.", vbExclamation, "AKSORA | ÝRSALÝYE"
                Exit Function
            End If
        Case "IRSALIYE?"
            Select Case MsgBox("Önceki denemede e-irsaliye çalýþtýrýldý ama sonucu kesin deðil." & vbCrLf & vbCrLf & _
                "E-irsaliye oluþtu mu? (Çýkýþ belgesinin Malzeme fiþi alanýnda irsaliye no varsa oluþmuþtur.)" & vbCrLf & _
                "Evet: oluþtu, devam.   Hayýr: oluþmadý, tekrar yapýlsýn.", vbYesNoCancel + vbQuestion, "AKSORA | ÝRSALÝYE")
                Case vbYes: IRS_YARIM_COZ = "IRSALIYE"
                Case vbNo: IRS_YARIM_COZ = "CIKIS_CIKTI"
            End Select
    End Select
    If Len(IRS_YARIM_COZ) > 0 Then IRS_YAZ wsG, r, 8, IRS_YARIM_COZ
End Function

' --- girdiler ---
Private Function IRS_SOR(ByVal soru As String, ByVal varsayilan As String) As String
    Dim s As String
    s = InputBox(soru, "AKSORA | ÝRSALÝYE", varsayilan)
    If StrPtr(s) = 0 Then Exit Function
    IRS_SOR = Trim$(s)
End Function

Private Function IRS_BUYUK(ByVal s As String) As String
    s = Replace(s, "i", "Ý"): s = Replace(s, "ý", "I")
    IRS_BUYUK = UCase$(Trim$(s))
    Do While InStr(IRS_BUYUK, "  ") > 0
        IRS_BUYUK = Replace(IRS_BUYUK, "  ", " ")
    Loop
End Function


Private Function IRS_TC_GECERLI(ByVal s As String) As Boolean
    Dim d(1 To 11) As Long, i As Long, tek As Long, cift As Long, top10 As Long
    If Len(s) <> 11 Then Exit Function
    If Not s Like "###########" Then Exit Function
    For i = 1 To 11
        d(i) = CLng(Mid$(s, i, 1))
    Next i
    If d(1) = 0 Then Exit Function
    tek = d(1) + d(3) + d(5) + d(7) + d(9)
    cift = d(2) + d(4) + d(6) + d(8)
    If ((tek * 7 - cift) Mod 10 + 10) Mod 10 <> d(10) Then Exit Function
    For i = 1 To 10
        top10 = top10 + d(i)
    Next i
    IRS_TC_GECERLI = (top10 Mod 10 = d(11))
End Function

Private Function IRS_MASKE(ByVal tc As String) As String
    If Len(tc) < 5 Then IRS_MASKE = tc: Exit Function
    IRS_MASKE = Left$(tc, 2) & String$(Len(tc) - 4, "*") & Right$(tc, 2)
End Function

' --- hafiza / gecmis sayfalari ---
Private Function IRS_SAYFA(ByVal ad As String, ByVal basliklar As Variant) As Worksheet
    Dim ws As Worksheet, ak As Object, ev As Boolean, su As Boolean, i As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ad)
    On Error GoTo 0
    If Not ws Is Nothing Then Set IRS_SAYFA = ws: Exit Function
    ev = Application.EnableEvents: su = Application.ScreenUpdating
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Set ak = ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = ad
    For i = 0 To UBound(basliklar)
        ws.Cells(1, i + 1).Value2 = basliklar(i)
    Next i
    ws.Columns("A:J").NumberFormat = "@"
    ws.Visible = xlSheetVeryHidden
    On Error Resume Next
    ak.Activate
    On Error GoTo 0
    Application.EnableEvents = ev: Application.ScreenUpdating = su
    Set IRS_SAYFA = ws
End Function

Private Sub IRS_YAZ(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal v As Variant)
    Dim ev As Boolean
    ev = Application.EnableEvents: Application.EnableEvents = False
    ws.Cells(r, c).Value2 = v
    Application.EnableEvents = ev
End Sub

Private Function IRS_GECMIS_BUL(ByVal ws As Worksheet, ByVal bono As String) As Long
    Dim r As Long
    For r = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row To 2 Step -1
        If CStr(ws.Cells(r, 2).Value2) = bono Then IRS_GECMIS_BUL = r: Exit Function
    Next r
End Function

Private Function IRS_HEDEF_BUL(ByVal ws As Worksheet, ByVal hedef As String) As Long
    Dim r As Long
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If StrComp(CStr(ws.Cells(r, 1).Value2), hedef, vbTextCompare) = 0 Then IRS_HEDEF_BUL = r: Exit Function
    Next r
End Function

' Depo kodundan hedefi bulur; yoksa listeden sectirir ya da yeni hedef ekler (bir kez sorulur).
Private Function IRS_HEDEF_SEC(ByVal ws As Worksheet, ByVal depo As String) As Long
    Dim r As Long, son As Long, liste As String, s As String, hedef As String, alici As String
    son = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If Len(depo) > 0 Then
        For r = 2 To son
            If InStr(1, ";" & CStr(ws.Cells(r, 3).Value2) & ";", ";" & depo & ";", vbTextCompare) > 0 Then IRS_HEDEF_SEC = r: Exit Function
        Next r
    End If
    For r = 2 To son
        liste = liste & vbCrLf & (r - 1) & ")  " & ws.Cells(r, 1).Value2 & "  –  " & ws.Cells(r, 2).Value2
    Next r
    If Len(liste) > 700 Then liste = Left$(liste, 700) & vbCrLf & "..."
    s = IRS_SOR(IIf(Len(depo) > 0, "Bu bononun alýcý deposu (" & depo & ") henüz hafýzada yok.", "Bononun alýcý deposu okunamadý.") & vbCrLf & _
        IIf(Len(liste) > 0, "Listeden numara seç ya da yeni hedefin baþlýk metnini yaz:" & liste, "Hedefin baþlýk metnini yaz (ör. MERKEZ KA):"), "")
    If Len(s) = 0 Then Exit Function
    If IsNumeric(s) And Len(s) <= 3 Then
        r = CLng(s) + 1
        If r < 2 Or r > son Then MsgBox "Listede böyle bir numara yok.", vbExclamation, "AKSORA | ÝRSALÝYE": Exit Function
    Else
        hedef = IRS_BUYUK(s)
        r = IRS_HEDEF_BUL(ws, hedef)
        If r = 0 Then
            alici = IRS_SOR("Hedef: " & hedef & vbCrLf & "Mal alýcýsý (MIGO'daki alýcý, ör. N.ÖZTÜRK):", "")
            If Len(alici) = 0 Then Exit Function
            r = son + 1
            IRS_YAZ ws, r, 1, hedef: IRS_YAZ ws, r, 2, IRS_BUYUK(alici)
        End If
    End If
    If Len(depo) > 0 Then
        If InStr(1, ";" & CStr(ws.Cells(r, 3).Value2) & ";", ";" & depo & ";", vbTextCompare) = 0 Then
            IRS_YAZ ws, r, 3, IIf(Len(CStr(ws.Cells(r, 3).Value2)) > 0, CStr(ws.Cells(r, 3).Value2) & ";", "") & depo
        End If
    End If
    IRS_HEDEF_SEC = r
End Function

' --- SAP yardimcilari ---
Private Sub IRS_BEKLE(ByVal ses As Object)
    Dim b As Double
    b = Timer
    Do While ses.Busy
        DoEvents: IRS_Sleep 50
        If Abs(Timer - b) > 180 Then Err.Raise vbObjectError + 2601, , "SAP 3 dakika içinde yanýt vermedi."
    Loop
End Sub

Private Function IRS_USR(ByVal ses As Object) As Object
    Set IRS_USR = ses.FindById("wnd[0]/usr")
End Function

Private Function IRS_BUL(ByVal kok As Object, ByVal ad As String, Optional ByVal derinlik As Long = 0) As Object
    Dim i As Long, c As Object, alt As Object, adet As Long, kap As Boolean
    If kok Is Nothing Or derinlik > 14 Then Exit Function
    On Error Resume Next
    adet = -1: adet = kok.Children.Count
    For i = 0 To adet - 1
        Set c = Nothing
        Set c = kok.Children.ElementAt(i)
        If c Is Nothing Then Set c = kok.Children(CInt(i))
        If Not c Is Nothing Then
            If UCase$(c.Name) = UCase$(ad) Then Set IRS_BUL = c: Exit Function
            kap = False: kap = c.ContainerType
            If kap Then
                Set alt = Nothing
                Set alt = IRS_BUL(c, ad, derinlik + 1)
                If Not alt Is Nothing Then Set IRS_BUL = alt: Exit Function
            End If
        End If
    Next i
    On Error GoTo 0
End Function

Private Function IRS_NESNE(ByVal ses As Object, ByVal id As String) As Object
    On Error Resume Next
    Set IRS_NESNE = ses.FindById(id, False)
    On Error GoTo 0
End Function

Private Function IRS_MIGO_YOL(ByVal parca As String) As String
    IRS_MIGO_YOL = "wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0002/" & parca
End Function

' Alan: once kayitlardaki tam yollar (hizli, kesin), bulunamazsa ekran agacinda ada gore arama.
Private Function IRS_ALAN(ByVal ses As Object, ByVal ad As String) As Object
    Dim o As Object, aday As Variant, on1 As Variant, h As String, f As String
    h = IRS_MIGO_YOL("subSUB_HEADER:SAPLMIGO:0101/subSUB_HEADER:SAPLMIGO:0100/tabsTS_GOHEAD/tabpOK_GOHEAD_GENERAL/ssubSUB_TS_GOHEAD_GENERAL:SAPLMIGO:")
    f = IRS_MIGO_YOL("subSUB_FIRSTLINE:SAPLMIGO:0011/")
    For Each aday In Array("wnd[0]/usr/", h & "0112/", h & "0110/", h & "0111/", h & "0113/", f, _
        f & "subSUB_FIRSTLINE_REFDOC:SAPLMIGO:2000/", f & "subSUB_FIRSTLINE_REFDOC:SAPLMIGO:2010/", f & "subSUB_FIRSTLINE_REFDOC:SAPLMIGO:2030/")
        For Each on1 In Array("txt", "ctxt", "cmb")
            Set o = IRS_NESNE(ses, CStr(aday) & CStr(on1) & ad)
            If Not o Is Nothing Then Set IRS_ALAN = o: Exit Function
        Next on1
    Next aday
    Set IRS_ALAN = IRS_BUL(IRS_USR(ses), ad)
End Function

Private Sub IRS_ALAN_YAZ(ByVal ses As Object, ByVal ad As String, ByVal deger As String)
    Dim o As Object
    Set o = IRS_ALAN(ses, ad)
    If o Is Nothing Then Err.Raise vbObjectError + 2602, , "SAP alaný bulunamadý: " & ad & "  (" & IRS_EKRAN(ses) & ")"
    o.Text = deger
End Sub

Private Function IRS_ALAN_OKU(ByVal ses As Object, ByVal ad As String) As String
    Dim o As Object
    Set o = IRS_ALAN(ses, ad)
    If Not o Is Nothing Then IRS_ALAN_OKU = Trim$(CStr(o.Text))
End Function

' Hata mesaji ve teshis icin: hangi ekrandayiz.
Private Function IRS_EKRAN(ByVal ses As Object) As String
    Dim t As String, o As Object
    On Error Resume Next
    t = "iþlem " & ses.Info.Transaction & " / ekran " & ses.Info.Program & " " & ses.Info.ScreenNumber
    t = t & " / baþlýk: " & ses.FindById("wnd[0]").Text
    Set o = IRS_NESNE(ses, "wnd[1]")
    If Not o Is Nothing Then t = t & " / açýk pencere: " & o.Text
    If Len(IRS_SBAR(ses)) > 0 Then t = t & " / durum çubuðu: " & IRS_SBAR(ses)
    On Error GoTo 0
    IRS_EKRAN = t
End Function

Private Function IRS_SBAR(ByVal ses As Object) As String
    On Error Resume Next
    IRS_SBAR = Trim$(ses.FindById("wnd[0]/sbar").Text)
    On Error GoTo 0
End Function

Private Sub IRS_SBAR_KONTROL(ByVal ses As Object, ByVal adim As String)
    Dim mt As String
    On Error Resume Next
    mt = ses.FindById("wnd[0]/sbar").MessageType
    On Error GoTo 0
    If mt = "E" Or mt = "A" Then Err.Raise vbObjectError + 2603, , adim & ": " & IRS_SBAR(ses)
End Sub

Private Sub IRS_ISLEM(ByVal ses As Object, ByVal tx As String)
    ses.FindById("wnd[0]/tbar[0]/okcd").Text = "/n" & tx
    ses.FindById("wnd[0]").SendVKey 0
    IRS_BEKLE ses
    If Not ses.FindById("wnd[1]", False) Is Nothing Then
        On Error Resume Next
        ses.FindById("wnd[1]").SendVKey 0: IRS_BEKLE ses
        On Error GoTo 0
    End If
    IRS_SBAR_KONTROL ses, tx & " açýlamadý"
End Sub

Private Sub IRS_GERI(ByVal ses As Object)
    On Error Resume Next
    ses.FindById("wnd[0]/tbar[0]/okcd").Text = "/n"
    ses.FindById("wnd[0]").SendVKey 0
    IRS_BEKLE ses
    On Error GoTo 0
End Sub

Private Function IRS_BELGE_NO(ByVal t As String) As String
    Dim i As Long, n As Long, ch As String
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "#" Then
            n = n + 1
            If n = 10 Then
                If i = Len(t) Then IRS_BELGE_NO = Mid$(t, i - 9, 10): Exit Function
                If Not Mid$(t, i + 1, 1) Like "#" Then IRS_BELGE_NO = Mid$(t, i - 9, 10): Exit Function
            End If
        Else
            n = 0
        End If
    Next i
End Function

Private Function IRS_ONAY_IZIN(ByVal deneme As Boolean, ByVal ne As String) As Boolean
    If Not deneme Then IRS_ONAY_IZIN = True: Exit Function
    IRS_ONAY_IZIN = (MsgBox("Deneme dönemi kontrolü:" & vbCrLf & vbCrLf & ne & vbCrLf & vbCrLf & _
        "SAP ekranýna bak. Her þey doðruysa Evet: KAYDET." & vbCrLf & "Hayýr: kaydetmeden dur.", vbYesNo + vbQuestion + vbDefaultButton2, "AKSORA | ÝRSALÝYE") = vbYes)
End Function

' --- ME29N ---
Private Sub IRS_ME29N_AC(ByVal ses As Object, ByVal bono As String)
    Dim o As Object
    IRS_ISLEM ses, "ME29N"
    ses.FindById("wnd[0]/tbar[1]/btn[17]").Press
    IRS_BEKLE ses
    Set o = IRS_NESNE(ses, "wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-EBELN")
    If o Is Nothing Then Set o = IRS_BUL(IRS_NESNE(ses, "wnd[1]/usr"), "MEPO_SELECT-EBELN")
    If o Is Nothing Then
        AKSORA_SAP_TESHIS_YAZ "IRSALIYE ME29N secim penceresi yok | " & IRS_EKRAN(ses)
        Err.Raise vbObjectError + 2604, , "ME29N: sipariþ seçme penceresi açýlmadý.  (" & IRS_EKRAN(ses) & ")"
    End If
    o.Text = bono
    ses.FindById("wnd[1]").SendVKey 0
    IRS_BEKLE ses
    If Not IRS_NESNE(ses, "wnd[1]") Is Nothing Then Err.Raise vbObjectError + 2605, , "ME29N: bono açýlamadý (" & bono & ").  (" & IRS_EKRAN(ses) & ")"
    IRS_SBAR_KONTROL ses, "ME29N bono " & bono
End Sub

Private Function IRS_DEPO_OKU(ByVal ses As Object) As String
    Dim o As Object, d As String, u As String
    Set o = IRS_BUL(IRS_USR(ses), "MEPO1211-LGORT")
    If Not o Is Nothing Then d = UCase$(Trim$(CStr(o.Text)))
    If Len(d) = 0 Then Exit Function
    Set o = IRS_BUL(IRS_USR(ses), "MEPO1211-NAME1")
    If Not o Is Nothing Then u = Trim$(CStr(o.Text))
    IRS_DEPO_OKU = d & IIf(Len(u) > 0, "@" & Left$(u, 25), "")
End Function

' Onay stratejisi sekmesindeki izgara (kayittaki yol; ekran numarasi degisebildigi icin birkac deneme).
Private Function IRS_ONAY_IZGARA(ByVal ses As Object) As Object
    Dim v As Variant, kok As String, o As Object, sek As Object, alt As String
    alt = "/ssubTABSTRIPCONTROL2SUB:SAPLMERELVI:1100/cntlRELEASE_INFO/shellcont/shell"
    For Each v In Array("0013", "0010", "0015", "0016", "0019", "0020", "0014", "0012", "0011", "0018")
        kok = "wnd[0]/usr/subSUB0:SAPLMEGUI:" & v & "/subSUB1:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102/tabsHEADER_DETAIL/tabpTABHDT11"
        Set sek = IRS_NESNE(ses, kok)
        If Not sek Is Nothing Then
            Set o = IRS_NESNE(ses, kok & alt)
            If o Is Nothing Then
                On Error Resume Next
                sek.Select
                On Error GoTo 0
                IRS_BEKLE ses
                Set o = IRS_NESNE(ses, kok & alt)
            End If
            If Not o Is Nothing Then Set IRS_ONAY_IZGARA = o: Exit Function
        End If
    Next v
    Set o = IRS_BUL(IRS_USR(ses), "RELEASE_INFO")
    If o Is Nothing Then
        Set sek = IRS_BUL(IRS_USR(ses), "TABHDT11")
        If Not sek Is Nothing Then
            On Error Resume Next
            sek.Select
            On Error GoTo 0
            IRS_BEKLE ses
            Set o = IRS_BUL(IRS_USR(ses), "RELEASE_INFO")
        End If
    End If
    If o Is Nothing Then Exit Function
    On Error Resume Next
    Set IRS_ONAY_IZGARA = o.FindById("shellcont/shell")
    On Error GoTo 0
End Function

' Iki seviyeli onay: ustteki sonra alttaki. Onayli satira tiklanmaz (tiklamak onayi geri alabilir).
' Donus: "" = tamam, aksi halde neden.
Private Function IRS_ONAYLA(ByVal ses As Object, ByVal bono As String, ByVal deneme As Boolean) As String
    Dim g As Object, i As Long, n As Long, adet As Long, bilgi As String, ozet As String
    On Error GoTo Hata
    IRS_ME29N_AC ses, bono
    Set g = IRS_ONAY_IZGARA(ses)
    If g Is Nothing Then IRS_ONAYLA = "Onay stratejisi sekmesi bulunamadý (baþlýk bölümü kapalý olabilir).": GoTo Son
    adet = g.RowCount
    If adet = 0 Then IRS_ONAYLA = "Onay tablosunda satýr yok.": GoTo Son
    For i = 0 To adet - 1
        bilgi = IRS_HUCRE_BILGI(g, i)
        AKSORA_SAP_TESHIS_YAZ "IRSALIYE onay satir " & i & " | " & bilgi
        If IRS_ONAYLI_MI(bilgi) Then
            ozet = ozet & vbCrLf & (i + 1) & ". seviye: zaten onaylý"
        Else
            g.SetCurrentCell i, "FUNCTION"
            g.ClickCurrentCell
            IRS_BEKLE ses
            n = n + 1
            ozet = ozet & vbCrLf & (i + 1) & ". seviye: onay verildi"
            Set g = IRS_ONAY_IZGARA(ses)
            If g Is Nothing Then IRS_ONAYLA = "Onaydan sonra onay tablosu kayboldu.": GoTo Son
        End If
    Next i
    IRS_SBAR_KONTROL ses, "ME29N onay"
    If n = 0 Then GoTo Son
    If Not IRS_ONAY_IZIN(deneme, "Bono " & bono & " onayý:" & ozet) Then Err.Raise vbObjectError + 2606, , "Kullanýcý bono onayýný kaydetmeden durdurdu."
    ses.FindById("wnd[0]/tbar[0]/btn[11]").Press
    IRS_BEKLE ses
    If Not ses.FindById("wnd[1]", False) Is Nothing Then
        If Not ses.FindById("wnd[1]/usr/btnSPOP-VAROPTION1", False) Is Nothing Then
            ses.FindById("wnd[1]/usr/btnSPOP-VAROPTION1").Press
        Else
            ses.FindById("wnd[1]").SendVKey 0
        End If
        IRS_BEKLE ses
    End If
    IRS_SBAR_KONTROL ses, "ME29N kaydet"
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE onay kaydedildi | " & bono & " | " & IRS_SBAR(ses)
Son:
    IRS_GERI ses
    Exit Function
Hata:
    If Err.Number = vbObjectError + 2606 Then
        IRS_GERI ses
        Err.Raise vbObjectError + 2606, , "Kullanýcý bono onayýný kaydetmeden durdurdu."
    End If
    IRS_ONAYLA = Err.Description
    Resume Son
End Function

Private Function IRS_HUCRE_BILGI(ByVal g As Object, ByVal i As Long) As String
    Dim t As String, c As Variant
    On Error Resume Next
    For Each c In Array("FUNCTION", "ICON", "STATUS", "FRGCO", "FRGCT")
        t = t & c & "=" & g.GetCellValue(i, CStr(c)) & "/" & g.GetCellTooltip(i, CStr(c)) & " "
    Next c
    On Error GoTo 0
    IRS_HUCRE_BILGI = t
End Function

Private Function IRS_ONAYLI_MI(ByVal bilgi As String) As Boolean
    Dim a As String
    a = Mid$(bilgi, 1, InStr(bilgi & " ICON=", " ICON=") - 1)
    IRS_ONAYLI_MI = (InStr(1, a, "ptal", vbTextCompare) > 0 Or InStr(a, "PTAL") > 0 Or _
        InStr(1, a, "geri al", vbTextCompare) > 0 Or InStr(1, a, "cancel", vbTextCompare) > 0 Or InStr(1, a, "reset", vbTextCompare) > 0)
End Function

' --- cikti programlari (ZMC114, ZMMP113) ---
Private Sub IRS_YAZDIR(ByVal ses As Object, ByVal tx As String, ByVal alan As String, ByVal deger As String)
    IRS_ISLEM ses, tx
    IRS_ALAN_YAZ ses, alan, deger
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press
    IRS_BEKLE ses
    If Not ses.FindById("wnd[1]", False) Is Nothing Then
        If ses.FindById("wnd[1]/tbar[0]/btn[86]", False) Is Nothing Then Err.Raise vbObjectError + 2607, , tx & ": yazdýr penceresi beklenenden farklý."
        ses.FindById("wnd[1]/tbar[0]/btn[86]").Press
        IRS_BEKLE ses
    End If
    IRS_SBAR_KONTROL ses, tx & " çýktý"
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE cikti " & tx & " " & deger & " | " & IRS_SBAR(ses)
    IRS_GERI ses
End Sub

' --- MIGO ---
Private Function IRS_TABLO(ByVal ses As Object) As Object
    Set IRS_TABLO = IRS_NESNE(ses, IRS_MIGO_YOL("subSUB_ITEMLIST:SAPLMIGO:0200/tblSAPLMIGOTV_GOITEM"))
    If IRS_TABLO Is Nothing Then Set IRS_TABLO = IRS_BUL(IRS_USR(ses), "SAPLMIGOTV_GOITEM")
    If IRS_TABLO Is Nothing Then Err.Raise vbObjectError + 2608, , "MIGO kalem tablosu bulunamadý.  (" & IRS_EKRAN(ses) & ")"
End Function

Private Function IRS_TABLO_YOL(ByVal ses As Object) As String
    Dim id As String
    id = IRS_TABLO(ses).Id
    IRS_TABLO_YOL = Mid$(id, InStr(id, "wnd["))
End Function

' Tablo hucresi: kolon < 0 ise sutun ilk satirda aranir ve kolon'a yazilir.
Private Function IRS_HUCRE(ByVal ses As Object, ByVal ad As String, ByVal satir As Long, ByRef kolon As Long) As Object
    Dim t As String, c As Long, on1 As Variant, o As Object, c1 As Long, c2 As Long
    t = IRS_TABLO_YOL(ses)
    If kolon >= 0 Then
        c1 = kolon: c2 = kolon
    Else
        c1 = 0: c2 = 45
    End If
    For c = c1 To c2
        For Each on1 In Array("txt", "ctxt", "chk", "cmb")
            Set o = IRS_NESNE(ses, t & "/" & CStr(on1) & ad & "[" & c & "," & satir & "]")
            If Not o Is Nothing Then
                kolon = c
                Set IRS_HUCRE = o
                Exit Function
            End If
        Next on1
    Next c
End Function

Private Function IRS_HMETIN(ByVal ses As Object, ByVal ad As String, ByVal satir As Long, ByVal kolon As Long) As String
    Dim c As Object
    If kolon < 0 Then Exit Function
    Set c = IRS_HUCRE(ses, ad, satir, kolon)
    If Not c Is Nothing Then
        On Error Resume Next
        IRS_HMETIN = Trim$(CStr(c.Text))
        On Error GoTo 0
    End If
End Function

' Sutunu sec, ilk satira yaz, "Degeri devral": deger tum kalemlere kopyalanir (kaydirma yok).
Private Sub IRS_DEVRAL(ByVal ses As Object, ByVal ad As String, ByVal deger As String)
    Dim tbl As Object, c As Object, kolon As Long, i As Long, b As Object
    kolon = -1
    Set c = IRS_HUCRE(ses, ad, 0, kolon)
    If c Is Nothing Or kolon < 0 Then Err.Raise vbObjectError + 2609, , "MIGO: " & ad & " sütunu bulunamadý."
    If ad = "GOITEM-TAKE_IT" Then c.Selected = True Else c.Text = deger
    Set tbl = IRS_TABLO(ses)
    On Error Resume Next
    For i = 0 To tbl.Columns.Count - 1
        tbl.Columns.ElementAt(i).Selected = False
    Next i
    On Error GoTo 0
    tbl.Columns.ElementAt(kolon).Selected = True
    Set b = IRS_NESNE(ses, IRS_MIGO_YOL("subSUB_ITEMLIST:SAPLMIGO:0200/subSUB_BUTTONS:SAPLMIGO:0210/btnOK_TAKE_VALUE"))
    If b Is Nothing Then Set b = IRS_BUL(IRS_USR(ses), "OK_TAKE_VALUE")
    If b Is Nothing Then Err.Raise vbObjectError + 2610, , "MIGO: Deðeri devral düðmesi bulunamadý."
    b.Press
    IRS_BEKLE ses
    On Error Resume Next
    IRS_TABLO(ses).Columns.ElementAt(kolon).Selected = False
    On Error GoTo 0
End Sub

' Tum satirlari (kaydirarak) sayar: kalem = malzemesi olan satir, secili = OK isaretli ve alicisi dogru olan.
Private Sub IRS_KALEM_SAY(ByVal ses As Object, ByVal alici As String, ByRef kalem As Long, ByRef secili As Long)
    Dim tbl As Object, n As Long, gor As Long, pos As Long, i As Long, mat As String, c As Object
    Dim kM As Long, kN As Long, kE As Long, kT As Long, kW As Long
    kM = -1: kN = -1: kE = -1: kT = -1: kW = -1
    IRS_HUCRE ses, "GOITEM-MAKTX", 0, kM
    IRS_HUCRE ses, "GOITEM-MATNR", 0, kN
    IRS_HUCRE ses, "GOITEM-ERFMG", 0, kE
    IRS_HUCRE ses, "GOITEM-TAKE_IT", 0, kT
    IRS_HUCRE ses, "GOITEM-WEMPF", 0, kW
    If kT < 0 Or kW < 0 Then Err.Raise vbObjectError + 2617, , "MIGO: OK / alýcý sütunu bulunamadý."
    Set tbl = IRS_TABLO(ses)
    n = tbl.RowCount: gor = tbl.VisibleRowCount
    If gor < 1 Then gor = 1
    kalem = 0: secili = 0
    Do While pos < n
        If pos > 0 Then
            IRS_TABLO(ses).VerticalScrollbar.Position = pos
            IRS_BEKLE ses
        End If
        For i = 0 To gor - 1
            If pos + i >= n Then Exit For
            mat = IRS_HMETIN(ses, "GOITEM-MAKTX", i, kM) & IRS_HMETIN(ses, "GOITEM-MATNR", i, kN) & IRS_HMETIN(ses, "GOITEM-ERFMG", i, kE)
            If Len(mat) > 0 Then
                kalem = kalem + 1
                Set c = IRS_HUCRE(ses, "GOITEM-TAKE_IT", i, kT)
                If Not c Is Nothing Then
                    If c.Selected And StrComp(IRS_HMETIN(ses, "GOITEM-WEMPF", i, kW), alici, vbTextCompare) = 0 Then secili = secili + 1
                End If
            End If
        Next i
        pos = pos + gor
    Loop
    If pos > gor Then
        On Error Resume Next
        IRS_TABLO(ses).VerticalScrollbar.Position = 0
        IRS_BEKLE ses
        On Error GoTo 0
    End If
End Sub

' eylem A07 = mal cikisi (351), A01 = mal girisi (101). Donus: malzeme belgesi no.
Private Function IRS_MIGO_KAYDET(ByVal ses As Object, ByVal eylem As String, ByVal bono As String, ByVal hedef As String, _
    ByVal alici As String, ByVal irsNo As String, ByVal deneme As Boolean, ByRef kalem As Long, ByVal beklenen As Long, _
    ByVal wsG As Worksheet, ByVal r As Long) As String
    Dim o As Object, secili As Long, no As String, ad As String, t As String
    ad = IIf(eylem = "A07", "ÇIKIÞ", "GÝRÝÞ")
    IRS_ISLEM ses, "MIGO"
    Set o = IRS_ALAN(ses, "GODYNPRO-ACTION")
    If o Is Nothing Then Err.Raise vbObjectError + 2611, , "MIGO iþlem seçimi bulunamadý."
    If o.Key <> eylem Then o.Key = eylem: IRS_BEKLE ses
    Set o = IRS_ALAN(ses, "GODYNPRO-REFDOC")
    If Not o Is Nothing Then
        If o.Key <> "R01" Then o.Key = "R01": IRS_BEKLE ses
    End If
    IRS_ALAN_YAZ ses, "GODYNPRO-PO_NUMBER", bono
    ses.FindById("wnd[0]").SendVKey 0
    IRS_BEKLE ses
    IRS_SBAR_KONTROL ses, "MIGO " & ad & " bono " & bono
    If eylem = "A07" Then
        IRS_ALAN_YAZ ses, "GOHEAD-MTSNR", "1"
    Else
        If Len(irsNo) > 0 Then
            IRS_ALAN_YAZ ses, "GOHEAD-LFSNR", irsNo
            IRS_ALAN_YAZ ses, "GOHEAD-FRBNR", irsNo
        End If
    End If
    IRS_ALAN_YAZ ses, "GOHEAD-BKTXT", hedef
    ses.FindById("wnd[0]").SendVKey 0
    IRS_BEKLE ses
    IRS_SBAR_KONTROL ses, "MIGO " & ad & " baþlýk"
    IRS_DEVRAL ses, "GOITEM-WEMPF", alici
    IRS_DEVRAL ses, "GOITEM-TAKE_IT", "X"
    IRS_KALEM_SAY ses, alici, kalem, secili
    If kalem = 0 Then Err.Raise vbObjectError + 2612, , "MIGO " & ad & ": kalem okunamadý."
    If secili <> kalem Then Err.Raise vbObjectError + 2613, , "MIGO " & ad & ": " & kalem & " kalemden " & secili & " tanesi OK + alýcý ile iþaretlenebildi. Kaydedilmedi."
    If beklenen > 0 And kalem <> beklenen Then Err.Raise vbObjectError + 2614, , "MIGO " & ad & ": kalem sayýsý çýkýþtakiyle tutmuyor (" & kalem & " / " & beklenen & "). Kaydedilmedi."
    ses.FindById("wnd[0]/tbar[1]/btn[7]").Press
    IRS_BEKLE ses
    If Not ses.FindById("wnd[1]", False) Is Nothing Then
        On Error Resume Next
        ses.FindById("wnd[1]/tbar[0]/btn[0]").Press
        IRS_BEKLE ses
        On Error GoTo 0
    End If
    IRS_SBAR_KONTROL ses, "MIGO " & ad & " kontrol"
    If Not IRS_ONAY_IZIN(deneme, "MIGO " & ad & "   bono " & bono & vbCrLf & "Hedef: " & hedef & "   Alýcý: " & alici & vbCrLf & _
        "Kalem: " & kalem & " (hepsi OK)" & IIf(Len(irsNo) > 0, vbCrLf & "Ýrsaliye no: " & irsNo, "")) Then
        IRS_GERI ses
        Err.Raise vbObjectError + 2615, , "Kullanýcý MIGO " & ad & " kaydýný durdurdu (kaydedilmedi)."
    End If
    IRS_YAZ wsG, r, 8, IIf(eylem = "A07", "CIKIS?", "GIRIS?")
    ses.FindById("wnd[0]/tbar[1]/btn[23]").Press
    IRS_BEKLE ses
    t = IRS_SBAR(ses)
    no = IRS_BELGE_NO(t)
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE MIGO " & eylem & " " & bono & " | " & t
    If Len(no) = 0 Then
        IRS_SBAR_KONTROL ses, "MIGO " & ad & " kaydet"
        Err.Raise vbObjectError + 2616, , "MIGO " & ad & " kaydedildi mi anlaþýlamadý: " & t
    End If
    IRS_GERI ses
    IRS_MIGO_KAYDET = no
End Function

' --- e-irsaliye (ZCS_ED_MB_DELIVERY) ---
Private Sub IRS_EIRSALIYE(ByVal ses As Object, ByVal cikis As String, ByVal plaka As String, ByVal tc As String, _
    ByVal sofor As String, ByVal wsG As Worksheet, ByVal r As Long)
    IRS_ISLEM ses, "ZCS_ED_MB_DELIVERY"
    IRS_ALAN_YAZ ses, "PBUKRS", IRS_BUKRS
    IRS_ALAN_YAZ ses, "PMBLNR", cikis
    IRS_ALAN_YAZ ses, "PPLAKA", plaka
    IRS_ALAN_YAZ ses, "PEHL", tc
    IRS_ALAN_YAZ ses, "PSOFOR", sofor
    IRS_YAZ wsG, r, 8, "IRSALIYE?"
    ses.FindById("wnd[0]/tbar[1]/btn[8]").Press
    IRS_BEKLE ses
    IRS_SBAR_KONTROL ses, "E-irsaliye"
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE e-irsaliye " & cikis & " | " & IRS_SBAR(ses)
    MsgBox "E-irsaliye oluþturuldu." & vbCrLf & vbCrLf & "SAP'de açýlan PDF'ten irsaliyeyi 2 KOPYA yazdýr." & vbCrLf & _
        "Yazdýrma bitince bu pencerede Tamam'a bas; AKSORA giriþe geçer.", vbInformation, "AKSORA | ÝRSALÝYE"
    On Error Resume Next
    If Not ses.FindById("wnd[1]", False) Is Nothing Then
        ses.FindById("wnd[1]/tbar[0]/btn[7]").Press
        IRS_BEKLE ses
    End If
    On Error GoTo 0
    IRS_GERI ses
End Sub

' Irsaliye no, e-irsaliye tarafindan cikis belgesinin "Malzeme fisi" alanina yazilir (MIGO goruntule).
Private Function IRS_IRSALIYE_NO(ByVal ses As Object, ByVal cikis As String) As String
    Dim o As Object, t As String, deneme As Long
    For deneme = 1 To 3
        IRS_ISLEM ses, "MIGO"
        Set o = IRS_ALAN(ses, "GODYNPRO-ACTION")
        If Not o Is Nothing Then
            If o.Key <> "A04" Then o.Key = "A04": IRS_BEKLE ses
        End If
        Set o = IRS_ALAN(ses, "GODYNPRO-REFDOC")
        If Not o Is Nothing Then
            If o.Key <> "R02" Then o.Key = "R02": IRS_BEKLE ses
        End If
        Set o = IRS_ALAN(ses, "GODYNPRO-MAT_DOC")
        If Not o Is Nothing Then
            o.Text = cikis
            Set o = IRS_ALAN(ses, "GODYNPRO-DOC_YEAR")
            If Not o Is Nothing Then o.Text = CStr(Year(Date))
            ses.FindById("wnd[0]").SendVKey 0
            IRS_BEKLE ses
            t = IRS_ALAN_OKU(ses, "GOHEAD-MTSNR")
        End If
        IRS_GERI ses
        If Len(t) >= 8 Then Exit For
        IRS_Sleep 3000
    Next deneme
    AKSORA_SAP_TESHIS_YAZ "IRSALIYE irsaliye no " & cikis & " | " & t
    If Len(t) < 8 Then
        t = IRS_SOR("Ýrsaliye numarasý çýkýþ belgesinden okunamadý (" & cikis & ")." & vbCrLf & _
            "PDF'teki irsaliye numarasýný yaz (ör. AAA2026000006362):", "")
        t = UCase$(Replace(t, " ", ""))
    End If
    IRS_IRSALIYE_NO = t
End Function

' Sayfa icin: hafiza sayfasi yoksa kurulur; bossa bilinen hedef (MERKEZ KA - N.OZTURK) eklenir.
Public Sub IRS_HAFIZA_HAZIRLA()
    Dim ws As Worksheet
    Set ws = IRS_SAYFA(IRS_HAFIZA, Array("Hedef", "Alýcý", "Depo", "Son þoför", "Son TC", "Son plaka"))
    If ws.Cells(ws.Rows.Count, 1).End(xlUp).Row < 2 Then
        IRS_YAZ ws, 2, 1, "MERKEZ KA": IRS_YAZ ws, 2, 2, "N.ÖZTÜRK"
    End If
End Sub

' Sayfa icin: hedefin hafizadaki alicisi ("" = yok).
Public Function IRS_HEDEF_ALICI(ByVal hedef As String) As String
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(IRS_HAFIZA)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    r = IRS_HEDEF_BUL(ws, IRS_BUYUK(hedef))
    If r > 0 Then IRS_HEDEF_ALICI = CStr(ws.Cells(r, 2).Value2)
End Function

' Sayfa icin: Turkce buyuk harf (i > I-noktali, i-noktasiz > I).
Public Function IRS_BUYUK_HARF(ByVal s As String) As String
    IRS_BUYUK_HARF = IRS_BUYUK(s)
End Function
