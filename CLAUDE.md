# AKSORA

## Taranmış evrak adlandırma

Kullanıcı taranmış stok nakil evrakı (Stok Nakil Sipariş Formu + e-İrsaliye +
iki Malzeme Giriş/Çıkış Belgesi) PDF'i yüklediğinde, ayrıca istemesini beklemeden:

1. Gerekirse kur: `apt-get install -y poppler-utils tesseract-ocr tesseract-ocr-tur`
2. Çalıştır: `python3 evrak_adlandir/evrak_adlandir.py <yüklenen PDF'ler> --cikti <scratchpad>/evrak`
3. `TAMAM` çıkan dosyaları SendUserFile ile gönder ve yeni adı yaz.
4. `KONTROL` çıkanlarda ilgili sayfaları görüntü olarak kendin oku. Numara net
   okunuyorsa dosyayı o adla kopyalayıp gönder ve elle okuduğunu belirt; net
   değilse tahmin etme, kullanıcıya sor.

Ad: `İrsaliyeNo-TalepNo-SAPÇıkış(490…)-SAPGiriş(50…)-Açıklama.pdf`
Örnek: `AAA2026000006000-4930035150-4900200318-5000051775-26.GR.02.ENGİNDERE.pdf`

Evraklar imza ve kişisel bilgi içerir: PDF'leri depoya ekleme, dış servise yükleme.
