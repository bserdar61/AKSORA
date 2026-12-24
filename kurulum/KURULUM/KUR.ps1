# AKSORA kurulum: klasörü Belgeler\AKSORA'ya kopyalar, dosyaların "internetten geldi" işaretini kaldırır,
# klasörü Excel'de güvenilir konum yapar, masaüstü ve Başlat menüsüne AKSORA simgesi koyar.
# Yönetici izni gerekmez; yalnız bu kullanıcının ayarları değişir. Hiçbir dosya silinmez.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
function Mesaj($m, $ikon = 'Information') { [void][System.Windows.Forms.MessageBox]::Show($m, 'AKSORA Kurulum', 'OK', $ikon) }
try {
    $kaynak = Split-Path -Parent $PSScriptRoot
    if (-not (Test-Path (Join-Path $kaynak 'AKSORA.xlsm'))) {
        Mesaj "AKSORA.xlsm bulunamadı.`n`nZIP dosyasını önce çıkarın: ZIP'e sağ tık → Tümünü ayıkla. Sonra çıkan klasördeki KUR dosyasına çift tıklayın." 'Warning'; exit 1
    }
    $hedef = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'AKSORA'
    if ($kaynak.TrimEnd('\') -ine $hedef.TrimEnd('\')) {
        if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
            Mesaj "Kuruluma başlamadan önce açık Excel pencerelerini kaydedip kapatın, sonra KUR'a yeniden tıklayın." 'Warning'; exit 1
        }
        $eski = Join-Path $hedef 'AKSORA.xlsm'
        if (Test-Path $eski) {
            $yedek = Join-Path $hedef ('AKSORA_YEDEK_' + (Get-Date -Format 'yyyyMMdd_HHmm') + '.xlsm')
            Copy-Item $eski $yedek
        }
        New-Item -ItemType Directory -Force -Path $hedef | Out-Null
        Get-ChildItem -LiteralPath $kaynak -Force | Where-Object { $_.Name -ne 'KURULUM' -and $_.Name -notlike '~$*' } |
            ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $hedef -Recurse -Force }
    }
    # Dosyalar e-posta / indirme ile geldiği için Windows makroları engeller: işaret kaldırılır.
    Get-ChildItem -LiteralPath $hedef -Recurse -File | Unblock-File
    # Excel güvenilir konum (bu kullanıcı için): makrolar uyarısız çalışır.
    $ok = $false
    foreach ($v in '16.0','15.0') {
        $ana = "HKCU:\Software\Microsoft\Office\$v\Excel\Security\Trusted Locations"
        if (Test-Path "HKCU:\Software\Microsoft\Office\$v\Excel") {
            $k = Join-Path $ana 'AKSORA'
            New-Item -Path $k -Force | Out-Null
            New-ItemProperty -Path $k -Name 'Path' -Value ($hedef.TrimEnd('\') + '\') -PropertyType String -Force | Out-Null
            New-ItemProperty -Path $k -Name 'AllowSubfolders' -Value 1 -PropertyType DWord -Force | Out-Null
            New-ItemProperty -Path $k -Name 'Description' -Value 'AKSORA' -PropertyType String -Force | Out-Null
            $ok = $true
        }
    }
    # Simgeler: masaüstü ve Başlat menüsü.
    $w = New-Object -ComObject WScript.Shell
    $hta = Join-Path $hedef 'AKSORA_BASLAT.hta'
    $ikon = Join-Path $hedef 'GORSELLER\LOGO\AKSORA.ico'
    foreach ($d in [Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs')) {
        $s = $w.CreateShortcut((Join-Path $d 'AKSORA.lnk'))
        $s.TargetPath = $hta; $s.WorkingDirectory = $hedef; $s.Description = 'AKSORA'
        if (Test-Path $ikon) { $s.IconLocation = "$ikon,0" }
        $s.Save()
    }
    $not = if ($ok) { '' } else { "`n`nNot: Excel ayarı bulunamadı; ilk açılışta 'İçeriği Etkinleştir'e tıklayın." }
    $cevap = [System.Windows.Forms.MessageBox]::Show("AKSORA kuruldu.`n`nKlasör: $hedef`nMasaüstündeki AKSORA simgesinden açabilirsiniz.$not`n`nŞimdi açılsın mı?", 'AKSORA Kurulum', 'YesNo', 'Information')
    if ($cevap -eq 'Yes') { Start-Process $hta -WorkingDirectory $hedef }
} catch {
    Mesaj ("Kurulum tamamlanamadı:`n`n" + $_.Exception.Message) 'Error'; exit 1
}
