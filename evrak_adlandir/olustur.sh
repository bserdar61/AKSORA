#!/bin/sh
# Kullanım: olustur.sh [FOTOGRAF.webp CIKTI.html [DERINLIK.webp]]   DERINLIK: yakını açık, uzağı koyu gri harita; 3D için
# Arka planı şeffaf fotoğraf verilirse sağda İsa sahnesi de olur. Depo herkese açık: fotoğrafı ve o çıktıyı depoya koyma.
# sablon.html ile OCR/PDF kütüphanelerini tek dosyada birleştirir: İSAYA TARA.html
set -e
burasi=$(cd "$(dirname "$0")" && pwd)
foto=${1:+$(realpath "$1")}
derin=${3:+$(realpath "$3")}
cikti=$(realpath -m "${2:-$burasi/İSAYA TARA.html}")
[ -z "$foto" ] || [ -n "$2" ] || { echo "Fotoğraflı sürüm için çıktı yolu ver." >&2; exit 1; }
gecici=$(mktemp -d); trap 'rm -rf "$gecici"' EXIT
cd "$gecici"
npm init -y >/dev/null
npm i --ignore-scripts --no-audit --no-fund --loglevel=error tesseract.js@6.0.1 pdfjs-dist@3.11.174 >/dev/null
curl -sSfL -o tur.traineddata https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/4.1.0/tur.traineddata
echo "7393381111e1152420fc4092cb44eef4237580d21b92bf30d7d221aad192c6b7  tur.traineddata" | sha256sum -c -
node - "$burasi" "$cikti" "$foto" "$derin" <<'JS'
const fs = require("fs"), [, , b, cikti, foto, derin] = process.argv, m = "node_modules/";
const oku = y => fs.readFileSync(m + y, "utf8");
const dil = require("zlib").gzipSync(fs.readFileSync("tur.traineddata")).toString("base64");
// Dil dosyası ve çekirdek, işçinin içine gömülür; fetch ağa çıkmaz:
// data: adresini (çekirdeğin kendi wasm'ı) çözer, dil isteğine gömülü dosyayı verir.
const isci = `self.fetch=async u=>{const w=String(u).startsWith("data:"),b=w?String(u).split(",")[1]:"${dil}";`
  + `return new Response(Uint8Array.from(atob(b),c=>c.charCodeAt(0)),{headers:{"Content-Type":w?"application/wasm":"application/gzip"}})};\n`
  + oku("tesseract.js-core/tesseract-core-simd-lstm.wasm.js") + "\n;self.TesseractCore=TesseractCore;\n"
  + oku("tesseract.js/dist/worker.min.js");
const b64 = s => Buffer.from(s).toString("base64"), kod = s => s.replace(/<\/script/gi, "<\\/script");
const parca = {
  PDFJS: kod(oku("pdfjs-dist/build/pdf.min.js")), TESSERACT: kod(oku("tesseract.js/dist/tesseract.min.js")),
  PDF_ISCI_B64: b64(oku("pdfjs-dist/build/pdf.worker.min.js")), OCR_ISCI_B64: b64(isci),
};
const html = fs.readFileSync(b + "/sablon.html", "utf8")
  .replace("/*FOTO_VAR*/false", String(!!foto))
  .replace("/*IKON*/", () => fs.readFileSync(b + "/ikon.png").toString("base64"))
  .replace("/*DERINLIK*/", () => derin ? "data:image/webp;base64," + fs.readFileSync(derin).toString("base64") : "")
  .replace("/*FOTO*/", () => foto ? "data:image/webp;base64," + fs.readFileSync(foto).toString("base64") : "")
  .replace(/\/\*(PDFJS|TESSERACT|PDF_ISCI_B64|OCR_ISCI_B64)\*\//g, (_, k) => parca[k]);
fs.writeFileSync(cikti, html);
JS
ls -la "$cikti"
