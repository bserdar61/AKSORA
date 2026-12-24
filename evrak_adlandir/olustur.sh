#!/bin/sh
# sablon.html ile OCR/PDF kütüphanelerini tek dosyada birleştirir: EVRAK_ADLANDIR.html
set -e
burasi=$(cd "$(dirname "$0")" && pwd)
gecici=$(mktemp -d); trap 'rm -rf "$gecici"' EXIT
cd "$gecici"
npm init -y >/dev/null
npm i --ignore-scripts --no-audit --no-fund --loglevel=error tesseract.js@6.0.1 pdfjs-dist@3.11.174 >/dev/null
curl -sSfL -o tur.traineddata https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/4.1.0/tur.traineddata
echo "7393381111e1152420fc4092cb44eef4237580d21b92bf30d7d221aad192c6b7  tur.traineddata" | sha256sum -c -
node - "$burasi" <<'JS'
const fs = require("fs"), b = process.argv[2], m = "node_modules/";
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
const html = fs.readFileSync(b + "/sablon.html", "utf8").replace(/\/\*(PDFJS|TESSERACT|PDF_ISCI_B64|OCR_ISCI_B64)\*\//g, (_, k) => parca[k]);
fs.writeFileSync(b + "/EVRAK_ADLANDIR.html", html);
JS
ls -la "$burasi/EVRAK_ADLANDIR.html"
