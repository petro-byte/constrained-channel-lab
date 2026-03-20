#!/usr/bin/env bash
set -euo pipefail

echo "[+] Generating SHA256 checksums..."

OUT="checksums/SHA256SUMS.txt"

mkdir -p checksums

cat > "$OUT" <<EOF
# SHA-256 checksums for sample inputs and demo artifacts
EOF

files=(
  "samples/input/sample_archive.zip"
  "samples/pdf-carrier/carrier_source.pdf"
  "demo_output/text-encode/sample_archive_encoded.txt"
  "demo_output/text-decode/sample_archive_encoded_decoded.zip"
  "demo_output/pdf-encode/carrier_source_carrier.pdf"
  "demo_output/pdf-decode/extracted_20260320_144046.zip"
)

for f in "${files[@]}"; do
  if [[ -f "$f" ]]; then
    hash=$(sha256sum "$f" | awk '{print $1}')
    echo "$hash  $f" >> "$OUT"
  else
    echo "[!] Skipping missing file: $f"
  fi
done

echo "[+] Done → $OUT"