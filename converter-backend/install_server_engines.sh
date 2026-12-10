#!/usr/bin/env bash
set -euo pipefail
# Installs exact metric equivalents for Calibri (Carlito), Cambria (Caladea),
# Arial/Times/Courier (Liberation), and Nepali/Devanagari + global scripts (Noto).
apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-writer \
    libreoffice-calc \
    libreoffice-impress \
    fonts-crosextra-carlito \
    fonts-crosextra-caladea \
    fonts-liberation \
    fonts-noto-core \
    fonts-noto-ui-core \
    fonts-noto-extra \
    ocrmypdf \
    tesseract-ocr \
    && fc-cache -f -v \
    && rm -rf /var/lib/apt/lists/*
