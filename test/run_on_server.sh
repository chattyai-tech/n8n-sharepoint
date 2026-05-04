#!/bin/bash
set -e
cd /tmp

# Fix font paths in the Python script (Windows → Linux)
sed -i 's|C:\\\\Windows\\\\Fonts\\\\arial.ttf|/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf|g' create_test_pdf.py
sed -i 's|C:\\\\Windows\\\\Fonts\\\\ariblk.ttf|/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf|g' create_test_pdf.py

# Create PDF using Python in Docker
docker run --rm -v /tmp:/work -w /work python:3.11-slim bash -c '
  apt-get update -qq > /dev/null 2>&1
  apt-get install -y -qq fonts-dejavu-core > /dev/null 2>&1
  pip install -q reportlab python-bidi
  python create_test_pdf.py
'

ls -la /tmp/test_invoice.pdf
