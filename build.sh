#!/bin/bash
# สร้าง index.html ใหม่จากไฟล์ใน src/ (รันหลังแก้โค้ดใน src/)
cd "$(dirname "$0")"
{
echo '<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>McEnergy CRM</title><link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap" rel="stylesheet"><style>'
cat src/style.css
echo '</style></head><body><div id="app"></div><div id="modal"></div><div id="toast" aria-live="polite"></div><script src="config.js"></script><script src="msal-browser.min.js"></script><script src="platform-azure.js"></script><script>'
cat src/logo.js src/core.js src/views1.js src/views1b.js src/views2.js src/views2q.js src/host-patches.js src/views3.js
echo '</script></body></html>'
} > index.html
echo "index.html built"
