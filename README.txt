AuE-App v2.6 PWA
================

INHALT
- Installierbare Progressive Web App (PWA)
- Eigenes App-Icon: Beleg mit Euro-Symbol
- Offline-App-Kern über Service Worker
- Web-App-Manifest für Android, iPhone/iPad und Desktop
- Excel-Import und -Export über SheetJS

WICHTIG: SO WIRD DIE APP BEREITGESTELLT
Die ZIP-Datei darf nicht nur per Doppelklick als lokale Datei geöffnet werden.
Eine installierbare PWA muss über eine Webadresse mit HTTPS bereitgestellt werden.
Geeignete kostenlose Möglichkeiten sind z. B. GitHub Pages, Netlify oder Cloudflare Pages.

Nach dem Hochladen muss index.html direkt unter der veröffentlichten Webadresse erreichbar sein.
Beispiel: https://dein-name.example/aue-app/

ANDROID / CHROME
1. Die veröffentlichte HTTPS-Adresse in Chrome öffnen.
2. Das Chrome-Menü (drei Punkte) öffnen.
3. „App installieren“ oder „Zum Startbildschirm hinzufügen“ auswählen.
4. Installation bestätigen.
5. AuE-App erscheint mit eigenem Icon auf dem Startbildschirm.

IPHONE / IPAD / SAFARI
1. Die veröffentlichte HTTPS-Adresse in Safari öffnen.
2. Auf „Teilen“ tippen (Quadrat mit Pfeil nach oben).
3. „Zum Home-Bildschirm“ auswählen.
4. Den Namen „AuE-App“ bestätigen und „Hinzufügen“ tippen.

OFFLINE
Beim ersten Öffnen muss eine Internetverbindung bestehen. Danach werden die App-Dateien
lokal gespeichert. Die Excel-Bibliothek wird beim ersten Online-Aufruf geladen und vom
Browser-Cache gespeichert. Der Zugriff auf lokale Excel-Dateien hängt von den Funktionen
des jeweiligen Browsers und Betriebssystems ab.

DATEIEN NICHT UMBENENNEN
manifest.json, sw.js, index.html, app.js, excel.js, style.css und der Ordner icons müssen
in derselben Verzeichnisstruktur bleiben.
