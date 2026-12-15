# Mini-CRM-App – Start fuer Einsteiger

Alles lokal auf deinem Windows-PC. Keine Cloud, keine Registrierung.

## So startest du die App (einmalig + Doppelklick)
1. Diesen kompletten Ordner auf deinen PC kopieren (z. B. nach `Dokumente\Mini-CRM`).
2. **Doppelklick auf `Mini-CRM-starten.bat`** – fertig.
   - Beim ersten Start installiert der Starter automatisch Python
     (offizieller Installer von python.org, nur fuer dein Benutzerkonto,
     keine Admin-Rechte noetig) und die Bibliothek `openpyxl`.
   - Danach startet die App bei jedem Doppelklick sofort.

## Bedienung
1. **Datei oeffnen** – deine CRM-XLSX auswaehlen (Blatter „Kontakte“ und „Anfragen“).
2. **Bearbeiten** – Doppelklick auf eine Zelle, Enter uebernimmt den Wert.
3. **Zeilen** – „Zeile hinzufuegen“ / markierte Zeilen loeschen (Entf).
4. **Zusaetzliche Felder** – „Feld hinzufuegen...“ legt eine neue Spalte an.
5. **Suche** – Text eingeben, es erscheinen nur passende Zeilen.
6. **Speichern** – Strg+S (legt automatisch eine `.bak`-Kopie an).
7. **Serienmails/-briefe** – „CSV-Export...“: gewuenschte Felder auswaehlen,
   markierte oder alle sichtbaren Zeilen, Trennzeichen `;` und UTF-8-BOM
   (damit Umlaute in Word/Excel stimmen). Die CSV direkt als Datenquelle
   im Word-Seriendruck verwenden.

## Problembehebung
- **Fenster blitzt auf und schließt sich:** Im App-Ordner liegt dann die Datei `start-log.txt` – deren Inhalt zeigt die Ursache. Häufigste Ursache: Windows hat `python` als Microsoft-Store-Stub eingerichtet. Abhilfe: Windows-Einstellungen → Apps → Erweiterte App-Einstellungen → App-Ausführungsaliase → beide „App Installer“-Einträge für `python`/`python3` AUS schalten. Danach die .bat neu starten.
- **Python wurde installiert, wird aber nicht gefunden:** Einmalig Windows neu starten (damit der neue PATH gilt) oder den PC neu booten.

## Dateien im Ordner
- `Mini-CRM-starten.bat` – **hier Doppelklick** (installiert beim ersten Mal Python automatisch)
- `install-python.ps1` – automatische Python-Installation (nur beim ersten Start)
- `crm_app.py` – die App-Oberflaeche
- `crm_core.py` – Laden/Speichern/Export-Logik
