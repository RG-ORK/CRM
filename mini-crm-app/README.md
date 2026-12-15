# Mini-CRM-App – Start fuer Einsteiger

Alles lokal auf deinem Windows-PC. Keine Cloud, keine Registrierung.

## So startest du die App (einmalig + Doppelklick)
1. Diesen kompletten Ordner auf deinen PC kopieren (z. B. nach `Dokumente\Mini-CRM`).
2. **Doppelklick auf `Mini-CRM-starten.bat`** – fertig.
   - Beim ersten Start installiert der Starter automatisch Python
     (offizieller Installer von python.org, nur fuer dein Benutzerkonto,
     keine Admin-Rechte noetig) und die Bibliothek `openpyxl`.
   - Danach startet die App bei jedem Doppelklick sofort.

## Bedienung (Dreispalten-Layout)
1. **Datei oeffnen** – deine CRM-XLSX auswaehlen (Blatter „Kontakte“ und „Anfragen“ oben waehlbar).
2. **Links filtern** – Freitextsuche plus Dropdowns (Kategorie, Gattung, Status) und Checkboxen („Nur mit E-Mail“, „Nur mit Adresse“). Alle Filter kombinierbar, Zaehler zeigt „X von Y Datensaetzen“.
3. **Mitte: Ergebnisliste** – zeigt die Hauptmerkmale (Name, Organisation, E-Mail, Status). Klick auf eine Zeile oeffnet die Details rechts; Klick auf eine Ueberschrift sortiert. Mehrere Zeilen markieren fuer gezielten Export.
4. **Rechts: Details bearbeiten** – alle Felder gruppiert (Stammdaten, Kontakt, Adresse, Inhalt, Sonstiges). Aenderungen mit „Aenderungen uebernehmen“, dann Strg+S speichern (legt automatisch eine `.bak`-Kopie an).
5. **Neuer Datensatz** – „Neuer Datensatz...“ startet einen Schritt-Assistenten (Stammdaten → Kontakt → Adresse → Inhalt).
6. **Zusaetzliche Felder** – „Feld hinzufuegen...“ legt ein eigenes Feld an (erscheint in Filter, Liste und Details).
7. **CSV-Export** – „CSV-Export...“: Empfaenger waehlen (alle gefilterten / nur markierte / alle), Felder per Checkbox, Trennzeichen `;` oder `,`, UTF-8-BOM fuer korrekte Umlaute in Word/Excel. Direkt als Seriendruck-Datenquelle nutzbar.

## Problembehebung
- **Fenster blitzt auf und schließt sich:** Im App-Ordner liegt dann die Datei `start-log.txt` – deren Inhalt zeigt die Ursache. Häufigste Ursache: Windows hat `python` als Microsoft-Store-Stub eingerichtet. Abhilfe: Windows-Einstellungen → Apps → Erweiterte App-Einstellungen → App-Ausführungsaliase → beide „App Installer“-Einträge für `python`/`python3` AUS schalten. Danach die .bat neu starten.
- **Python wurde installiert, wird aber nicht gefunden:** Einmalig Windows neu starten (damit der neue PATH gilt) oder den PC neu booten.

## Dateien im Ordner
- `Mini-CRM-starten.bat` – **hier Doppelklick** (installiert beim ersten Mal Python automatisch)
- `install-python.ps1` – automatische Python-Installation (nur beim ersten Start)
- `crm_app.py` – die App-Oberflaeche
- `crm_core.py` – Laden/Speichern/Export-Logik
