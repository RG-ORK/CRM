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
1. **Datei fest verdrahtet** – die App laedt beim Start automatisch die Datei `pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx` aus dem App-Ordner (oder Desktop). Blatt „Kontakte“/„Anfragen“ oben waehlbar. Beim ersten Laden werden „Name“ automatisch in **Vorname/Nachname** aufgeteilt und die Spalten **Anrede** und **Titel** (z. B. Dr., Prof.) ergaenzt.
2. **Links filtern** – Freitextsuche plus Dropdowns (Kategorie, Gattung, Status – auch **handoffähig editierbar**, neue Werte einfach eintippen) und Checkboxen („Nur mit E-Mail“, „Nur mit Adresse“). Alle Filter kombinierbar, Zaehler zeigt „X von Y Datensaetzen“. Darunter ausklappbar die **Legende** (Feld + Bedeutung aus dem Blatt „Legende“).
3. **Manuelle Auswahl** – Spalte „☑“ in der Ergebnisliste (Klick toggelt, Klick auf die Ueberschrift markiert alle gefilterten) oder Checkbox „Fuer CSV-Export vormerken“ in der Detailansicht; gewaehlte Datensaetze werden im CSV-Export unter „Nur markierte“ verwendet.
4. **Mitte: Ergebnisliste** – zeigt die Hauptmerkmale (Kategorie, Anrede/Titel, Vorname, Nachname, Organisation, Medium), **jede Zeile farblich nach Gattung hinterlegt**. Klick auf eine Zeile oeffnet die Details rechts; Klick auf eine Ueberschrift sortiert.
4. **Rechts: Details bearbeiten** – alle Felder gruppiert (Stammdaten, Kontakt, Adresse, Inhalt, Sonstiges); lange Felder (Notizen, Anliegen, Themenbezuege) als **mehrzeilige Textfelder**. Button **„Bei Google recherchieren...“** oeffnet eine Google-Suche mit Name + Organisation (+ „Adresse Postanschrift“, falls keine Adresse hinterlegt) – zum Nachrecherchieren fehlender Angaben. Aenderungen mit „Aenderungen uebernehmen“, dann Strg+S speichern (legt automatisch eine `.bak`-Kopie an).
5. **Neuer Datensatz** – „Neuer Datensatz...“ startet einen Schritt-Assistenten (Stammdaten → Kontakt → Adresse → Inhalt).
6. **Importieren ...** – Excel-Datei mit weiteren Kontaktdaten laden; im Zuordnungs-Dialog wird **jede Spalte der App einer Spalte der Import-Datei zugeordnet** (exakte Namen werden vorgeschlagen, „– nicht importieren –“ zum Auslassen). Optional werden Duplikate anhand der E-Mail-Adresse übersprungen. Danach Strg+S speichern.
7. **Zusätzliche Felder** – „Feld hinzufügen …“ legt ein eigenes Feld an (erscheint in Filter, Liste und Details).
7. **CSV-Export** – „CSV-Export...“: Empfaenger waehlen (alle gefilterten / nur markierte / alle), Felder per Checkbox, Trennzeichen `;` oder `,`, UTF-8-BOM fuer korrekte Umlaute in Word/Excel. Direkt als Seriendruck-Datenquelle nutzbar.

## Problembehebung
- **Fenster blitzt auf und schließt sich:** Im App-Ordner liegt dann die Datei `start-log.txt` – deren Inhalt zeigt die Ursache. Häufigste Ursache: Windows hat `python` als Microsoft-Store-Stub eingerichtet. Abhilfe: Windows-Einstellungen → Apps → Erweiterte App-Einstellungen → App-Ausführungsaliase → beide „App Installer“-Einträge für `python`/`python3` AUS schalten. Danach die .bat neu starten.
- **Python wurde installiert, wird aber nicht gefunden:** Einmalig Windows neu starten (damit der neue PATH gilt) oder den PC neu booten.

## Dateien im Ordner
- `Mini-CRM-starten.bat` – **hier Doppelklick** (installiert beim ersten Mal Python automatisch)
- `install-python.ps1` – automatische Python-Installation (nur beim ersten Start)
- `crm_app.py` – die App-Oberflaeche
- `crm_core.py` – Laden/Speichern/Export-Logik
