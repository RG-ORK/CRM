# Mini-CRM-App – Start fuer Einsteiger

Alles lokal auf deinem Windows-PC. Keine Cloud, keine Registrierung.

## So startest du die App (einmalig + Doppelklick)
1. Diesen kompletten Ordner auf deinen PC kopieren (z. B. nach `Dokumente\Mini-CRM`).
2. **Doppelklick auf `Mini-CRM-starten.bat`** – fertig.
   - Beim ersten Start installiert der Starter automatisch Python
     (offizieller Installer von python.org, nur fuer dein Benutzerkonto,
     keine Admin-Rechte noetig) und die Bibliothek `openpyxl`.
   - Danach startet die App bei jedem Doppelklick sofort.

## Bedienung (Zweispalten-Layout, Detail als Popup)
1. **Datei fest verdrahtet** – die App lädt beim Start automatisch die Datei `pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx` aus dem App-Ordner (oder Desktop); es wird nur das Blatt „Kontakte“ bearbeitet. Das Blatt **„Anfragen“** wird im Hintergrund mitgeladen und erscheint pro Kontakt als eigener Tab im Detail-Popup (Zuordnung über E-Mail bzw. „Zugeordneter Kontakt“; Doppelklick auf eine Anfrage zeigt den kompletten Inhalt). Beim ersten Laden werden „Name“ automatisch in **Vorname/Nachname** aufgeteilt und die Spalten **Anrede** und **Titel** ergänzt.
2. **Links filtern** – Freitextsuche plus Dropdowns (Kategorie, Gattung, Status – auch **handoffähig editierbar**) und Checkboxen („Nur mit E-Mail“, „Nur mit Adresse“). Darunter ausklappbar die **Legende** (Feld + Bedeutung, editierbar via `legende.txt`) und ⓘ-Info-Buttons an jedem Feld.
3. **Rechts: Ergebnisliste über die volle Breite** – zeigt die Hauptmerkmale (Kategorie, Anrede/Titel, Vorname, Nachname, Organisation, Medium), **jede Zeile farblich nach Gattung hinterlegt**, Klick auf eine Überschrift sortiert. Spalte „☑“ für manuelle Auswahl (Kopf-Klick markiert alle Gefilterten).
4. **Klick auf eine Zeile öffnet die Detailansicht als eigenes Popup-Fenster** (Tabs – Details jetzt, Historie später): alle Felder gruppiert (Stammdaten, Kontakt, Adresse, Inhalt, Sonstiges; Dropdowns für konfigurierte Felder, Formatprüfung bei Telefon/E-Mail), lange Felder als mehrzeilige Textfelder. Buttons: „Bei Google recherchieren …“, „Für CSV-Export vormerken“, „Änderungen übernehmen“, „Verwerfen“, „Datensatz löschen“. Beim Schließen wird nach ungespeicherten Änderungen gefragt.
5. **Neuer Datensatz** – „Neuer Datensatz...“ startet einen Schritt-Assistenten (Stammdaten → Kontakt → Adresse → Inhalt).
6. **Importieren ...** – Excel-Datei mit weiteren Kontaktdaten laden; im Zuordnungs-Dialog wird **jede Spalte der App einer Spalte der Import-Datei zugeordnet** (exakte Namen werden vorgeschlagen, „– nicht importieren –“ zum Auslassen). Optional werden Duplikate anhand der E-Mail-Adresse übersprungen. Danach Strg+S speichern.
8. **Outlook-Abgleich …** – liest das Outlook-Postfach (nur lokal via pywin32, einmalig `py -3 -m pip install --user pywin32`), matcht Absender über die E-Mail-Adresse mit den Kontakten und schlägt neue Mails als Anfragen vor (Checkbox-Auswahl). Duplikate (E-Mail+Betreff) werden übersprungen.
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

## Update-Verfahren (Datensicherung)
- **Nie** den neuen ZIP-Inhalt über den alten App-Ordner entpacken – sonst wird die xlsx überschrieben.
- Stattdessen: Neues ZIP in einen eigenen Ordner entpacken (z. B. `Downloads\CRM-neu`), dann im alten App-Ordner **`Mini-CRM-update.bat`** aufrufen und den neuen `mini-crm-app`-Ordner als Parameter angeben. Es werden nur Programmdateien kopiert, die xlsx bleibt erhalten (neue Spalten legt die App automatisch in der bestehenden Datei an; nur wenn lokal gar keine xlsx existiert, wird die mitgelieferte uebernommen). Beim Speichern legt die App ausserdem automatisch eine .bak-Kopie an.
- Alternative: Die xlsx dauerhaft **neben** den App-Ordner oder auf den **Desktop** legen – die App findet sie dort automatisch (App-Ordner > Elternordner > Desktop).
