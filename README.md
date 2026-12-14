# Sanera Nachtrag-Assistent – Outlook-Add-in (Prototyp)

Task-Pane rechts in Outlook. Für jede geöffnete Mail:
1. **Klassifizieren**: Änderungswunsch, Fachplaner-Abstimmung, Freigabe, Honorar, Termin, Info
2. **Projekt zuordnen** über Projektnummer, Objektbezeichnung und Absender-Domain
3. **Änderungsmaßnahme (ÄM)** anlegen (Anordnung des Bauherrn) oder Folgekorrespondenz/Freigabe daran hängen
4. **Abgleich**: Stundenliste (CSV) und Planstände vom Server (Dateiliste CSV) werden den ÄM zugeordnet,
   jeweils mit Nachweis (Stichwort, Planstand gleicher Bearbeiter/gleicher Tag, Mail ±1 Tag)
5. **Aufstellung**: prüffähig je ÄM mit Beleg-IDs (E-xx Mail, P-xxx Planstand, Z-xxx Zeiteintrag),
   präzisierten Tätigkeitsbeschreibungen, Stundensätzen; kopieren nach Excel/Word oder direkt als Antwort-Mail

Ohne API-Schlüssel arbeitet es mit Regeln. Mit Anthropic-Schlüssel (Setup-Tab) liest Claude jede Mail.
Daten bleiben im Browser-Speicher des Add-ins (localStorage), es gibt keinen Server.

## Dateien
- `taskpane.html` – das Add-in (eine Datei, enthält auch den Demo-Modus)
- `manifest.xml` – zum Sideloaden in Outlook (Host-URL muss stimmen)
- `assets/` – Icons
- `testmails/*.eml` – 11 Testmails (fiktives Projekt P-2417 Lindenstraße 8 + Störmails)
- `daten/stundenliste.csv`, `daten/planstaende.csv` – Beispieldaten für den Abgleich

## Live in Outlook
1. Ordner auf einem HTTPS-Host ablegen (z. B. GitHub Pages, Netlify), sodass
   `https://<host>/taskpane.html` erreichbar ist. Manifest mit `python3 build.py https://<host>` neu bauen.
2. Outlook (neues Outlook, Web oder Mac): **Apps/Add-ins abrufen → Meine Add-ins →
   Benutzerdefiniertes Add-in hinzufügen → Aus Datei hinzufügen** → `manifest.xml`.
   Direktlink Web: https://aka.ms/olksideload
3. Testmails ins Postfach bringen (per Mail an sich selbst senden oder .eml in einen Ordner ziehen).
4. Mail öffnen → Button **Nachtrag-Assistent** → Bereich mit der Pinnadel anheften.
   Jetzt jede Mail anklicken: der Bereich aktualisiert sich automatisch.
5. Tab **Abgleich** → Beispieldaten laden (oder eigene CSVs) → Tab **Aufstellung**.

## Planstände vom Server exportieren (Windows)
```powershell
Get-ChildItem "\\srv-daten\Projekte\P-2417" -Recurse -Include *.pdf,*.dwg |
  Select-Object @{n='Datei';e={$_.FullName}},@{n='Datum';e={$_.LastWriteTime.ToString('yyyy-MM-dd')}},
    @{n='Bearbeiter';e={(Get-Acl $_.FullName).Owner}},@{n='Änderungsvermerk';e={''}} |
  Export-Csv planstaende.csv -Delimiter ';' -NoTypeInformation -Encoding UTF8
```

## Grenzen des Prototyps
- Liest die jeweils geöffnete Mail (kein Massenscan des Postfachs; dafür später Microsoft Graph).
- Stundenliste und Planstände per CSV statt direkter Anbindung von Zeiterfassung/Server.
- Regeln (Themenwörterbuch) sind auf das Demo-Projekt abgestimmt; produktiv übernimmt Claude die Analyse.
