# Makro-Prüftest (klärt K7)

Dieser Test beantwortet in ca. 15 Minuten, ob VBA-Makros aus einer SharePoint-Datei bei euch laufen
und ob alle technischen Voraussetzungen des Vertragsmonitors erfüllt sind. Das Modul verändert
nichts außer einem neuen Blatt „Smoketest“.

## Schritt 1 – Testdatei bauen (lokal)
1. `modSmokeTest.bas` herunterladen (GitHub: Datei öffnen → „Download raw file“).
2. Excel öffnen → neue leere Arbeitsmappe.
3. `Alt+F11` (VBA-Editor) → Menü **Datei → Datei importieren…** → `modSmokeTest.bas` wählen.
4. VBA-Editor schließen. Speichern als **Excel-Arbeitsmappe mit Makros (*.xlsm)**, z. B. `Smoketest.xlsm`.
5. `Alt+F8` → `SmokeTest_Run` → **Ausführen**. Jetzt läuft der Test lokal. Damit ist nur geprüft,
   dass VBA grundsätzlich funktioniert.

## Schritt 2 – Der eigentliche Test: Öffnen von SharePoint
1. `Smoketest.xlsm` in die SharePoint-Bibliothek hochladen, in der der Vertragsmonitor später liegen soll.
2. Lokale Datei schließen.
3. Datei **in SharePoint im Browser** anklicken → **„In Desktop-App öffnen“**.
4. Beobachten, welche Leiste unter dem Menüband erscheint, und dann `Alt+F8` → `SmokeTest_Run`.
5. Optional dieselbe Datei auch über den **mit OneDrive synchronisierten Ordner** im Explorer öffnen
   (falls ihr Bibliotheken synchronisiert) und erneut testen.

## Schritt 3 – Ergebnis deuten

| Was du siehst | Bedeutung | Konsequenz für das Projekt |
|---|---|---|
| Gelbe Leiste „Sicherheitswarnung – Makros wurden deaktiviert“ mit Button **Inhalt aktivieren**, danach läuft der Test | Makros sind erlaubt, Nutzer müssen einmal bestätigen | ✅ Kein Hindernis. Optional später signieren, damit die Leiste entfällt |
| Keine Leiste, Test läuft sofort | Speicherort ist vertrauenswürdig oder die Richtlinie lässt Makros zu | ✅ Kein Hindernis |
| Rote Leiste „Sicherheitsrisiko – Microsoft hat die Ausführung von Makros blockiert, da die Quelle dieser Datei nicht vertrauenswürdig ist“ | Die Datei gilt als „aus dem Internet“ (Mark-of-the-Web) | ⚠️ IT fragen: SharePoint-Adresse als vertrauenswürdige Site/Intranet-Zone freigeben **oder** VBA-Projekt mit Firmenzertifikat signieren. Ein Test über den synchronisierten OneDrive-Ordner zeigt, ob das ein Ausweg ist |
| Keine Leiste, aber `Alt+F8` zeigt das Makro nicht bzw. es passiert nichts | Richtlinie „Alle Makros ohne Benachrichtigung deaktivieren“ (ggf. außer signierten) | ⚠️ IT fragen: Signatur mit Firmenzertifikat ist dann in der Regel der einzige Weg |
| Test lief, aber Status **FEHLER** im Blatt „Smoketest“ | Eine technische Voraussetzung fehlt (z. B. `ADODB.Stream` blockiert) | Ergebnis an mich zurückmelden. Für jeden Punkt gibt es eine Ausweichlösung |

**Wichtig:** Ein selbst erstelltes Zertifikat (`SelfCert.exe`) gilt nur auf dem eigenen PC und hilft
für andere Anwender nicht. Falls signiert werden muss, braucht es ein Code-Signing-Zertifikat der
Firmen-PKI. Das sollte die IT bzw. das Client-Management wissen.

## Schritt 4 – Rückmeldung
Bitte zurückmelden:
1. Welche Zeile aus der Tabelle oben zutraf, getrennt für das Öffnen von SharePoint und für den
   synchronisierten Ordner, falls getestet.
2. Den Inhalt des Blatts „Smoketest“: alle Zeilen markieren, kopieren und als Text einfügen,
   oder einen Screenshot. Benutzername und Pfad dabei gern unkenntlich machen.

## Was der Test prüft

| Prüfung | Warum |
|---|---|
| Makroausführung | Grundvoraussetzung (K7) |
| Excel-Version, 32/64 Bit, Windows | Zielplattform Excel 365 für Windows |
| Speicherort (URL vs. synchronisiert) | Pfadlogik, Makrosicherheit |
| AutoSave per VBA steuerbar | Wird bei Importen kurzzeitig abgeschaltet |
| `Scripting.Dictionary`, `ADODB.Stream` (Pflicht), `FileSystemObject`, `RegExp` (optional) | Kernbausteine des Codes; manche Firmen blockieren einzelne Objekte |
| Dateiauswahl-Dialog | Auswahl der SAP-Exporte |
| Dynamische Arrays (`FILTER`, `SEQUENZ`) | Grundlage der Dashboards |
| Dezimal-/Listentrennzeichen, Datumsformat | Einlesen von SAP-CSV-Dateien |
| Zugriff auf VBA-Projektobjektmodell | Nur auf dem Entwickler-PC für den automatischen Build |
| Benutzername | Rollenmodell |
