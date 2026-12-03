# Vertragsmonitor – Inbetriebnahme (Go-live-Checkliste)

Stand: Version 0.18. Abhaken vor dem produktiven Einsatz; offene Punkte mit Verantwortlichem und Termin versehen.

## A. Technik (erledigt im Repository, unter Windows bestätigt)

| # | Punkt | Nachweis |
|---|---|---|
| A1 | Build ohne Fehler, VBA kompiliert | Build-Protokoll `tests/results/build_*.txt` |
| A2 | `Test_RunAll`, `Test_Handtest` fehlerfrei | Testprotokolle |
| A3 | `Test_Performance` < 30 s (1.500 Verträge / 150.000 Buchungen) | Testprotokoll (17.3-4) |
| A4 | Import-Mapping erkennt die echten Exporte (FLM, CATS) | `tools/check_export_headers.py`, Import-Schritt 2 |
| A5 | Update-Weg erprobt: neue Version bauen, **Daten aus alter Version** übernehmen | Handtest „Datenübernahme“ |
| A6 | Sicherung vor Import aktiv, Ordner `Sicherung` wird angelegt | Datei-Explorer |

## B. Fachliche Abnahme mit Echtdaten (Pilot)

| # | Punkt | Kriterium |
|---|---|---|
| B1 | Import realer FLM- und CATS-Exporte ohne Code-Anpassung | 17.3-1 |
| B2 | Zuordnungsquote nach Pflege von Projekten/Kontierungen | ≥ 95 % der Stunden (17.3-2), Importhistorie |
| B3 | Stichprobe: 2–3 Verträge von Hand nachrechnen (Ist PT, Rest, Forecast, Jahresziel) | ± 0,01 PT (17.3-3) |
| B4 | Gleiche Datei zweimal importieren ändert keine Kennzahl | 17.3-6 |
| B5 | Klärungen entschieden und im Konzept nachgezogen: K3 Vertrag = Bestellposition, F4 eine Person je Position, K11 nur Einkaufsbudget, F5 `ZFLM_PERSON` – erledigt 03.12.2026 | `docs/05`, README |
| B6 | Jahresziele für alle mehrjährigen Verträge gepflegt | Liste „Jahresziele“ |
| B7 | Ampel-Schwellen mit dem Fachbereich abgestimmt (insbesondere Jahresziel ± und Forecast) | Konfiguration |

## C. Organisation

| # | Punkt | Verantwortlich |
|---|---|---|
| C1 | **Betriebsrat und Datenschutz** informiert/zugestimmt (personenbezogene CATS-Daten, Leistungsbezug), Schalter `INTERN_PERSONENBEZUG` festgelegt | Fachbereich |
| C2 | Ablageort festgelegt (lokal oder SharePoint, Phase 10), Berechtigungen: nur Pflegende schreiben | Fachbereich / IT |
| C3 | Makro-Ausführung am Ablageort geklärt (Freigabe der Site, vertrauenswürdiger Speicherort oder Signatur) | IT |
| C4 | Rollen gepflegt (Startseite → Benutzer), Vertretung für den Administrator benannt | Admin |
| C5 | Monatlicher Ablauf und Verantwortliche vereinbart (Administratorhandbuch, Kap. 5) | Fachbereich |
| C6 | Echte Exporte und die Produktivdatei verlassen den Arbeitsrechner/Ablageort nicht (kein Mailversand, nicht ins Repository) | alle |

## D. Bekannte Grenzen (bewusst)

- Keine echte Mehrbenutzerfähigkeit: eine Person schreibt, andere lesen (Sperre warnt).
- Rollen steuern nur die Oberfläche, keine Sicherheitsgrenze (Kap. 19, R3).
- CATS-Einzelbuchungen werden einmal im Jahr verdichtet (Verwaltung → „CATS-Buchungen verdichten“); verdichtete
  Monate sind eingefroren (kein Import, keine Neuzuordnung, keine Klärung mehr).
