# ISO/IEC 27001:2022 – Gap-Analyse für ein fiktives KMU

**Bäckerei Sonnenkorn GmbH (Ingolstadt) · 140 Mitarbeitende · 12 Filialen · Online-Shop**

Portfolio-Projekt: vollständige Gap-Analyse gegen ISO/IEC 27001:2022 – vom Asset-Inventar über Risikobewertung und Statement of Applicability bis zum Auditbericht für die Geschäftsführung.

> Alle Unternehmens-, Personen- und Systemangaben sind erfunden. Das Repository ist ein Übungs- und Portfoliobeitrag und kein echtes Beratungsergebnis. Die Norm selbst ist urheberrechtlich geschützt und wird hier nicht zitiert.

---

## Kurzfassung (Deutsch)

| Kennzahl | Ergebnis |
| --- | --- |
| Anwendbare Anhang-A-Controls | 87 von 93 (6 begründet nicht anwendbar) |
| Durchschnittlicher Reifegrad | 0.6 von 5 |
| Erfüllungsgrad gesamt | 11 % |
| Controls mit Reifegrad ≤ 1 (akuter Handlungsbedarf) | 85 |
| Bewertete Risiken | 18 (2 hoch, 14 mittel, 2 niedrig) |
| Hauptabweichungen | 5 (ISMS fehlt, Backup, Authentisierung, Patchmanagement, Netzwerk) |
| Empfohlener Weg zur Zertifizierungsreife | 9–12 Monate, ca. 45 Personentage |

**Die drei größten Lücken:**

1. **Authentisierung (8.5):** keine MFA, gemeinsame Kassenkonten, kein Offboarding – Risiko 16/25.
2. **Datensicherung (8.13):** einzige Sicherung auf einer USB-Platte neben dem Server, nie getestet – Risiko 15/25.
3. **Managementsystem (Kapitel 4–10):** keine Leitlinie, kein Risikoprozess, kein internes Audit.

---

## Inhalt des Repositories

```
iso27001-gap-analysis-baeckerei/
├── README.md
├── 01_Unternehmensprofil_Scope.docx        Unternehmensprofil, IT-Landschaft, Scope-Statement
├── 02_ISMS_Risiko_SoA.xlsx                 24 Assets · 18 Risiken · 93 Controls · Heatmap · Dashboard
├── 03_Richtlinie_Informationssicherheitsleitlinie.docx
├── 04_Richtlinie_Zugang_Authentisierung.docx
└── 05_Gap-Analyse-Bericht.docx             Auditbericht für die Geschäftsführung (Feststellungen, Roadmap)
```

### Arbeitsmappe `02_ISMS_Risiko_SoA.xlsx`

| Blatt | Inhalt |
| --- | --- |
| Deckblatt | Projekt, Scope, Dokumentenübersicht |
| Assets | 24 Assets mit Schutzbedarf (Maximumprinzip aus C/I/A, per Formel) |
| Risikomethodik | Bewertungsschema, Schwellenwerte, Behandlungsoptionen, Reifegradskala 0–5 |
| Risikoregister | 18 Risiken, Risikowert `=W*A`, automatische Bewertung, Dropdowns, bedingte Formatierung |
| Heatmap | 5×5-Risikomatrix, per `COUNTIFS` aus dem Register berechnet |
| SoA | alle 93 Controls: anwendbar, Begründung, Ist-Zustand, Reifegrad, Lücke, Risiko- und Dokumentbezug |
| Dashboard | Erfüllungsgrad je Thema (Formeln), Lücken, Risikoverteilung, zwei Diagramme |

## Vorgehen

1. **Kontext und Scope** (Kapitel 4): Unternehmen, IT-Landschaft, interessierte Parteien, Scope-Statement.
2. **Asset-Inventar** (5.9): 24 Assets, Schutzbedarf nach dem Maximumprinzip aus Vertraulichkeit, Integrität und Verfügbarkeit.
3. **Risikoanalyse** (6.1.2): Bedrohung × Schwachstelle, Eintrittswahrscheinlichkeit 1–5 × Auswirkung 1–5, Akzeptanzgrenze bei 12.
4. **Risikobehandlung** (6.1.3): Maßnahme je Risiko mit Bezug auf Anhang-A-Controls, Restrisiko.
5. **Statement of Applicability:** alle 93 Controls bewertet, Nichtanwendbarkeit begründet, Reifegrad 0–5.
6. **Dokumente:** Leitlinie, Zugangsrichtlinie, Auditbericht mit Feststellungen und Roadmap.

## Methodik und Annahmen

- Bewertet wurde auf Basis angenommener Interviews, Dokumentensichtung und Begehung (fiktiv); keine Penetrationstests.
- Reifegradskala: 0 nicht vorhanden · 1 ad hoc · 2 teilweise · 3 definiert und dokumentiert · 4 gemessen · 5 optimiert.
- Risikoschwellen: 1–7 niedrig, 8–14 mittel, ≥ 15 hoch; ab 12 besteht Behandlungspflicht.
- Aufwands- und Kostenangaben sind Schätzungen für ein Unternehmen dieser Größe.

## Nutzung

Die Word- und Excel-Dateien können direkt geöffnet und angepasst werden. Die Formeln im Risikoregister und im Dashboard berechnen sich beim Öffnen neu; Dropdowns und bedingte Formatierungen sind gesetzt.

---

## English summary

A fictional medium-sized German bakery (140 employees, 12 branches, online shop) is assessed against ISO/IEC 27001:2022. The repository contains the full consulting deliverable: company and scope profile, asset inventory, risk register with a 5×5 matrix, a Statement of Applicability covering all 93 Annex A controls, two policies and a management audit report with findings and a remediation roadmap.

Headline result: **11 % implementation maturity** (average rating 0.6/5) across 87 applicable controls, 85 controls at maturity level ≤ 1 and 3 high risks out of 18. The five major nonconformities are the missing ISMS itself (clauses 4–10), backup (8.13), authentication and access rights (5.16–5.18, 8.5), technical vulnerability management (8.8) and network security (8.20–8.22). Certification readiness is achievable within 9–12 months.

**Note:** all company data is fictional; this is a portfolio exercise, not a real audit.

## Skills demonstrated

- ISO/IEC 27001:2022 clauses 4–10 and all 93 Annex A controls
- Risk assessment and treatment (likelihood × impact, acceptance criteria, residual risk)
- Statement of Applicability with justified exclusions
- Policy authoring (information security policy, access control and authentication policy)
- Audit reporting: management summary, findings classified as major/minor/observation, roadmap with effort
- Excel modelling: formulas, data validation, conditional formatting, heatmap, dashboard

---

*Version 1.0 · 27.11.2026 · erstellt als Portfolio-Projekt*
