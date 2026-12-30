# NLP-Analyse Rostocker Problemmeldungen

Portfolio zum Projekt Data Analysis (DLBDSEDA02_D).

## Ziel des Projekts

Identifikation und Untersuchung thematischer Schwerpunkte
in kommunalen Problemmeldungen mittels Natural Language Processing.

## Datengrundlage

Klarschiff.HRO-Meldungen der Hanse- und Universitätsstadt Rostock.

Quelle: https://data.gov.de/suche/daten/klarschiff-hro-meldungen

Verwendeter Datenstand: Dezember 2026.

## Vorgehen

1. Datenexploration
2. Textvorverarbeitung
3. Vektorisierung mit Bag-of-Words und TF-IDF
4. Themenmodellierung mit LDA und NMF
5. Stabilitätsprüfung zur Auswahl der Themenanzahl
6. Inhaltliche Themenauswertung
7. Überprüfung der Vorverarbeitung
8. Vergleich mit den städtischen Kategorien

## Ausführung

Die Quelldatei klarschiffhro-meldungen.xlsx im Hauptordner ablegen.

Eine virtuelle Python-Umgebung erstellen und die Bibliotheken
aus requirements.txt installieren.

Die Python-Skripte in numerischer Reihenfolge ausführen.

Die zusammengefassten Ergebnisse befinden sich im Ordner
github_ergebnisse. Die Arbeitsnamen aus Schritt 06 sind vorläufig.

Da die Datenquelle regelmäßig aktualisiert wird, können sich
die Ergebnisse bei einem erneuten Download unterscheiden.