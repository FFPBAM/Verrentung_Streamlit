# Ausschüttungs-VV Rechner

Streamlit-Anwendung für die Vermögensverwaltung der Fürst Fugger Privatbank.
Das Tool simuliert, wie sich unterschiedliche Entnahmehöhen auf verschiedene
Portfoliomischungen auswirken, und wird im Beratungsgespräch eingesetzt.

Kernfrage: Wie lange trägt ein Vermögen eine gewünschte laufende Entnahme, und
mit welcher historischen Wahrscheinlichkeit?

> Historische Ergebnisse sind keine Prognose. Verbindliche Angaben und die
> vollständigen Risikohinweise stehen in der begleitenden Broschüre. Für
> steuerliche Fragen ist ein Steuerberater zuständig.

---

## Inhalt des Repositorys

| Datei | Zweck |
|:---|:---|
| `app.py` | Engine und Streamlit-UI in einer Datei |
| `Daten Verrentung_EUR.xlsx` | Marktdaten, Sheet `Import_Daten` |
| `depot_muster.csv` | Vorlage für den Depot-Upload im Nießbrauchsabschnitt |
| `requirements.txt` | Laufzeitabhängigkeiten |
| `requirements-dev.txt` | nur `pytest`, für die Tests |
| `test_depot.py` | Tests: Depot-Import, Schenkungsrechnung, Story-Charts, UI-Smoke-Tests |
| `config.toml` | Theme in Hausfarbe, Upload-Limit |
| `LICENSE` | MIT |

Die Zugangsdaten für den Login liegen **nicht** im Repository, sondern in den
Streamlit-Cloud-Einstellungen unter *App settings → Secrets*.

Zwei Hinweise zur Ablage:

- `config.toml` liegt im Wurzelverzeichnis und wird dort von Streamlit
  **ignoriert**. Wirksam wird die Datei erst als `.streamlit/config.toml`.
- Das Repository hat zwei Branches. `dev` ist der aktuelle Stand und die
  Quelle für das Deployment; `main` ist älter und enthält weder den
  Depot-Import noch den Schenkungsteil.

---

## Lokal starten

```bash
git clone <repo-url>
cd <repo>

python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

pip install -r requirements.txt

cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# Benutzer und Passwörter in der Datei eintragen

streamlit run app.py
```

## Deployment über Streamlit Cloud

1. Repository verbinden, Hauptdatei `app.py`.
2. Unter **App settings → Secrets** den Block aus
   `.streamlit/secrets.toml.example` eintragen und mit echten Zugangsdaten füllen.
3. `Daten Verrentung_EUR.xlsx` muss im Repository-Wurzelverzeichnis liegen,
   sonst greift nur der Upload-Weg in der Seitenleiste.

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

90 Tests in vier Teilen: Depot-Import, Schenkungsrechnung, Story-Charts in
Tab 1 und zwei Smoke-Tests, die die UI-Blöcke gegen ein nachgebautes Streamlit
ausführen. Die Smoke-Tests lesen die Blöcke über Marker direkt aus `app.py`,
prüfen also immer die eingebaute Fassung.

Der Import von `app.py` startet weder eine Simulation noch die UI. Die gesamte
Oberfläche liegt in `run_app()`.

---

## Fachlicher Rahmen

**Simulation.** Historische Kohortensimulation, kein Monte Carlo. Über die
Zeitreihe wird ein rollierendes Fenster der Länge `horizon_years × 12` gelegt.
Jede Startmonatskohorte ergibt einen Vermögenspfad. Erfolg heißt: das Vermögen
bleibt über den gesamten Horizont positiv.

**Assets.** MSCI World (NDDUWI, Net Total Return, EUR), REXP, Gold. Die
Differenz zu 100 % wird automatisch als Liquidität mit 0 % Ertrag ergänzt.

**Rechenkette.**
1. Monatliche Nominalrenditen aus Indexständen
2. optionaler Gebührenabzug (monatlich anteilig, multiplikativ)
3. optionale Deflationierung mit deutscher Inflation → Realrenditen
4. gewichtete Portfoliorendite (implizit monatliches Rebalancing)
5. Entnahmesimulation mit Cost-Basis-Steuermodell

**Steuermodell.** Auf jeden Verkauf wird der anteilige Gewinn nach dem
Verhältnis Buchgewinn zu Marktwert ermittelt und besteuert. Die Entnahme ist ein
Nettobetrag, der Bruttoverkauf wird entsprechend hochgerechnet. Nicht
abgebildet: Vorabpauschale, Teilfreistellung, Sparerpauschbetrag, Soli,
Kirchensteuer, Verlustverrechnungstöpfe.

**Entnahme.** Konstanter Betrag pro Monat. Im Realmodus ist die Entnahme damit
inflationsindexiert (konstante Kaufkraft), im Nominalmodus konstant nominal.

---

## Historische Bandbreite (Tab 1)

Der Tab beginnt unverändert mit dem **Fan-Chart**: jeder historische Verlauf,
Bänder für die Quantile, Median, bester und schlechtester Verlauf. Darunter
folgen drei Grafiken, die der Reihe nach die Fragen beantworten, die Kunden zu
diesem Bild stellen. Bildsprache und Lesart stammen aus der Kundenpräsentation
vom 27.11.2026 (Folien 7 bis 9), damit Vortrag und Tool dasselbe zeigen.

| Abschnitt | Funktion | Was er beantwortet |
|:---|:---|:---|
| Restvermögen am Ende | `plot_bandbreite_restvermoegen()` | Frisst die Entnahme die Substanz auf? Ein Balken vom ungünstigsten bis zum günstigsten Verlauf, Median als Punkt, Referenzlinie beim Startvermögen |
| Restvermögen je Entnahmehöhe | `compute_entnahmestufen()`, `plot_entnahmestufen()` | Was ändert die Höhe? Mehrere Bandbreiten an derselben Referenzlinie, der eingestellte Satz hervorgehoben |
| Herkunft der Ausschüttung | `compute_ertragsquellen()`, `plot_ertragsquellen()` | Wie kann das sein? Wasserfall aus Start, Erträgen, Steuern, Entnahmen und Rest für den mittleren Verlauf |

**Rechenaufwand.** `compute_entnahmestufen()` rechnet standardmäßig vier Stufen
um den eingestellten Satz herum (−0,50, −0,25, ±0 und +0,25 Prozentpunkte).
Eine Stufe kostet etwa so viel wie der Fan-Chart selbst, in Summe rund eine
halbe Sekunde. Die Berechnung läuft im Button-Pfad, die Ergebnisse liegen in
`st.session_state["results"]` unter `entnahmestufen` und `ertragsquellen`.

**Zerlegung im Wasserfall.** Die Erträge sind ein Residuum, damit die Zerlegung
exakt aufgeht:

```
Restvermögen = Startvermögen + Erträge − Steuern − Entnahmen
```

Sie verstehen sich damit nach Gebühren und vor Steuer. Die Aufteilung der
Entnahmen in „aus Ertrag" und „aus Substanz" ergibt sich aus dem Vergleich der
Erträge nach Steuer mit der Entnahmesumme.

**Farbe.** Die Story-Charts nutzen zusätzlich `ACCENT_GOLD` (`#b68f56`) aus der
Kundenpräsentation für die Referenzlinie und den Ertragsbalken. Der Kontrast
dieser Farbe gegen Weiß liegt unter 3:1, deshalb ist in diesen Charts jede
Marke zusätzlich direkt mit ihrem Betrag beschriftet; die Farbe trägt nie
allein eine Information.

---

## Nießbrauch (Tab 4)

Der Tab kennt zwei Wege zum Jahreswert. Beide multiplizieren ihn mit dem nach
§ 14 BewG interpolierten Vervielfältiger und deckeln ihn nach § 16 BewG auf ein
Achtzehnkommasechstel des Vermögens.

**Weg 1 — Renditeannahmen (oberer Abschnitt).**
Jahreswert = gewichtete laufende Ertragsrendite × Startvermögen. Deckelungsbasis
ist das Startvermögen aus der Seitenleiste.

**Weg 2 — Depotdatei (unterer Abschnitt).**
Jahreswert = Summe der konkreten Dividenden und Kupons je Position.
Deckelungsbasis ist die Summe der Kurswerte aus der hochgeladenen Datei. Dieser
Weg ist für die Weitergabe an den Steuerberater gedacht; die Positionsübersicht
lässt sich als CSV exportieren.

### Format der Depot-CSV

Semikolon-getrennt, UTF-8 mit BOM, deutsches Zahlenformat (`1.234,56`).
Spaltennamen in der ersten Zeile. `depot_muster.csv` im Repository ist eine
lauffähige Vorlage, die auch in der App heruntergeladen werden kann.

| Spalte | Pflicht | Inhalt |
|:---|:---|:---|
| `isin` | ja¹ | ISIN, bevorzugt gegenüber WKN |
| `wkn` | ja¹ | WKN als Alternative oder Ergänzung |
| `name` | ja | Wertpapierbezeichnung |
| `assetklasse` | ja | `aktien`, `renten`, `fonds`, `edelmetall`, `liquiditaet`, `sonstige` |
| `bestand` | ja | Stück bei Aktien und Fonds, Nominal bei Renten |
| `waehrung` | ja | ISO-Code, z. B. `EUR`, `USD` |
| `kurs` | ja | Kurs in Handelswährung, bei Renten in Prozent vom Nominal |
| `devisenkurs` | ja | Fremdwährung je 1 EUR, `1` bei EUR |
| `kurswert_eur` | ja | Marktwert in EUR zum Stichtag |
| `ertrag_basis` | ja | `je_stueck`, `prozent_nominal` oder `betrag_gesamt` |
| `ertrag_je_einheit` | ja² | Dividende je Stück bzw. Kupon in Prozent p.a. |
| `ertrag_pa_eur` | ja² | Jahresertrag der Position in EUR |
| `ertragsart` | ja | `dividende`, `kupon`, `ausschuettung`, `thesaurierend`, `kein_ertrag` |
| `zahlungsfrequenz` | nein | `jaehrlich`, `halbjaehrlich`, `quartal`, `monatlich` |
| `faelligkeit` | empfohlen | `JJJJ-MM-TT`, nur bei Renten |
| `ertrag_quelle` | empfohlen | z. B. `prospekt_kupon`, `letzte_ausschuettung`, `schaetzung` |
| `stichtag` | ja | Bewertungsstichtag, `JJJJ-MM-TT`, in jeder Zeile gleich |

¹ mindestens eine der beiden Spalten.
² `ertrag_pa_eur` ist die maßgebliche Größe. Fehlt sie, wird sie aus
`ertrag_basis`, `ertrag_je_einheit`, `bestand` und `devisenkurs` berechnet. Sind
beide vorhanden, wird gerechnet und gegen den gelieferten Wert geprüft; eine
Abweichung über einem Prozent erzeugt eine Warnung.

`ertrag_je_einheit` steht in **Handelswährung**, die Umrechnung läuft über
`devisenkurs`. Die Angabe bleibt dadurch stabil, wenn sich der Devisenkurs ändert.

Die alten Exportspalten (`WP Name`, `Auszahlung in Eur pro Titel`,
`Auszahlung in Eur`, `Aktueller Devisenkurs`) werden automatisch auf das neue
Schema gemappt. Ohne `ertrag_basis` kann der Kupon aber nicht geprüft werden.

### Personenbezogene Daten

Enthält die Datei eine Spalte, deren Name auf Kundenbezug hindeutet
(Depotnummer, Kontonummer, Inhaber, Name, IBAN, Adresse, Geburtsdatum,
Steuernummer, Telefon, E-Mail, Berater), wird der Upload abgelehnt. Diese
Spalten sind vor dem Export zu entfernen.

### Behandlung fälliger Anleihen

Ein Kupon endet mit der Fälligkeit, § 14 BewG verlangt aber einen dauerhaften
Jahreswert. Nach Fälligkeit wird deshalb der Rückzahlungsbetrag (Nominal zu
100 %) zur eingestellten Wiederanlagerendite angelegt. Der Jahreswert ist der
zeitgewichtete Durchschnitt beider Phasen über die Restlebenserwartung T:

```
jahreswert = (min(t_f, T) × ertrag_heute + max(0, T − t_f) × ertrag_wiederanlage) / T
```

Diese Gewichtung ist **undiskontiert**, der Vervielfältiger dagegen ein
Barwertfaktor. Späte Perioden werden dadurch leicht übergewichtet. Die exakte
Alternative wäre eine Aufteilung in einen befristeten und einen aufgeschobenen
Nießbrauch mit getrennten Vervielfältigern. Der Wert ist als Näherung
gekennzeichnet, die gewichtete Restlaufzeit des Rentenanteils wird separat
ausgewiesen.

### Weitere Konventionen

- Laufende Kosten (Vermögensverwaltungs- und Depotgebühr) werden **nicht** vom
  Jahreswert abgezogen. Ob der Nießbraucher sie trägt, richtet sich nach der
  Nießbrauchsvereinbarung. Ein Hinweis steht in der App.
- Thesaurierende Positionen werden mit 0 € angesetzt.
- Die Restlebenserwartung ist im oberen Teil eine manuelle Eingabe. Im
  Schenkungsteil weiter unten wird sie dagegen aus der amtlichen BMF-Tabelle
  abgelesen, aus Alter und Geschlecht.

---

## Schenkung unter Nießbrauchsvorbehalt (Tab 4, unterster Abschnitt)

Dieser Abschnitt dreht die Nießbrauchsrechnung um. Statt zu fragen, was ein
Nießbrauch wert ist, ermittelt er, welcher Betrag unter Nießbrauchsvorbehalt
übertragen werden kann, ohne dass Schenkungsteuer anfällt:

```
Schenkungsbetrag = Freibetrag / (1 − Jahreswert-Quote × Vervielfältiger)
```

Weil der Kapitalwert des vorbehaltenen Nießbrauchs den steuerpflichtigen Erwerb
mindert, liegt dieser Betrag über dem persönlichen Freibetrag. Zusätzlich wird
die Schenkungsteuer ausgewiesen, die ohne den Vorbehalt angefallen wäre.

### Rechtsgrundlagen im Code

| Was | Wo | Grundlage |
|:---|:---|:---|
| Vervielfältiger nach Alter und Geschlecht | `_BMF_VF_2026`, `get_vervielfaeltiger_bmf()` | BMF-Schreiben vom 21.10.2025, Sterbetafel 2022/2024, Zins 5,5 % |
| Persönliche Freibeträge und Steuerklassen | `BESCHENKTE` | §§ 15, 16 ErbStG |
| Steuersätze und Härteausgleich | `_ERBSTG_SAETZE`, `schenkungsteuer()` | § 19 Abs. 1 und 3 ErbStG |
| Abrundung auf volle 100 € | `abrunden_erwerb()` | § 10 Abs. 1 ErbStG |
| Deckelung des Jahreswerts auf 1/18,6 | `JAHRESWERT_HOECHSTQUOTE` | § 16 BewG |
| Zehnjahresfrist | Eingabefeld „bereits genutzter Freibetrag" | § 14 ErbStG |

Die Vervielfältiger werden **abgelesen, nicht gerechnet**. Maßgeblich ist der im
BMF-Schreiben veröffentlichte Wert, weil das Finanzamt genau diesen anwendet.
Eine selbst gerechnete, auf der dritten Stelle abweichende Zahl wäre gegenüber
dem Steuerberater ein Nachteil.

Der Jahreswert wird aus der Depotdatei übernommen, wenn eine hochgeladen wurde,
sonst aus den Renditeannahmen darüber. Beides lässt sich überschreiben.

### Referenzfall

Zur Kontrolle nach Änderungen, abgedeckt durch `test_referenzfall_*`:
80 Jahre, männlich, Tochter/Sohn, Jahreswert 3,06 % ergibt **499.485 €**
Schenkungsbetrag und **10.934 €** ersparte Steuer.

### Vor dem 1. Januar 2027

Die hinterlegte Tabelle gilt für Bewertungsstichtage bis zum 31.12.2026. Für
Stichtage ab 2027 gilt das BMF-Schreiben vom 22.10.2026
(Az. IV D 4 - S 3104/00002/016/003, Sterbetafel 2023/2025).

Einbau dann: zweites Dict `_BMF_VF_2027` im gleichen Format anlegen und in
`_BMF_VF_TABELLEN` als `2027: _BMF_VF_2027` eintragen. Mehr ist nicht nötig,
`get_vervielfaeltiger_bmf()` wählt anhand des Stichtagsjahrs aus. Bis dahin
weist das Tool für Stichtage ab 2027 einen Hinweis aus, dass mit der Tabelle
für 2026 gerechnet wird.

### Offene Punkte

- **Compliance.** Der Abschnitt nennt einen konkreten Schenkungsbetrag und
  beziffert einen Steuervorteil. Das geht über eine Kapitalwertberechnung
  hinaus und sollte vor dem Einsatz am Kunden freigegeben werden.
- **Geschlechtsspezifische Tabelle.** Die amtliche Tabelle ist nach Geschlecht
  getrennt; zur Verfassungsmäßigkeit dieser Differenzierung läuft eine
  Diskussion. Die Anwendung ist unstrittig, die Beschriftung im Kundentool
  sollte abgestimmt werden.
- **Freibeträge.** Zu § 16 ErbStG ist ein Normenkontrollantrag Bayerns beim
  BVerfG anhängig (1 BvF 1/23). Die Werte stehen gebündelt in `BESCHENKTE`.
- Ein Zehnjahres-Verlauf mehrerer aufeinanderfolgender Schenkungen ist **nicht**
  enthalten. Mit steigendem Alter sinkt der Vervielfältiger, spätere
  Schenkungen übertragen also weniger.

---

## Bekannte Baustellen

- `st.set_page_config()` steht in `run_app()` nach `check_login()` und damit
  nach anderen Streamlit-Aufrufen. Streamlit erwartet es als ersten Befehl.
- Der Print-CSS-Block läuft auf Modulebene und damit auch beim reinen Import.
- Die Erfolgskurve rechnet jede Rate über alle Kohorten neu und ist der
  langsamste Teil. Caching wäre möglich.
- Gebühren werden auch auf den Liquiditätsanteil angewendet.
- Monatliches Rebalancing ist eine Modellannahme, keine Abbildung der realen
  Umsetzung im Mandat.
- Bei langem Horizont und kurzer Historie bleiben wenige Kohorten übrig; die
  Erfolgsquote ist dann statistisch schwach.
- Es liegen **zwei** Vervielfältiger-Quellen nebeneinander: der obere Teil von
  Tab 4 nutzt weiterhin `_VERVIELFAELTIGER_TABLE` nach Restlebenserwartung, der
  Schenkungsteil die amtliche Tabelle nach Alter und Geschlecht. Die Werte
  weichen um −1,0 % bis +4,2 % voneinander ab. Eine Umstellung des oberen Teils
  würde dessen Ergebnisse ändern und steht deshalb aus.

## Hinweis zur Datenlizenz

`Daten Verrentung_EUR.xlsx` enthält Indexdaten (u. a. NDDUWI, REXP). Vor der
Veröffentlichung in einem **öffentlichen** Repository ist die Weitergabe mit dem
jeweiligen Datenanbieter zu klären. Für ein privates Repository ist das
unkritisch.

## Lizenz

MIT, siehe `LICENSE`. Die Lizenz betrifft den Code, nicht die Marktdaten.
