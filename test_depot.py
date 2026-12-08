"""
Tests für app.py.

Drei Bereiche:
  1. Depot-Import des Nießbrauchsabschnitts (Zahlenparser, Validierung, Erträge)
  2. Schenkung unter Nießbrauchsvorbehalt (§§ 14, 16 BewG, ErbStG)
  3. Smoke-Test des zugehörigen UI-Blocks gegen ein nachgebautes Streamlit

Ausführen:
    pip install -r requirements-dev.txt
    pytest

Der Import von app.py darf weder eine Simulation noch die Streamlit-UI starten;
genau das prüfen die Tests implizit, indem der Import ohne laufenden
Streamlit-Kontext gelingt.

Die drei Bereiche liegen in einer Datei, damit im Repository nur bestehende
Dateien ersetzt werden müssen. Eine Aufteilung in test_depot.py,
test_schenkung.py und test_ui_smoke.py ist jederzeit möglich; die Abschnitte
sind unten klar getrennt.
"""

import io
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))

import app  # noqa: E402

HIER = Path(__file__).resolve().parent

# Aus app.py gespiegelt, damit die Tests unten kurz bleiben
BESCHENKTE              = app.BESCHENKTE
JAHRESWERT_HOECHSTQUOTE = app.JAHRESWERT_HOECHSTQUOTE
compute_schenkung_mit_niessbrauch = app.compute_schenkung_mit_niessbrauch
COMPANY_BLUE  = app.COMPANY_BLUE
BAND_80_COLOR = app.BAND_80_COLOR


# ===========================================================================
# TEIL 1 - DEPOT-IMPORT
# ===========================================================================

# ---------------------------------------------------------------------------
# Zahlenparser
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "roh, erwartet",
    [
        ("1.234,56", 1234.56),
        ("35.000", 35000.0),
        ("97,87", 97.87),
        ("1,1652", 1.1652),
        ("2,63%", 2.63),
        ("660.36", 660.36),
        ("1 234,50", 1234.50),
        (1500, 1500.0),
    ],
)
def test_to_float(roh, erwartet):
    assert app._to_float(roh) == pytest.approx(erwartet)


def test_to_float_leer():
    for roh in ("", "-", "n/a", None):
        assert not np.isfinite(app._to_float(roh))


# ---------------------------------------------------------------------------
# Einlesen und Validierung
# ---------------------------------------------------------------------------

def test_muster_csv_laedt():
    df = app.load_depot_csv(io.StringIO(app.DEPOT_MUSTER_CSV))
    assert len(df) == 6
    for spalte in app.DEPOT_PFLICHTSPALTEN:
        assert spalte in df.columns


def test_personenbezug_wird_abgelehnt():
    csv = (
        "isin;name;assetklasse;kurswert_eur;ertragsart;Depotnummer;Kundenname\n"
        "X;Y;aktien;100;dividende;123;Mustermann\n"
    )
    with pytest.raises(PermissionError) as exc:
        app.load_depot_csv(io.StringIO(csv))
    assert "Depotnummer" in str(exc.value)
    assert "Kundenname" in str(exc.value)


def test_fehlende_pflichtspalten():
    with pytest.raises(KeyError):
        app.load_depot_csv(io.StringIO("isin;name\nA;B\n"))


def test_alte_spaltennamen_werden_gemappt():
    """Der bisherige Depotexport soll ohne Umbenennung lesbar bleiben."""
    csv = (
        "WKN;WP Name;Bestand;Kurswert;Kurs;Auszahlung in Eur pro Titel;"
        "Auszahlung in Eur;Aktueller  Devisenkurs;Assetklasse;ertragsart\n"
        "DE0008404005;Allianz SE;67;30.183,50;450,5;17,03;1.140,89;1;aktien;dividende\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    assert df.loc[0, "name"] == "Allianz SE"
    assert df.loc[0, "kurswert_eur"] == pytest.approx(30183.50)
    assert df.loc[0, "ertrag_pa_eur"] == pytest.approx(1140.89)


# ---------------------------------------------------------------------------
# Ertragsermittlung
# ---------------------------------------------------------------------------

def test_kupon_faktor_zehn_wird_erkannt():
    """Der bekannte Faktor-10-Fehler in der bisherigen Datei muss auffallen."""
    csv = (
        "isin;name;assetklasse;bestand;kurswert_eur;ertrag_basis;"
        "ertrag_je_einheit;ertrag_pa_eur;ertragsart;faelligkeit\n"
        "XS3229496180;Deutsche Post;renten;35.000;35.049,52;prozent_nominal;"
        "3,00;105;kupon;2031-11-25\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    daten, warnungen = app.berechne_ertraege(df)
    assert daten.loc[0, "ertrag_pa_eur_calc"] == pytest.approx(1050.0)
    assert any("weicht" in w for w in warnungen)


def test_dividende_in_fremdwaehrung():
    csv = (
        "isin;name;assetklasse;bestand;waehrung;devisenkurs;kurswert_eur;"
        "ertrag_basis;ertrag_je_einheit;ertragsart\n"
        "US00287Y1091;AbbVie;aktien;116;USD;1,1652;25.700,79;je_stueck;6,63;dividende\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    daten, _ = app.berechne_ertraege(df)
    assert daten.loc[0, "ertrag_pa_eur_calc"] == pytest.approx(116 * 6.63 / 1.1652)


def test_thesaurierend_ist_null():
    csv = (
        "isin;name;assetklasse;kurswert_eur;ertrag_basis;ertragsart\n"
        "IE00B4L5Y983;Core MSCI World;fonds;50.000;betrag_gesamt;thesaurierend\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    daten, warnungen = app.berechne_ertraege(df)
    assert daten.loc[0, "ertrag_pa_eur_calc"] == 0.0
    assert any("thesaurierend" in w for w in warnungen)


# ---------------------------------------------------------------------------
# Nießbrauchswert aus dem Depot
# ---------------------------------------------------------------------------

def test_wiederanlage_zeitgewichtet():
    """
    Kupon 1.050 EUR bis Fälligkeit in t Jahren, danach 35.000 * 3 % = 1.050 EUR.
    Bei identischem Niveau muss der Jahreswert unverändert bleiben.
    """
    csv = (
        "isin;name;assetklasse;bestand;kurswert_eur;ertrag_basis;"
        "ertrag_je_einheit;ertragsart;faelligkeit;stichtag\n"
        "X;Anleihe;renten;35.000;35.000,00;prozent_nominal;3,00;kupon;2031-11-25;2026-08-28\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    res = app.compute_niessbrauch_aus_depot(df, restlebenserwartung=20.0, wiederanlagerendite=0.03)
    assert res["jahreswert_roh"] == pytest.approx(1050.0, rel=1e-6)


def test_wiederanlage_senkt_jahreswert():
    """Niedrigere Wiederanlagerendite muss den nachhaltigen Jahreswert senken."""
    csv = (
        "isin;name;assetklasse;bestand;kurswert_eur;ertrag_basis;"
        "ertrag_je_einheit;ertragsart;faelligkeit;stichtag\n"
        "X;Anleihe;renten;35.000;35.000,00;prozent_nominal;4,00;kupon;2031-11-25;2026-08-28\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    hoch = app.compute_niessbrauch_aus_depot(df, 20.0, 0.04)["jahreswert_roh"]
    tief = app.compute_niessbrauch_aus_depot(df, 20.0, 0.01)["jahreswert_roh"]
    assert tief < hoch


def test_deckelung_paragraph_16():
    """Ein extrem hoher Ertrag muss auf Depotwert / 18,6 gedeckelt werden."""
    csv = (
        "isin;name;assetklasse;kurswert_eur;ertrag_basis;ertrag_pa_eur;ertragsart\n"
        "X;Hochertrag;aktien;100.000,00;betrag_gesamt;50.000,00;dividende\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    res = app.compute_niessbrauch_aus_depot(df, 20.0, 0.03)
    assert res["cap_aktiv"] is True
    assert res["jahreswert"] == pytest.approx(100_000.0 / 18.6)


def test_deckelung_nutzt_depotwert_nicht_startvermoegen():
    csv = (
        "isin;name;assetklasse;kurswert_eur;ertrag_basis;ertrag_pa_eur;ertragsart\n"
        "X;A;aktien;60.000,00;betrag_gesamt;1.000,00;dividende\n"
        "Y;B;aktien;40.000,00;betrag_gesamt;500,00;dividende\n"
    )
    df = app.load_depot_csv(io.StringIO(csv))
    res = app.compute_niessbrauch_aus_depot(df, 20.0, 0.03)
    assert res["vermoegen"] == pytest.approx(100_000.0)
    assert res["jahreswert_cap"] == pytest.approx(100_000.0 / 18.6)


def test_niessbrauchswert_ist_jahreswert_mal_vervielfaeltiger():
    df = app.load_depot_csv(io.StringIO(app.DEPOT_MUSTER_CSV))
    res = app.compute_niessbrauch_aus_depot(df, 20.0, 0.03)
    assert res["niessbrauchswert"] == pytest.approx(
        res["jahreswert"] * res["vervielfaeltiger"]
    )


# ---------------------------------------------------------------------------
# Regression: bestehende Engine unverändert
# ---------------------------------------------------------------------------

def test_compute_niessbrauch_unveraendert():
    res = app.compute_niessbrauch(
        initial_wealth=1_000_000.0,
        weights={"msci_world": 0.60, "rexp": 0.35, "Gold": 0.05},
        dividendenrendite=0.01,
        kuponrendite=0.03,
        goldrendite=0.0,
        restlebenserwartung=20.0,
    )
    assert res["rendite_gewichtet"] == pytest.approx(0.0165)
    assert res["jahreswert_roh"] == pytest.approx(16_500.0)
    assert res["cap_aktiv"] is False
    assert res["vervielfaeltiger"] == pytest.approx(12.1)
    assert res["niessbrauchswert"] == pytest.approx(199_650.0)


def test_vervielfaeltiger_interpolation():
    assert app.get_vervielfaeltiger(20) == pytest.approx(12.1)
    assert app.get_vervielfaeltiger(20.5) == pytest.approx(12.25)
    assert app.get_vervielfaeltiger(0.5) == pytest.approx(0.9)
    assert app.get_vervielfaeltiger(95) == pytest.approx(13.4)


# ===========================================================================
# TEIL 2 - SCHENKUNG UNTER NIESSBRAUCHSVORBEHALT
# ===========================================================================

# ---------------------------------------------------------------------------
# Referenzfall aus dem Vergleichsrechner
# ---------------------------------------------------------------------------

def test_referenzfall_schenkungsbetrag():
    """80 Jahre, männlich, Tochter/Sohn, Jahreswert 3,06 % -> 499.485 EUR."""
    res = app.compute_schenkung_mit_niessbrauch(
        beschenkter="kind", alter=80, geschlecht="maennlich",
        jahreswert_quote=0.0306, stichtagsjahr=2026,
    )
    assert res["vervielfaeltiger"] == pytest.approx(6.509)
    assert res["schenkungsbetrag"] == pytest.approx(499_485.0, abs=1.0)


def test_referenzfall_steuervorteil():
    """Derselbe Fall muss 10.934 EUR Steuervorteil ergeben."""
    res = app.compute_schenkung_mit_niessbrauch(
        beschenkter="kind", alter=80, geschlecht="maennlich",
        jahreswert_quote=0.0306, stichtagsjahr=2026,
    )
    assert res["erwerb_ohne_abgerundet"] == pytest.approx(99_400.0)
    assert res["steuersatz_ohne"] == pytest.approx(0.11)
    assert res["steuervorteil"] == pytest.approx(10_934.0, abs=1.0)


def test_referenzfall_erwerb_ist_genau_freibetrag():
    """Konstruktionsgemäß bleibt nach Abzug des Nießbrauchs genau der Freibetrag."""
    res = app.compute_schenkung_mit_niessbrauch(
        beschenkter="kind", alter=80, geschlecht="maennlich",
        jahreswert_quote=0.0306, stichtagsjahr=2026,
    )
    erwerb = res["schenkungsbetrag"] - res["niessbrauchswert"]
    assert erwerb == pytest.approx(res["freibetrag"], abs=0.01)
    assert res["steuer_mit_niessbrauch"] == 0.0


# ---------------------------------------------------------------------------
# Vervielfältiger-Tabelle
# ---------------------------------------------------------------------------

def test_tabelle_vollstaendig():
    assert len(app._BMF_VF_2026) == 101
    assert set(app._BMF_VF_2026) == set(range(101))


def test_tabelle_stuetzwerte():
    """Stichproben gegen das BMF-Schreiben vom 21.10.2025."""
    assert app.get_vervielfaeltiger_bmf(0,  "maennlich")["vervielfaeltiger"] == pytest.approx(18.402)
    assert app.get_vervielfaeltiger_bmf(0,  "weiblich")["vervielfaeltiger"]  == pytest.approx(18.465)
    assert app.get_vervielfaeltiger_bmf(65, "maennlich")["vervielfaeltiger"] == pytest.approx(11.444)
    assert app.get_vervielfaeltiger_bmf(65, "weiblich")["vervielfaeltiger"]  == pytest.approx(12.583)
    assert app.get_vervielfaeltiger_bmf(80, "maennlich")["vervielfaeltiger"] == pytest.approx(6.509)


def test_vervielfaeltiger_faellt_mit_dem_alter():
    werte = [app.get_vervielfaeltiger_bmf(a, "maennlich")["vervielfaeltiger"] for a in range(0, 101)]
    assert all(werte[i] > werte[i + 1] for i in range(len(werte) - 1))


def test_frauen_haben_hoeheren_vervielfaeltiger():
    for alter in (0, 30, 65, 80, 95, 100):
        m = app.get_vervielfaeltiger_bmf(alter, "maennlich")["vervielfaeltiger"]
        w = app.get_vervielfaeltiger_bmf(alter, "weiblich")["vervielfaeltiger"]
        assert w > m


def test_alter_ueber_100_nutzt_sammelzeile():
    a = app.get_vervielfaeltiger_bmf(100, "weiblich")["vervielfaeltiger"]
    b = app.get_vervielfaeltiger_bmf(107, "weiblich")["vervielfaeltiger"]
    assert a == b


def test_unbekanntes_geschlecht():
    with pytest.raises(ValueError):
        app.get_vervielfaeltiger_bmf(65, "divers")


def test_stichtag_2027_markiert_tabelle_als_veraltet():
    """Solange nur der Jahrgang 2026 hinterlegt ist, muss 2027 auffallen."""
    res = app.get_vervielfaeltiger_bmf(70, "maennlich", stichtagsjahr=2027)
    assert res["tabelle_ab_jahr"] == 2026
    assert res["tabelle_veraltet"] is True
    assert app.get_vervielfaeltiger_bmf(70, "maennlich", stichtagsjahr=2026)["tabelle_veraltet"] is False


# ---------------------------------------------------------------------------
# Steuerberechnung
# ---------------------------------------------------------------------------

def test_abrundung_auf_volle_hundert():
    assert app.abrunden_erwerb(99_485.0) == 99_400.0
    assert app.abrunden_erwerb(100.0)    == 100.0
    assert app.abrunden_erwerb(99.0)     == 0.0
    assert app.abrunden_erwerb(-50.0)    == 0.0


@pytest.mark.parametrize(
    "erwerb, klasse, satz",
    [
        ( 75_000.0, 1, 0.07),
        ( 75_100.0, 1, 0.11),
        (300_000.0, 1, 0.11),
        (600_000.0, 1, 0.15),
        ( 75_000.0, 2, 0.15),
        ( 75_000.0, 3, 0.30),
        (13_000_000.0, 3, 0.50),
    ],
)
def test_steuersatzstufen(erwerb, klasse, satz):
    assert app.schenkungsteuer(erwerb, klasse)["steuersatz"] == pytest.approx(satz)


def test_haerteausgleich_greift_knapp_ueber_der_grenze():
    """
    Bei 75.100 EUR in Klasse I wären 11 % = 8.261 EUR fällig, an der Grenze
    aber nur 7 % von 75.000 = 5.250 EUR. Der Mehrbetrag darf nur aus der
    Hälfte der 100 EUR Überhang gedeckt werden: 5.250 + 50 = 5.300 EUR.
    """
    res = app.schenkungsteuer(75_100.0, 1)
    assert res["steuer"] == pytest.approx(5_300.0)
    assert res["haerteausgleich"] > 0


def test_haerteausgleich_greift_oberhalb_nicht_mehr():
    res = app.schenkungsteuer(300_000.0, 1)
    assert res["steuer"] == pytest.approx(33_000.0)
    assert res["haerteausgleich"] == 0.0


def test_steuer_null_ohne_erwerb():
    assert app.schenkungsteuer(0.0, 1)["steuer"] == 0.0


# ---------------------------------------------------------------------------
# Freibeträge
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "key, freibetrag, klasse",
    [
        ("ehegatte",                    500_000.0, 1),
        ("kind",                        400_000.0, 1),
        ("enkel_elternteil_verstorben", 400_000.0, 1),
        ("enkel",                       200_000.0, 1),
        ("eltern",                       20_000.0, 2),
        ("geschwister",                  20_000.0, 2),
        ("nichte_neffe",                 20_000.0, 2),
        ("lebensgefaehrte",              20_000.0, 3),
    ],
)
def test_freibetraege(key, freibetrag, klasse):
    assert app.BESCHENKTE[key]["freibetrag"] == freibetrag
    assert app.BESCHENKTE[key]["steuerklasse"] == klasse


def test_hoeherer_freibetrag_ergibt_hoehere_schenkung():
    kind = app.compute_schenkung_mit_niessbrauch("kind", 70, "maennlich", 0.03)
    ehe  = app.compute_schenkung_mit_niessbrauch("ehegatte", 70, "maennlich", 0.03)
    assert ehe["schenkungsbetrag"] > kind["schenkungsbetrag"]
    assert ehe["schenkungsbetrag"] / kind["schenkungsbetrag"] == pytest.approx(500 / 400)


def test_verbrauchter_freibetrag_senkt_die_schenkung():
    voll = app.compute_schenkung_mit_niessbrauch("kind", 70, "maennlich", 0.03)
    halb = app.compute_schenkung_mit_niessbrauch("kind", 70, "maennlich", 0.03,
                                             freibetrag_verbraucht=200_000.0)
    assert halb["freibetrag"] == 200_000.0
    assert halb["schenkungsbetrag"] == pytest.approx(voll["schenkungsbetrag"] / 2)


def test_unbekannter_beschenkter():
    with pytest.raises(ValueError):
        app.compute_schenkung_mit_niessbrauch("patenkind", 70, "maennlich", 0.03)


# ---------------------------------------------------------------------------
# Randfälle der Umkehrrechnung
# ---------------------------------------------------------------------------

def test_jahreswert_wird_nach_paragraf_16_bewg_gedeckelt():
    res = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", jahreswert_quote=0.09)
    assert res["quote_gedeckelt"] is True
    assert res["jahreswert_quote"] == pytest.approx(1 / 18.6)


def test_sehr_junger_niessbraucher_ist_nicht_belastbar():
    """Hoher Vervielfältiger und voller Jahreswert treiben den Nenner gegen null."""
    res = app.compute_schenkung_mit_niessbrauch("kind", 0, "weiblich", jahreswert_quote=0.0537)
    assert res["belastbar"] is False


def test_hoher_hebel_wird_gekennzeichnet():
    """Alter 30 ist rechnerisch gültig, der Hebel aber extrem: 400k -> gut 7 Mio."""
    res = app.compute_schenkung_mit_niessbrauch("kind", 30, "weiblich", jahreswert_quote=0.0537)
    assert res["belastbar"] is True
    assert res["hoher_hebel"] is True
    assert res["schenkungsbetrag"] > 5 * res["freibetrag"]


def test_normalfall_ohne_hebelhinweis():
    res = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", 0.0306)
    assert res["hoher_hebel"] is False


def test_schenkung_ueber_dem_vermoegen_wird_gemeldet():
    res = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", 0.0306,
                                            vermoegen=300_000.0)
    assert res["uebersteigt_vermoegen"] is True
    ok = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", 0.0306,
                                           vermoegen=1_000_000.0)
    assert ok["uebersteigt_vermoegen"] is False


def test_hoher_jahreswert_erhoeht_die_schenkung():
    niedrig = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", 0.02)
    hoch    = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", 0.04)
    assert hoch["schenkungsbetrag"] > niedrig["schenkungsbetrag"]


def test_ohne_niessbrauch_entspricht_schenkung_dem_freibetrag():
    res = app.compute_schenkung_mit_niessbrauch("kind", 80, "maennlich", jahreswert_quote=0.0)
    assert res["schenkungsbetrag"] == pytest.approx(400_000.0)
    assert res["steuervorteil"] == pytest.approx(0.0)


def test_aeltere_schenker_koennen_weniger_uebertragen():
    """Je älter, desto kleiner der Vervielfältiger und damit der Hebel."""
    jung = app.compute_schenkung_mit_niessbrauch("kind", 65, "maennlich", 0.03)
    alt  = app.compute_schenkung_mit_niessbrauch("kind", 90, "maennlich", 0.03)
    assert jung["schenkungsbetrag"] > alt["schenkungsbetrag"]


# ===========================================================================
# TEIL 3 - SMOKE-TEST DES UI-BLOCKS
#
# Der UI-Block wird direkt aus app.py gelesen, zwischen den Markern
# "SCHENKUNG-UI: ANFANG" und "SCHENKUNG-UI: ENDE", und gegen ein
# nachgebautes Streamlit ausgefuehrt.
# ===========================================================================

_MARKER_AUF = "# --- SCHENKUNG-UI: ANFANG"
_MARKER_ZU  = "# --- SCHENKUNG-UI: ENDE ---"


def _ui_code() -> str:
    """Holt den UI-Block direkt aus app.py, zwischen den Markern."""
    raw   = (HIER / "app.py").read_text(encoding="utf-8")
    start = raw.index(_MARKER_AUF)
    start = raw.index("\n", start) + 1          # Markerzeile ueberspringen
    ende  = raw.index(_MARKER_ZU)
    return raw[start:ende].rstrip()


class _Ctx:
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


class FakeStreamlit:
    """Nimmt alle Aufrufe entgegen und liefert plausible Rückgabewerte."""

    def __init__(self, session_state, antworten=None):
        self.session_state = session_state
        self.antworten = antworten or {}
        self.markdown_texte = []
        self.fehler = []
        self.metriken = []

    # Layout
    def columns(self, spec, **kw):
        n = spec if isinstance(spec, int) else len(spec)
        return [_Ctx() for _ in range(n)]

    def expander(self, *a, **kw):
        return _Ctx()

    def divider(self):
        pass

    # Ausgabe
    def subheader(self, *a, **kw):
        pass

    def markdown(self, text, **kw):
        self.markdown_texte.append(text)

    def caption(self, text, **kw):
        self.markdown_texte.append(text)

    def error(self, text, **kw):
        self.fehler.append(text)

    def metric(self, label, value, **kw):
        self.metriken.append((label, value))

    # Eingaben
    def number_input(self, label, **kw):
        return self.antworten.get(label, kw.get("value", 0))

    def radio(self, label, options, **kw):
        if label in self.antworten:
            return self.antworten[label]
        return options[kw.get("index", 0)]

    def selectbox(self, label, options, **kw):
        if label in self.antworten:
            return self.antworten[label]
        return options[kw.get("index", 0)]

    def checkbox(self, label, **kw):
        return self.antworten.get(label, kw.get("value", False))


def _session_state(**ueberschreiben):
    basis = {
        "sk_alter":             70,
        "sk_geschlecht":        "maennlich",
        "sk_beschenkter":       "kind",
        "sk_quote_pct":         3.00,
        "sk_quote_uebernehmen": False,
        "sk_verbraucht":        0.0,
        "sk_stichtagsjahr":     int(pd.Timestamp.today().year),
    }
    basis.update(ueberschreiben)
    return basis


class _SimCfg:
    initial_wealth = 1_000_000.0


def _lauf(antworten=None, session=None, mit_depot=False, depot_rendite=0.0197):
    """Führt den UI-Block aus und gibt das Fake-Streamlit zurück."""
    st = FakeStreamlit(_session_state(**(session or {})), antworten)

    umgebung = {
        "st":            st,
        "pd":            pd,
        "_euro_str":     lambda x: f"{x:,.0f} €".replace(",", "."),
        "COMPANY_BLUE":  COMPANY_BLUE,
        "BAND_80_COLOR": BAND_80_COLOR,
        "r":             {"sim_cfg": _SimCfg()},
        "nb_result":     {"rendite_gewichtet": 0.0165},
        "BESCHENKTE":                      BESCHENKTE,
        "JAHRESWERT_HOECHSTQUOTE":         JAHRESWERT_HOECHSTQUOTE,
        "compute_schenkung_mit_niessbrauch": compute_schenkung_mit_niessbrauch,
    }
    if mit_depot:
        umgebung["nb_depot"] = {"rendite_gewichtet": depot_rendite}

    # Der Block liegt auf 12 Leerzeichen Einrückung
    gewickelt = "if True:\n  if True:\n    if True:\n" + _ui_code() + "\n"
    exec(compile(gewickelt, "schenkung_ui", "exec"), umgebung)
    return st, umgebung


# ---------------------------------------------------------------------------

def test_block_laeuft_ohne_depot():
    st, env = _lauf()
    assert st.fehler == []
    assert any("Möglicher Schenkungsbetrag" in t for t in st.markdown_texte)


def test_block_laeuft_mit_depot():
    st, env = _lauf(mit_depot=True,
                    antworten={"Laufende Rendite aus der Berechnung oben übernehmen": True})
    assert st.fehler == []
    assert any("Depotdatei" in t for t in st.markdown_texte)
    assert env["sk_res"]["jahreswert_quote"] == pytest.approx(0.0197)


def test_uebernahme_ohne_depot_nutzt_renditeannahmen():
    st, env = _lauf(antworten={"Laufende Rendite aus der Berechnung oben übernehmen": True})
    assert any("Renditeannahmen oben" in t for t in st.markdown_texte)
    assert env["sk_res"]["jahreswert_quote"] == pytest.approx(0.0165)


def test_referenzfall_durch_die_ui():
    """80, männlich, Kind, 3,06 % muss auch durch den UI-Block 499.485 € ergeben."""
    st, env = _lauf(
        antworten={
            "Alter am Stichtag (Jahre)": 80,
            "Geschlecht": "männlich",
            "Wer soll beschenkt werden?": BESCHENKTE["kind"]["label"],
            "Durchschnittlich zu erwartender Jahreswert (% p.a.)": 3.06,
            "Jahr des Bewertungsstichtags": 2026,
        },
    )
    res = env["sk_res"]
    assert res["schenkungsbetrag"] == pytest.approx(499_485.0, abs=1.0)
    assert res["steuervorteil"] == pytest.approx(10_934.0, abs=1.0)
    assert st.fehler == []
    assert any("499.485 €" in t for t in st.markdown_texte)
    assert any("10.934 €" in t for t in st.markdown_texte)


def test_nicht_belastbarer_fall_zeigt_fehler_statt_zahl():
    st, env = _lauf(
        antworten={
            "Alter am Stichtag (Jahre)": 0,
            "Geschlecht": "weiblich",
            "Durchschnittlich zu erwartender Jahreswert (% p.a.)": 5.37,
        },
    )
    assert st.fehler, "Es muss eine Fehlermeldung erscheinen"
    assert not any("Möglicher Schenkungsbetrag" in t for t in st.markdown_texte)


def test_hoher_hebel_erzeugt_hinweis():
    st, env = _lauf(
        antworten={
            "Alter am Stichtag (Jahre)": 35,
            "Geschlecht": "weiblich",
            "Durchschnittlich zu erwartender Jahreswert (% p.a.)": 5.37,
        },
    )
    assert env["sk_res"]["hoher_hebel"] is True
    assert any("Freibetrags" in t for t in st.markdown_texte)


def test_verbrauchter_freibetrag_kommt_an():
    st, env = _lauf(
        antworten={
            "Innerhalb der letzten 10 Jahre bereits genutzter Freibetrag (€)": 150_000.0,
        },
    )
    assert env["sk_res"]["freibetrag"] == pytest.approx(250_000.0)


def test_kuenftiges_stichtagsjahr_warnt():
    st, env = _lauf(antworten={"Jahr des Bewertungsstichtags": 2027})
    assert env["sk_res"]["tabelle_veraltet"] is True
    assert any("noch nicht vor" in t for t in st.markdown_texte)


def test_alle_beschenkten_laufen_durch():
    for key, stamm in BESCHENKTE.items():
        st, env = _lauf(antworten={"Wer soll beschenkt werden?": stamm["label"]})
        assert st.fehler == [], f"Fehler bei {key}"
        assert env["sk_res"]["beschenkter"] == key


def test_rechenweg_enthaelt_keine_platzhalter():
    st, env = _lauf()
    tabelle = [t for t in st.markdown_texte if "| Schritt |" in t]
    assert tabelle, "Rechenweg-Tabelle fehlt"
    assert "nan" not in tabelle[0].lower()
    assert "{" not in tabelle[0]

# ===========================================================================
# TEIL 4 - STORY-CHARTS IN TAB 1
#
# Der UI-Block wird direkt aus app.py gelesen, zwischen den Markern
# "STORY-CHARTS: ANFANG" und "STORY-CHARTS: ENDE", und gegen ein
# nachgebautes Streamlit ausgefuehrt.
# ===========================================================================

import matplotlib
matplotlib.use("Agg")

_SC_AUF = "# --- STORY-CHARTS: ANFANG"
_SC_ZU  = "# --- STORY-CHARTS: ENDE ---"


def _story_code() -> str:
    raw   = (HIER / "app.py").read_text(encoding="utf-8")
    start = raw.index(_SC_AUF)
    start = raw.index("\n", start) + 1
    ende  = raw.index(_SC_ZU)
    return raw[start:ende].rstrip()


class _FakeStreamlitTab1(FakeStreamlit):
    """Ergaenzt die Aufrufe, die der Tab-1-Block zusaetzlich nutzt."""

    def __init__(self, *a, **kw):
        super().__init__(*a, **kw)
        self.figuren = []
        self.warnungen = []

    def subheader(self, text, **kw):
        self.markdown_texte.append(text)

    def pyplot(self, fig, **kw):
        self.figuren.append(fig)

    def warning(self, text, **kw):
        self.warnungen.append(text)


@pytest.fixture(scope="module")
def ergebnis():
    """Rechnet den Standardfall einmal durch, wie es der Button im Tool tut."""
    panel = app.load_market_data(app.DataConfig(excel_path=HIER / "Daten Verrentung_EUR.xlsx"))
    w  = {"msci_world": 0.60, "rexp": 0.35, "Gold": 0.05}
    pc = app.PortfolioConfig("net", w, annual_fee=0.0184, use_fees=True, use_inflation=True)
    rets = app.prepare_portfolio_returns(panel, pc)
    sim  = app.SimulationConfig(0.0375, 1_000_000.0, 12, 30)
    tax  = 0.25

    m  = app.build_wealth_matrix(rets, sim, tax_rate=tax)
    tw = app.compute_terminal_wealth_distribution(rets, sim, tax_rate=tax)
    t  = m.iloc[-1]
    med_start = (t - t.median()).abs().idxmin()
    idx  = rets.index.get_indexer([med_start])[0]
    path = app.simulate_constant_withdrawal(rets.iloc[idx:idx + 360], sim, tax_rate=tax)

    return {
        "rets": rets, "sim_cfg": sim, "tax_rate": tax, "matrix": m,
        "term_wealth": tw, "median_start": med_start, "path_median": path,
        "port_cfg_net": pc, "tax_str": "mit Steuer 25,00 %",
        "n_cohorts": m.attrs["n_cohorts"],
        "erfolg_aktuell": float((m > 0).all(axis=0).mean()),
        "withdrawal_eur": 37_500.0,
        "entnahmestufen": app.compute_entnahmestufen(rets, sim, tax),
        "ertragsquellen": app.compute_ertragsquellen(path, sim),
    }


# --- Zerlegung der Ertragsquellen ------------------------------------------

def test_ertragsquellen_gehen_exakt_auf(ergebnis):
    q = ergebnis["ertragsquellen"]
    assert q["start"] + q["ertraege"] - q["steuern"] - q["entnahmen"] == pytest.approx(
        q["rest"], abs=0.01)


def test_ertragsquellen_aufteilung(ergebnis):
    q = ergebnis["ertragsquellen"]
    assert q["aus_ertrag"] + q["aus_substanz"] == pytest.approx(q["entnahmen"], abs=0.01)
    assert 0.0 <= q["ertragsanteil"] <= 1.0


def test_entnahmen_entsprechen_dem_satz(ergebnis):
    """30 Jahre x 37.500 EUR = 1.125.000 EUR, real konstant."""
    assert ergebnis["ertragsquellen"]["entnahmen"] == pytest.approx(1_125_000.0, abs=1.0)


# --- Entnahmestufen ---------------------------------------------------------

def test_entnahmestufen_enthalten_den_gewaehlten_satz(ergebnis):
    stufen = ergebnis["entnahmestufen"]
    gewaehlt = [s for s in stufen if s["ist_gewaehlt"]]
    assert len(gewaehlt) == 1
    assert gewaehlt[0]["rate"] == pytest.approx(0.0375)


def test_hoehere_entnahme_senkt_das_restvermoegen(ergebnis):
    stufen = sorted(ergebnis["entnahmestufen"], key=lambda s: s["rate"])
    mediane = [s["median"] for s in stufen]
    assert all(mediane[i] > mediane[i + 1] for i in range(len(mediane) - 1))


def test_entnahmestufen_reproduzieren_die_praesentation(ergebnis):
    """Werte aus dem Kundendeck vom 27.11.2026, Folie 8."""
    nach_rate = {round(s["rate"], 4): s for s in ergebnis["entnahmestufen"]}
    assert nach_rate[0.0375]["median"] == pytest.approx(807_511, abs=1)
    assert nach_rate[0.0375]["min"]    == pytest.approx(216_606, abs=1)
    assert nach_rate[0.0375]["max"]    == pytest.approx(2_313_381, abs=1)
    assert nach_rate[0.0350]["median"] == pytest.approx(949_108, abs=1)
    assert nach_rate[0.0400]["min"]    == pytest.approx(1_912,   abs=1)


def test_eigene_raten_werden_uebernommen(ergebnis):
    stufen = app.compute_entnahmestufen(
        ergebnis["rets"], ergebnis["sim_cfg"], ergebnis["tax_rate"], raten=[0.03, 0.05])
    assert [round(s["rate"], 4) for s in stufen] == [0.03, 0.05]


# --- Zahlenformate ----------------------------------------------------------

@pytest.mark.parametrize(
    "wert, erwartet",
    [
        (1_000_000.0, "1,0 Mio. €"),
        (2_313_381.0, "2,3 Mio. €"),
        (807_511.0,   "808 Tsd. €"),
        (500.0,       "500 €"),
    ],
)
def test_euro_kompakt(wert, erwartet):
    """Der Punkt in 'Mio.' darf nicht zum Komma werden."""
    assert app._euro_kompakt(wert) == erwartet


def test_prozent_deutsch():
    assert app._prozent(3.75) == "3,75 %"
    assert app._prozent(100.0, 0) == "100 %"


# --- Charts rendern ---------------------------------------------------------

def test_charts_rendern(ergebnis):
    import matplotlib.pyplot as plt
    f1 = app.plot_bandbreite_restvermoegen(ergebnis["term_wealth"], ergebnis["sim_cfg"], "t")
    f2 = app.plot_entnahmestufen(ergebnis["entnahmestufen"], ergebnis["sim_cfg"], "t")
    f3 = app.plot_ertragsquellen(ergebnis["ertragsquellen"], ergebnis["sim_cfg"], "t")
    for f in (f1, f2, f3):
        assert f.get_axes(), "Figur ohne Achsen"
        plt.close(f)


# --- Smoke-Test des UI-Blocks -----------------------------------------------

def _lauf_tab1(ergebnis, **ueberschreiben):
    st = _FakeStreamlitTab1({}, {})
    r = dict(ergebnis)
    r.update(ueberschreiben)
    umgebung = {
        "st": st, "pd": pd, "plt": __import__("matplotlib.pyplot", fromlist=["x"]),
        "r": r,
        "_euro_str":    lambda x: f"{x:,.0f} €".replace(",", "."),
        "_fmt_date_ym": lambda d: d.strftime("%Y-%m"),
        "format_chart_title": app.format_chart_title,
        "ACCENT_GOLD": app.ACCENT_GOLD,
        "plot_bandbreite_restvermoegen": app.plot_bandbreite_restvermoegen,
        "plot_entnahmestufen":           app.plot_entnahmestufen,
        "plot_ertragsquellen":           app.plot_ertragsquellen,
    }
    gewickelt = "if True:\n  if True:\n    if True:\n" + _story_code() + "\n"
    exec(compile(gewickelt, "tab1_story", "exec"), umgebung)
    return st


def test_tab1_block_laeuft(ergebnis):
    st = _lauf_tab1(ergebnis)
    assert len(st.figuren) == 3, "Es muessen drei Grafiken gezeichnet werden"
    assert st.warnungen == []
    text = " ".join(st.markdown_texte)
    for stichwort in ("FRISST DAS DIE SUBSTANZ AUF?", "WIE VIEL DARF ES SEIN?",
                      "WIE KANN DAS SEIN?"):
        assert stichwort in text


def test_tab1_ohne_stufen_zeichnet_nur_eine_grafik(ergebnis):
    st = _lauf_tab1(ergebnis, entnahmestufen=None, ertragsquellen=None)
    assert len(st.figuren) == 1


def test_tab1_warnt_bei_knappem_verlauf(ergebnis):
    """Ein ungünstigster Verlauf nahe null muss ausdrücklich auffallen."""
    tw = ergebnis["term_wealth"].copy()
    tw.iloc[0] = 1_912.0
    tw.attrs["n_cohorts"] = ergebnis["n_cohorts"]
    st = _lauf_tab1(ergebnis, term_wealth=tw)
    assert st.warnungen, "Hinweis auf den fehlenden Puffer fehlt"


def test_tab1_texte_ohne_platzhalter(ergebnis):
    st = _lauf_tab1(ergebnis)
    zusammen = " ".join(st.markdown_texte)
    assert "{" not in zusammen
    assert "nan" not in zusammen.lower()
