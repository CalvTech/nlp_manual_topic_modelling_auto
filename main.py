#!/usr/bin/env python3
"""
Handmatige topic-modellering via kernwoordmatching (hoofdletterongevoelig en geschikt voor meerwoordige kernwoorden).

📌 Wat doet dit script?
Dit script leest twee Excel-bestanden:
1) `texts.xlsx` — bevat een kolom met tekst (één record per rij)
2) `topics.xlsx` — bevat per rij een topicnaam en bijbehorende kernwoorden (in één cel)

Voor elke tekst controleert het script of één of meer kernwoorden voorkomen. Als dat zo is,
worden de bijbehorende topic(s) toegekend. Het resultaat wordt weggeschreven naar `output.xlsx`.

📁 Bestandsindeling (voorbeeld)
- texts.xlsx
    | id | text                                                                  |
    |----|-----------------------------------------------------------------------|
    | 1  | Kunstmatige intelligentie verandert de manier waarop we werken.      |
    | 2  | De economie groeit door nieuwe investeringen in technologie.         |
    | 3  | Sport en gezondheid worden steeds belangrijker in de samenleving.    |

- topics.xlsx
    | topic        | keywords                                              |
    |--------------|-------------------------------------------------------|
    | technologie  | ai, kunstmatige intelligentie, machine learning       |
    | economie     | economie, investering, markt                          |
    | gezondheid   | gezondheid, medisch, ziekenhuis                       |

📤 Uitvoer (output.xlsx)
    | id | text                                                                  | topics_matched           |
    |----|-----------------------------------------------------------------------|--------------------------|
    | 1  | Kunstmatige intelligentie verandert de manier waarop we werken.      | technologie              |
    | 2  | De economie groeit door nieuwe investeringen in technologie.         | economie, technologie    |
    | 3  | Sport en gezondheid worden steeds belangrijker in de samenleving.    | gezondheid               |

🔧 CONFIG — eenvoudig aanpasbaar
Onderstaande CONFIG-sectie maakt het voor iedereen duidelijk waar bestandsnamen/kolomnamen zijn aan te passen.
Je hoeft dus geen command-line parameters te gebruiken.

💡 Belangrijke eigenschappen
- Case-insensitive (alles wordt automatisch naar lowercase gezet)
- Ondersteunt meerwoordige kernwoorden (zoals "kunstmatige intelligentie")
- Respecteert woordgrenzen ("ai" matcht niet in "maison")
- Meerdere topics per record mogelijk

🧪 Dummy-data genereren
Zet `"maak_dummy_data": True` in de CONFIG om voorbeeldbestanden `texts.xlsx` en `topics.xlsx` te laten aanmaken.
Handig om direct te testen en de opmaak te zien.

Vereisten
- Python 3.8+
- pandas (en openpyxl voor Excel-in/uitvoer)
"""

from __future__ import annotations
import math
import re
import shlex
from typing import Dict, List, Tuple
import os
import pandas as pd

# ============================================================
# CONFIG — Pas hier eenvoudig paden en kolomnamen aan
# ============================================================
CONFIG = {
    # Inputbestand met teksten
    "texts_file": "texts.xlsx",          # ↳ locatie/naam van het tekstbestand (.xlsx)
    "text_column": "text",              # ↳ kolom met tekstvelden

    # Inputbestand met topics en kernwoorden
    "topics_file": "topics.xlsx",        # ↳ locatie/naam van het topics-bestand (.xlsx)
    "topic_column": "topic",             # ↳ kolom met topicnamen
    "keywords_column": "keywords",       # ↳ kolom met kernwoorden (komma's of spaties gescheiden)

    # Outputbestand
    "output_file": "output.xlsx",        # ↳ naam van het resultaatbestand (.xlsx)

    # Optioneel: maak voorbeeldbestanden aan om te testen
    "maak_dummy_data": False,             # ↳ zet op True om dummy texts.xlsx en topics.xlsx te genereren
}
# ============================================================


def _naar_lower_str(x) -> str:
    """Zet waarden veilig om naar een verlaagde (lowercase) string."""
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    return str(x).strip().lower()


def parseer_kernwoorden(celwaarde: object) -> List[str]:
    """Zet de cel met kernwoorden om naar een lijst van kernwoorden (lowercase).

    Ondersteunt:
    - lijsten gescheiden door komma's of puntkomma's: "ai, data science; machine learning"
    - spatiegescheiden met aanhalingstekens voor zinsdelen: 'ai "machine learning" data'
    """
    s = _naar_lower_str(celwaarde)
    if not s:
        return []

    # Bevat het komma's/puntkomma's? Splits daarop
    if ("," in s) or (";" in s):
        delen = re.split(r"[,;]", s)
        return [d.strip() for d in delen if d.strip()]

    # Anders: splits op whitespace, maar behoud aanhalingstekens (multiword)
    try:
        delen = shlex.split(s)
    except ValueError:
        delen = s.split()
    return [d.strip() for d in delen if d.strip()]


def bouw_topic_index(df_topics: pd.DataFrame, topic_kolom: str, kw_kolom: str) -> Tuple[List[str], Dict[str, List[re.Pattern]]]:
    """Bouwt een index: topic → lijst van gecompileerde regex-patronen voor kernwoorden.
    De volgorde van topics wordt behouden zoals in het topics-bestand.
    """
    topics_volgorde: List[str] = []
    topic_naar_patronen: Dict[str, List[re.Pattern]] = {}

    for _, rij in df_topics.iterrows():
        topic = _naar_lower_str(rij.get(topic_kolom, ""))
        if not topic:
            continue
        kernwoorden = parseer_kernwoorden(rij.get(kw_kolom))
        if not kernwoorden:
            continue
        patronen = [re.compile(rf"(?<!\w){re.escape(kw)}(?!\w)", flags=re.IGNORECASE) for kw in kernwoorden]
        if topic not in topic_naar_patronen:
            topics_volgorde.append(topic)
            topic_naar_patronen[topic] = []
        topic_naar_patronen[topic].extend(patronen)

    return topics_volgorde, topic_naar_patronen


def match_topics(tekst: str, topics_volgorde: List[str], topic_naar_patronen: Dict[str, List[re.Pattern]]) -> List[str]:
    """Geeft de lijst met topics terug die in de gegeven tekst worden gevonden."""
    tekst_norm = _naar_lower_str(tekst)
    matches: List[str] = []
    for topic in topics_volgorde:
        patronen = topic_naar_patronen.get(topic, [])
        if any(p.search(tekst_norm) for p in patronen):
            matches.append(topic)
    return matches


def genereer_dummy_bestanden(texts_pad: str, topics_pad: str) -> None:
    """Maakt voorbeeld-excels aan zodat gebruikers direct kunnen testen."""
    if not os.path.exists(texts_pad):
        df_t = pd.DataFrame(
            {
                "id": [1, 2, 3, 4, 5],
                "text": [
                    "Kunstmatige intelligentie verandert de manier waarop we werken.",
                    "De economie groeit door nieuwe investeringen in technologie.",
                    "Sport en gezondheid worden steeds belangrijker in de samenleving.",
                    "Machine learning en AI worden gebruikt in medische toepassingen.",
                    "Politiek debat over klimaatverandering en duurzaamheid.",
                ],
                # Extra kolommen zijn toegestaan en worden genegeerd door het script
                "bron": ["Nieuws", "Nieuws", "Blog", "Onderzoek", "Nieuws"],
            }
        )
        df_t.to_excel(texts_pad, index=False)
        print(f"Dummy aangemaakt: {texts_pad}")

    if not os.path.exists(topics_pad):
        df_tp = pd.DataFrame(
            {
                "topic": ["technologie", "economie", "gezondheid", "sport", "milieu"],
                "keywords": [
                    "ai, kunstmatige intelligentie, machine learning",
                    "economie, investering, markt",
                    "gezondheid, medisch, ziekenhuis",
                    "sport, voetbal, fitness",
                    "klimaat, duurzaamheid, energie",
                ],
                # Extra kolommen zijn toegestaan
                "beschrijving": [
                    "Alles rond digitale/tech ontwikkelingen",
                    "Financiële en macro-economische zaken",
                    "Zorg en welzijn",
                    "Fysieke activiteit en wedstrijden",
                    "Klimaat en duurzame onderwerpen",
                ],
            }
        )
        df_tp.to_excel(topics_pad, index=False)
        print(f"Dummy aangemaakt: {topics_pad}")


def main() -> None:
    # Lees configuratie
    texts_pad = CONFIG["texts_file"]
    topics_pad = CONFIG["topics_file"]
    output_pad = CONFIG["output_file"]

    text_kolom = CONFIG["text_column"]
    topic_kolom = CONFIG["topic_column"]
    kw_kolom = CONFIG["keywords_column"]

    # Optioneel: dummy-bestanden maken
    if CONFIG.get("maak_dummy_data", False):
        genereer_dummy_bestanden(texts_pad, topics_pad)

    # Inlezen
    df_texts = pd.read_excel(texts_pad)
    if text_kolom not in df_texts.columns:
        raise KeyError(
            f"Kolom '{text_kolom}' niet gevonden in {texts_pad}. Beschikbare kolommen: {list(df_texts.columns)}"
        )

    df_topics = pd.read_excel(topics_pad)
    for kolom, naam in [(topic_kolom, "topic_column"), (kw_kolom, "keywords_column")]:
        if kolom not in df_topics.columns:
            raise KeyError(
                f"Kolom '{kolom}' ({naam}) niet gevonden in {topics_pad}. Beschikbare kolommen: {list(df_topics.columns)}"
            )

    # Index opbouwen
    topics_volgorde, topic_naar_patronen = bouw_topic_index(df_topics, topic_kolom, kw_kolom)
    if not topics_volgorde:
        raise ValueError("Geen geldige topics of kernwoorden gevonden in het topics-bestand.")

    # Matchen per record
    gevonden_labels: List[List[str]] = []
    for _, rij in df_texts.iterrows():
        tekstwaarde = rij.get(text_kolom, "")
        labels = match_topics(tekstwaarde, topics_volgorde, topic_naar_patronen)
        gevonden_labels.append(labels)

    # Nieuwe kolom met gevonden topics
    df_texts["topics_matched"] = [", ".join(lbls) if lbls else "" for lbls in gevonden_labels]

    # Exporteren
    df_texts.to_excel(output_pad, index=False)
    print(f"Klaar! {len(df_texts)} regels verwerkt. Uitvoerbestand: {output_pad}")


if __name__ == "__main__":
    main()
