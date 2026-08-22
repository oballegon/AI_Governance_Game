# Supplementary Materials to *Teaching AI Governance in Management Education*

This GitHub repo contains the supplementary materials to the following article. If you use the materials, please, cite the Original Article and Supplementary Materials as follows: 
> Ballester, O. (2026). Teaching AI governance in management education: A serious game for accountable decision-making under uncertainty. *The International Journal of Management Education*. https://doi.org/10.1016/j.ijme.2026.101514
>
> 
> Ballester, O. (2026). Supplementary materials to "Teaching AI governance in management education". Zenodo. https://doi.org/10.5281/zenodo.19651149

**"Leading in the Age of AI"** is a card-based serious game for teaching AI governance in management education. Student teams take asymmetric C-suite roles and deploy an AI initiative under organisational constraints: they negotiate competing priorities, allocate a fixed budget across mitigations, respond to disruptive events, and produce a **Model Card** that justifies the decision. The game frames AI governance as *accountable decision-making under uncertainty*.

These are the openly released materials that accompany the paper, provided for adoption and adaptation in the classroom. The card deck here is a **representative sample**; the full deck (179 cards, described in the paper and its supplementary materials) is the one used in the classroom implementation.

## The game at a glance

- **Five card types** — Initiative, Model Type, Data/Implementation, Mitigation, and Event — plus **Role cards** for the five C-suite positions: Product Lead, Risk/Legal Officer, Finance Director, Communications/Policy Director, and the Accountable Executive.
- **Five tracked metrics** — Value, Risk, Trust, Budget, and Delay — combine into a composite **Net Score**.
- Teams document their decision in a **Model Card** (a "nutrition label" for an AI deployment, adapted from Mitchell et al., 2019); the Accountable Executive signs it off.
- The session closes with a structured **PEARLS** debrief.

Full rules, scoring formulae, the facilitation script, and the grading rubric are provided in the paper's supplementary materials.

## What's in this repository

| File / folder | Description |
|------|-------------|
| `cards/` | Print-ready **sample** card decks — one PDF per type, plus a combined `Cards_ALL.pdf` |
| `Showcase_Cards.pdf` | One representative card of each type on a single A4 page |
| `Team_Board.pdf` | Printable team scoring sheet used during play |
| `Model_Card_Template.pdf` | Two-page Model Card: an explainer page and the blank form teams complete |
| `Instructor_Guide.pdf` | Facilitator guide: setup, the round-by-round script, and the debrief |
| `Evaluation_Survey.pdf` | The pre/post questionnaire (commitment, self-reflection items, and knowledge quiz) used in the study |
| `Sample_Cards.xlsx` | Editable card data — all text, scores, and tags live here |
| `generate_cards.py` | Reads the card data and writes the print-ready deck PDFs to `cards/` |
| `font/Lato/` | The Lato font, bundled so the generator runs without a font install |
| `LICENSE`, `LICENSE-CODE` | Licences for the materials and the code (see below) |

## Citation

If you use these materials, please cite the paper and the archive:

> Ballester, O. (2026). Teaching AI governance in management education: A serious game for accountable decision-making under uncertainty. *The International Journal of Management Education*.
>
> Ballester, O. (2026). *Supplementary materials to "Teaching AI governance in management education"*. Zenodo. https://doi.org/10.5281/zenodo.19651149

## Licence

This repository is dual-licensed, and bundles a third-party font:

- **Game materials** (card decks and card data, the Team Board, the Model Card template, the instructor guide, the survey, and documentation): **Creative Commons Attribution 4.0 International (CC BY 4.0)** — see [`LICENSE`](LICENSE). You may share and adapt them for any purpose, including commercially, as long as you give appropriate credit.
- **Code** (`generate_cards.py`): **MIT License** — see [`LICENSE-CODE`](LICENSE-CODE).
- **Font**: the Lato typeface (bundled in `font/Lato/`) is © Łukasz Dziedzic, licensed under the **SIL Open Font License 1.1** — see [`font/Lato/OFL.txt`](font/Lato/OFL.txt).

## How to edit the cards

Open `Sample_Cards.xlsx` in Excel or any compatible spreadsheet editor. Each deck has its own sheet:

- **Initiative / Model / Data / Mitigation decks** — one row per card. Columns include the card name, description, technology tag, governance tag, and score modifiers (Value, Risk, Trust, Budget). Mitigations also have a Delay column.
- **Event deck** — each event takes 3–4 rows: the first row has the card number, name, category, and description; the following rows define the three player options (A, B, C) with their outcome labels and score modifiers.
- **Role cards** — one row per role with the role name, secret goal title, score formula, and a goal description.

Data starts at row 6 in every sheet (rows 1–5 are headers). The card number is in column A (or B for roles). You can add cards by appending rows, remove cards by deleting rows, or modify any text and scores. The generator reads whatever is in the file.

## How to regenerate the PDFs

### Prerequisites

Python 3.8+ with the following packages:

```bash
pip install openpyxl reportlab pypdf
```

The Lato font is bundled in `font/Lato/`, so **no font installation is needed** — the script picks it up automatically.

### Generate all card decks

```bash
python3 generate_cards.py
```

This reads `Sample_Cards.xlsx` from the current directory and writes the deck PDFs to `cards/`. You can also pass paths explicitly:

```bash
python3 generate_cards.py Sample_Cards.xlsx my_output/
```

## Card anatomy

Each card (except Events and Roles) has the following layout:

- **Title** — card name in bold uppercase
- **Description** — italic text explaining the card
- **Tags** — one technology tag + one governance tag (e.g., "LLM • Fairness")
- **Score grid** — four quadrants showing Value, Risk, Trust, and Budget modifiers

**Event cards** replace the score grid with three decision options (A, B, C), each showing its outcome label and resulting score modifiers. **Role cards** have a public front (role name only) and a secret back (personal scoring goal and formula).

## Printing

The PDFs are laid out as 4×2 grids on A4 landscape (8 cards per sheet, ~69×98 mm each). Each deck PDF includes front pages followed by matching back pages, designed for duplex printing — print double-sided on the short edge, then cut along the grid lines.
