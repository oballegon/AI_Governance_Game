# Boardroom: License to Operate — Sample Card Pack

A sample subset of the card game **Boardroom: License to Operate**, a serious game for teaching AI governance. This folder contains everything needed to view, edit, and regenerate the cards.

## What's in this folder

| File | Description |
|------|-------------|
| `Sample_Cards.xlsx` | Editable card data — all text, scores, and tags live here |
| `generate_cards.py` | Python script that reads the Excel and produces print-ready PDFs |
| `generate_showcase.py` | Python script that produces a single-page PDF with one card of each type (for paper figures) |
| `Cards_*.pdf` | Pre-generated card PDFs (one per deck + a combined `Cards_ALL.pdf`) |
| `Showcase_Cards.pdf` | Single A4 page showing one representative card from each deck |

## Card decks included

This sample contains a representative subset of the full game:

- **Initiative Deck** (10 cards) — AI use-cases across HR, Retail, Healthcare, and Public Sector
- **Model Deck** (3 cards) — Recommender, LLM Generative, Agentic AI
- **Data / Vendor Deck** (3 cards) — Foundation LLM API, Consent-based First-party Dataset, Vector Database
- **Mitigation Deck** (3 cards) — Bias Audit, Human-in-the-loop, Guardrails Framework
- **Event Deck** (4 cards) — Generic events (Regulatory Update, Security Incident, EU AI Act, Model Hallucination)
- **Role Cards** (5 cards) — All five player roles with secret scoring goals

## How to edit the cards

Open `Sample_Cards.xlsx` in Excel or any compatible spreadsheet editor. Each deck has its own sheet:

- **Initiative / Model / Data / Mitigation Decks** — One row per card. Columns include the card name, description, tech tag, governance tag, and score modifiers (Value, Risk, Trust, Budget). Mitigations also have a Delay column.
- **Stakeholder & Event Deck** — Each event takes 3–4 rows: the first row has the card number, name, category, and description; the following rows define the three player options (A, B, C) with their outcome labels and score modifiers.
- **Role Cards** — One row per role with the role name, secret goal title, score formula, and a goal description.

Data starts at row 6 in every sheet (rows 1–5 are headers). The card number is in column A (or B for roles).

You can add new cards by appending rows, remove cards by deleting rows, or modify any text and scores. The generator reads whatever is in the file.

## How to regenerate the PDFs

### Prerequisites

Python 3.8+ with the following packages:

```bash
pip install openpyxl reportlab pypdf
```

The script uses the **Lato** font family. On Ubuntu/Debian:

```bash
sudo apt install fonts-lato
```

On other systems, install the Lato font and update the `FONT_DIR` variable at the top of `generate_cards.py` to point to where the `.ttf` files are located.

### Generate all card decks

```bash
python3 generate_cards.py
```

This auto-detects the Excel file in the current directory and outputs PDFs to `output_cards/`. You can also specify paths explicitly:

```bash
python3 generate_cards.py Sample_Cards.xlsx my_output/
```

### Generate the showcase figure

```bash
python3 generate_showcase.py
```

This produces `Showcase_Cards.pdf` — a single A4 page with one card of each type, suitable for embedding as a figure in a paper. To change which cards appear in the showcase, edit the `SHOWCASE` dictionary at the top of `generate_showcase.py`.

## Card anatomy

Each card (except Events and Roles) has the following layout:

- **Title** — card name in bold uppercase
- **Description** — italic text explaining the card
- **Tags** — one tech tag + one governance tag (e.g., "LLM • Fairness")
- **Score grid** — four quadrants showing Value, Risk, Trust, and Budget modifiers

**Event cards** replace the score grid with three decision options (A, B, C), each showing its outcome label and resulting score modifiers.

**Role cards** have a public front (role name only) and a secret back (personal scoring goal and formula).

## Printing

The PDFs are laid out as 4×2 grids on A4 landscape (8 cards per sheet, ~69×98 mm each). Each deck PDF includes front pages followed by matching back pages, designed for duplex printing — print double-sided on short edge, then cut along the grid lines.

## License

Part of the **Boardroom: License to Operate** serious game.
