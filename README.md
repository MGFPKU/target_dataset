# 📄 Climate Target Candidate Extractor

A rule-based Python script to extract candidate sentences containing climate targets from Chinese and English policy documents (HTML and PDF).

The tool is designed for high-recall screening: it identifies sentences that are likely to contain quantitative or time-bound targets, which can then be reviewed manually or used for downstream processing.

---

## 🔍 Overview

This script processes collections of policy documents and:

- extracts raw text from HTML and PDF files
- optionally applies OCR for scanned PDFs
- splits text into sentences (language-specific rules)
- applies regex-based filters to identify candidate target sentences
- exports results to CSV or Excel

The output is a structured table of candidate sentences for further analysis.

---

## ⚠️ Important note

This is a heuristic, rule-based extraction tool, not a full target identification system.

- ✔️ Designed for broad coverage (recall)
- ❗ May include false positives
- ❗ May miss some valid targets

👉 Output should be reviewed manually or refined further.

---

## 📂 Supported inputs

**Languages:**

- Chinese (--lang cn)
- English (--lang en)

**Formats:**

- HTML (.htm, .html)
- PDF (.pdf)

---

## ⚙️ Installation

1. Clone the repository

    git clone https://github.com/MGFPKU/target_dataset.git  
    cd target_dataset

2. Install dependencies

    pip install -r requirements.txt

3. Optional: OCR setup (for scanned PDFs)

If using --ocr, install:

    pip install pytesseract pdf2image

Additionally:

- Install Tesseract OCR
- Install Poppler (required by pdf2image)

---

## 🚀 Usage

### Basic structure

    python scripts/extract_target_candidates.py \
      --input <input_folder> \
      --output <output_file> \
      --source <pdf|html> \
      --lang <cn|en>

### Examples

**Chinese HTML**

    python scripts/extract_target_candidates.py \
      --lang cn --source html \
      --input ./data/html_cn \
      --output ./outputs/cn_html.xlsx

**Chinese PDF with OCR**

    python scripts/extract_target_candidates.py \
      --lang cn --source pdf --ocr \
      --tesseract-lang chi_sim \
      --input ./data/pdf_cn \
      --output ./outputs/cn_pdf.xlsx

**English PDF**

    python scripts/extract_target_candidates.py \
      --lang en --source pdf \
      --input ./data/pdf_en \
      --output ./outputs/en_pdf.csv

---

## 📊 Output format

The script produces a table with the following columns:

| Column | Description |
|--------|-------------|
| Document | Source file name |
| Sentence | Extracted candidate sentence |
| Language | Language of the document (cn or en) |
| Source_Type | Input type (html or pdf) |
| Extraction_Method | html_text, pdf_text, or ocr |

---

## 📦 Dataset & maintenance

The repository also contains the curated climate-target dataset:

- `China_Climate_Target_Tracker_cn.xlsx` — Chinese target records (data sheets + 来源 sheet + 说明 sheet)
- `China_Climate_Target_Tracker_en.xlsx` — English version, row-aligned with the Chinese sheets

### Update cycle

The dataset is updated on a roughly two-week cycle. New national policy
documents are detected in the CCNT action database (ccnt.igdp.cn), their
full texts are downloaded from government websites, candidate target
sentences are extracted, and each candidate is screened against the
inclusion and exclusion criteria in the Methodology section and manually
reviewed before acceptance. Accepted updates are committed to
`China_Climate_Target_Tracker_cn.xlsx` / `China_Climate_Target_Tracker_en.xlsx` and
uploaded to the latest GitHub Release, where the companion website picks
them up.

Rejected candidates are recorded with their rationale in
`ccnt_rejections.jsonl`, so screening decisions can be re-evaluated if the
inclusion criteria change.

Data revisions are applied via `scripts/revisions.py`, which keeps every step of the
revision process as a subcommand. Fix subcommands run as a dry-run check by
default; add `--apply` to write (a `.bak` backup is made first).

    python scripts/revisions.py compare                # CN/EN consistency check (read-only)
    python scripts/revisions.py data --apply           # fix data diffs found by compare
    python scripts/revisions.py category-a --apply     # A-list category fixes + EN Energy|Power row order
    python scripts/revisions.py category-b --apply     # B-list category fixes (user-judged)
    python scripts/revisions.py direction --apply      # direction-column wording fixes
    python scripts/revisions.py direction2 --apply     # contradictory direction+value combinations
    python scripts/revisions.py direction3 --apply     # direction/value wording vs 政策原文
    python scripts/revisions.py direction3b --apply    # direction/value wording vs 政策原文 (round 3b)
    python scripts/revisions.py rename-categories      # drop the 目标/target suffix (writes immediately)
    python scripts/revisions.py restructure-taxonomy --apply  # 18 -> 16 category taxonomy per Revision Rationale
    python scripts/revisions.py clear-changelog --apply       # remove changelog rows from 说明/README, leaving one blank row
    python scripts/revisions.py unify-percent          # EN "X percent" -> "X%" (writes immediately)
    python scripts/revisions.py add-ip2604             # add the IP2604 target (writes immediately)
    python scripts/revisions.py wording-fix --apply    # wording vs 政策原文 (CN first, EN mirrors CN)
    python scripts/revisions.py fix-period --apply     # 来源 sheet: letter codes -> period values
    python scripts/revisions.py wording2 --apply       # AP1802 metric + 约/左右 hedge alignment + O1802 baseline
    python scripts/revisions.py fix-double-space --apply  # EN: collapse double-space typos in metric/mag/sentence

Run `python scripts/revisions.py` without arguments for the full subcommand help.
When github.com is unreachable, `scripts/push_via_api.py` pushes commits through the
GitHub API instead of `git push`.

---

## 🧠 Methodology

Candidate sentences are identified using:

### Sentence segmentation

- Chinese: punctuation-based splitting (。！？；)
- English: punctuation-based splitting (. ! ?)

### Target detection rules

- Regex patterns capturing:
  - years (e.g. “by 2030”, “到2025年”)
  - comparative baselines (e.g. “compared to 2005”)
  - percentage changes (e.g. “reduce by 40%”)

### Filtering criteria

- minimum sentence length
- presence of numerical values
- exclusion of structural elements (tables, appendices, dates)

This approach prioritises coverage over precision.

For the curated dataset, extracted candidates are screened against the
inclusion and exclusion criteria below and manually reviewed before acceptance.

### Target inclusion and exclusion criteria

The China Climate Target Tracker adopts a broad definition of climate and climate-relevant targets. It includes quantified policy commitments that directly address greenhouse gas (GHG) emissions or removals, support identifiable decarbonisation pathways, pursue complementary environmental objectives, or materially influence GHG emissions trajectories.

#### Climate relevance

A target is considered climate-relevant if it meets at least one of the following criteria:

- **Direct climate mitigation:** The target directly addresses GHG emissions, emissions intensity or the preservation and enhancement of carbon sinks.
- **Enabling decarbonisation:** The target supports technological, infrastructural, economic, institutional or behavioural changes relevant to decarbonisation. This includes, among others, energy efficiency, electrification, non-fossil energy deployment and integration, industrial transformation, green transportation, green technology development and climate finance.
- **Complementary environmental objectives:** The target addresses environmental or resource-management objectives with identifiable linkages to climate mitigation. Relevant areas include pollution control, resource efficiency, waste management, recycling, the circular economy and the protection and restoration of ecosystems.
- **Structural influence on emissions pathways:** The target materially influences energy supply and demand, production structures, infrastructure development or other structural drivers of GHG emissions. Such targets are included irrespective of whether their anticipated effect on emissions is positive, negative or uncertain. This includes, for instance, targets relating to fossil-fuel production, consumption and capacity development.

Climate mitigation does not need to be the primary stated objective of a target, nor does the source document need to explicitly quantify its expected contribution to emissions reductions. However, an identifiable linkage to climate mitigation or to relevant structural drivers of emissions must exist.

Climate relevance is assessed at the level of individual targets, taking into account the context in which they are formulated. Inclusion of a policy document in the underlying strategy database does not automatically qualify all targets contained within that document for inclusion.

General economic, industrial, social, technological or environmental development targets without a sufficiently identifiable climate linkage are excluded, as are targets exclusively addressing climate adaptation.

### Illustrative target screening examples

These examples assume that all other eligibility requirements are satisfied. They draw on the September 2026 China Climate Target Tracker and hypothetical cases.

Include clearly eligible targets; exclude only clearly ineligible targets; and flag for human review uncertain or context-dependent cases, retaining them in the output rather than automatically excluding them.

#### Core and enabling targets

| Illustrative target | Decision | Rationale |
|---|---|---|
| Reduce CO₂ emissions per unit of GDP by 17% | Include | Direct mitigation. |
| Install 300,000 high-power charging facilities | Include | Enables transport electrification. |
| Increase the share of railway freight in total freight turnover to 25% | Include | Supports modal shift. |
| Increase energy-related R&D funding by more than 7% annually | Include | Supports energy-system transformation. |
| Increase national R&D expenditure to 3% of GDP | Exclude | No specific climate linkage. |
| Increase the share of the digital economy in GDP | Exclude | No identifiable decarbonisation objective. |

#### Targets influencing emissions pathways

| Illustrative target | Decision | Rationale |
|---|---|---|
| Increase annual coal production capacity to 4.1 billion tonnes | Include | Material influence on fossil-energy supply. |
| Maintain annual crude oil production at 200 million tonnes | Include | Material influence on the energy system. |
| Reduce crude steel production capacity by 100 to 150 million tonnes | Include | Influences carbon-intensive industrial capacity. |
| Increase total manufacturing value added by 10% | Exclude | Too general to establish climate relevance. |
| Increase the production capacity of an unrelated manufacturing sub-sector | Exclude | No identifiable material emissions linkage. |

#### Complementary environmental targets

| Illustrative target | Decision | Rationale |
|---|---|---|
| Increase annual recycled aluminium production to 11.5 million tonnes | Include | Substitution of energy-intensive primary materials. |
| Reduce water consumption per tonne of steel | Include | Resource efficiency in a carbon-intensive industry. |
| Increase livestock manure utilisation as fertiliser or biofuel to 80% | Include | Waste recovery and potential methane mitigation. |
| Restore 20,000 hectares of coastal wetlands | Include | Preservation and enhancement of natural carbon sinks. |
| Reduce particulate matter emissions from cement production by 50% | Include | Complementary pollution control in an emissions-intensive activity. |
| Increase the number of protected animal species | Flag for review | Depends on the connection to ecosystem protection and carbon sinks. |
| Achieve good groundwater quality at over 78% of monitoring points | Flag for review | Broader environmental objective; the mitigation linkage depends on context. |
| Achieve a safe utilisation rate of contaminated farmland above 95% | Flag for review | Requires review of the linkage to land management and mitigation. |
| Increase the number of national garden cities to 360 | Flag for review | Relevance depends on the underlying criteria for designation. |
| Increase flood protection coverage | Exclude | Pure adaptation objective, unless a mitigation linkage can be established. |
| Reduce noise pollution in residential areas | Exclude | No apparent mitigation linkage. |

These examples address climate relevance only. Where the source context changes the interpretation of a target, the screening decision should reflect that context. Uncertainty about whether the climate linkage is sufficient warrants human review, not automatic exclusion.

---

## ⚠️ Limitations

- HTML extraction captures all visible text, including navigation elements
- PDF extraction quality depends on document structure
- OCR results depend on scan quality and language model
- Regex patterns are not exhaustive and may require adaptation for other corpora
- No semantic validation of targets is performed

---

## 🧩 Potential extensions

- Named entity recognition (NER) for metrics and sectors
- Structured parsing (baseline year, target year, magnitude)
- Improved HTML content filtering
- Integration with NLP pipelines

---

## 📌 Version history

### version 2.0 (2026-12-23)

Methodology formalised:

- Explicit climate-relevance criteria and decision rules (include / exclude / flag for review) added to the Methodology section, together with 22 illustrative screening examples.
- Rejected candidates are now logged with their rationale in `ccnt_rejections.jsonl`, so screening decisions can be re-evaluated if the criteria change.
- Two realised-outcome entries were removed after review (retrospective statistics rather than target commitments): the 95% share of new green buildings reached by 2023 (HL2404) and the 17.84% per-capita water-consumption decrease by 2015 (FYP1618). Their removal is recorded in `ccnt_rejections.jsonl` under the `realized_outcome` reason code.

### version 1.0 (up to 2026-12-22)

Dataset as originally compiled and maintained, based on a broad definition of climate targets. Screening judgements were applied in practice but the inclusion/exclusion criteria were not formally documented.

---

## 📜 License

MIT License

---

## 👤 Author

Florian Wengel
