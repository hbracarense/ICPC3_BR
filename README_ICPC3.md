# ICPC-3 Brazil — Data Extraction and Processing Pipeline

This repository documents the full workflow for extracting, cleaning, and structuring the **ICPC-3 (International Classification of Primary Care)** dataset from the official Brazilian online interface [`https://brasil.icpc-3.info`](https://brasil.icpc-3.info/).

It includes two main components:

1. **API Extraction Script** — Crawls the ICPC-3 public web API and exports raw hierarchical data to `icpc3_api.xlsx`.  
2. **Processing and Normalization Pipeline** — Parses, cleans, and reshapes the dataset into a structured tabular format suitable for analysis or integration into other systems.

---

## 1. API Extraction Script

**Purpose:**  
Programmatically access the ICPC-3 hierarchy and retrieve every clickable entry (chapter → component → category → subcategory → item), along with their textual descriptions.

**Data source:**  
The Brazilian ICPC-3 web interface exposes a set of unauthenticated endpoints, such as:

- `browse.php?operation=getRubrics&id={id}`  
- `browse.php?operation=getComments&id={id}`  
- `browse.php?operation=getClasses&id={id}`  

Each ID corresponds to a node in the classification tree. The script recursively queries these endpoints, starting from root chapters (e.g., `id=3`), to collect all nested elements.

**Output structure:**

| chapter | component | item | full_text |
|----------|------------|------|-----------|
| A | AS | AS01 | Full HTML text of the ICPC-3 entry |

All text returned by the API (including `<Reference>`, `<Description>`, `<Inclusion>` etc.) is preserved verbatim at this stage.

**Output file:**  
`icpc3_api.xlsx`

---

## 2. Data Processing and Normalization

**Script:** `icpc3_pipeline.py`

This Python script performs all cleaning and restructuring tasks in sequence, producing a standardized dataset ready for analysis.

### Key steps

#### a. Section extraction

- Identifies and extracts textual blocks preceded by known headers, in both **Portuguese** and **English**:
  - `Descrição / Description`
  - `Inclusão / Inclusion`
  - `Exclusão / Exclusion`
  - `Termos de pesquisa / Keywords`
  - `CID-10 / ICD-10`
  - `Título abreviado / Short title`
  - `Sugestão de codificação / Coding suggestion`
  - `Extensão / Extension`
- If a section is unlabelled, it is treated as **Description**.
- Multiple blocks of the same type are concatenated with commas.

#### b. Tag cleanup

- Converts ICPC-3’s internal XML-like structure to plain text.  
- For each `<Tag>content</Tag>`:
  - If the cell contains **only** that tag → extract **just the content**.
  - If the cell contains **additional text outside the tag** → prefix the extracted content with `: `.
- Self-closing tags and unknown tags are removed.

#### c. Splitting the hierarchical path (`trilha`)

- Splits by the symbol `▾` and by the keyword `preferred` when present inside a segment.  
- Removes label words like “chapter”, “component”, “symptom”, “diagnosis”, etc.  
- Keeps **only the ICPC code** (e.g., `A`, `AS`, `AS01`).
- Creates semantic columns:
  - `capitulo`, `componente`, `categoria`, `subcategoria`, `item`
  - Any deeper levels become `nivel6`, `nivel7`, etc.

#### d. Column normalization and ordering

The final table contains **only** the following columns in this order:

| Column | Description |
|---------|-------------|
| `capitulo` | ICPC-3 chapter code (e.g., `A`, `B`, `D`, …) |
| `componente` | Next level under the chapter |
| `categoria` | Third level in the hierarchy |
| `subcategoria` | Fourth level |
| `item` | Fifth level / leaf code |
| `titulo_abrev` | Short title |
| `descricao` | Description text |
| `inclusao` | Inclusion notes |
| `exclusao` | Exclusion notes |
| `termos_pesquisa` | Search terms / keywords |
| `cid_10` | ICD-10 references |
| `sugestao_codificacao` | Coding suggestions |
| `extensao` | Extensions and remarks |

#### e. Final adjustment to the `capitulo` column

- If the value is `"chapter A1"` → replace it entirely with `"A1"`.  
- Otherwise, remove the word `"chapter"` (case-insensitive) and trim whitespace.

---

## 3. Output Files

| File | Description |
|------|--------------|
| `icpc3_api.xlsx` | Raw data obtained directly from the ICPC-3 API |
| `icpc3_api_segmentado.xlsx` | Intermediate file with text sections separated |
| `icpc3_icpc_trilha_semantica.xlsx` | File with hierarchical levels expanded |
| `icpc3_final_capitulo_ajustado.xlsx` | **Final cleaned dataset**, ready for analysis |

---

## 4. Environment Requirements

```bash
python >= 3.9
pip install pandas openpyxl
```

---

## 5. How to Run

```bash
# 1. Place icpc3_api.xlsx (raw data) in the same folder
# 2. Execute the pipeline
python icpc3_pipeline.py
# 3. Output file will be created:
#    icpc3_final_capitulo_ajustado.xlsx
```

---

## 6. Notes and Limitations

- The ICPC-3 web API is undocumented; scraping logic is based on consistent response patterns observed in the `/browse.php` endpoints.
- Text is preserved **exactly as served by the official interface** (UTF-8).
- Portuguese and English headings are both recognized for robustness.
- No private or authenticated data is accessed.

---

## 7. Credits

Developed for research purposes to facilitate analysis and integration of the **ICPC-3 Brazil** classification into public-health data systems.

Author: **Henrique Bracarense**  
