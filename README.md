# B2B Lead Generation & Enrichment Pipeline

A modular Python pipeline for extracting, consolidating, scoring, and enriching B2B leads from public data sources (Brazil's open CNPJ data from the Receita Federal, and OpenStreetMap).

## Pipeline Stages

1. **Extraction from the open CNPJ database (`leads_cnpj_receita.py`)**
   - Reads Receita Federal `.zip` files (`Estabelecimentos`, `Empresas`, and `Municipios`) in chunks of 500,000 records to keep memory usage under control.
   - Filters active establishments by state (UF), municipality, and CNAE code (primary and/or secondary) and produces an initial CSV with a base score.

2. **Consolidation and lead scoring (`consolida_leads.py`)**
   - Groups establishments by the 8-digit base CNPJ to consolidate companies and avoid duplicate branches.
   - Identifies national chains, distinguishes headquarters from branches, and flags collection points and records that require manual review.
   - Classifies emails (`own`, `shared`, `free`, `administrative`, `no email`), computes a score (0–100) and a priority (`A`, `B`, `C`), and exports a formatted `.xlsx` spreadsheet plus a companies `.csv`.

3. **Web enrichment (`enriquece_leads.py`)**
   - Identifies websites from the email domain or, optionally, via the Google Places API (`--places-key`), with name and city similarity checks.
   - Crawls the home page and institutional/contact pages while respecting `robots.txt`, per-host rate limiting, and concurrent execution (`ThreadPoolExecutor`).
   - Extracts WhatsApp numbers, emails (prioritizing sales/purchasing/management contacts and filtering out administrative or noisy addresses), phone numbers, social networks, brand mentions, and a possible technical manager.
   - Saves incremental progress to a `.jsonl` cache so the run can resume after an interruption.

4. **Alternative collection via OpenStreetMap (`leads_laboratorios.py`)**
   - Queries the Overpass API by state or municipality and crawls the contact pages of the websites it finds to consolidate public contact channels.

## Usage

Install the required dependencies:

```powershell
pip install pandas openpyxl requests beautifulsoup4
```

### Example flow using Receita Federal data

```powershell
python leads_cnpj_receita.py --pasta ./cnpj_zips --uf PR --saida leads_pr_cnpj.csv
python consolida_leads.py --entrada leads_pr_cnpj.csv --saida leads_pr_consolidado.xlsx
python enriquece_leads.py --entrada leads_pr_consolidado_empresas.csv --prioridades A --limite 30
```

### Example using OpenStreetMap

```powershell
python leads_laboratorios.py --area "Curitiba" --nivel city --saida leads_cwb.csv
```

## Best Practices and Privacy

- **Do not push real lead data, CNPJs, phone numbers, emails, or `.jsonl` cache files to GitHub.** Keep only the scripts and, optionally, a small example with fictitious data.
- Respect request limits, the terms of use of external APIs, and privacy guidelines (LGPD) when handling contact data.
