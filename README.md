# Symedical to Simplex Import Converter

Converts a SNOMED CT edition exported in Symedical text-file format into
the Simplex concept-import spreadsheet format. Simplex can be used to create a standard SNOMED CT extension in RF2 format, validated and packaged by the SNOMED International platform. 

## What it does

`convert_symedical_to_simplex.py` reads the three Symedical export files
(the main relationship file, `*_Terms.txt`, and `*_Alias.txt`), filters concepts
by a namespace substring in their SNOMED CT code (default `1000316`, the Israel
namespace), and produces two spreadsheets and two translation-term CSVs:

1. **`<output-name>.xlsx`** — the Simplex import sheet: parent, concept code,
   active flag, preferred term, and synonyms, one concept per block of rows.
2. **`<output-name>_Report.xlsx`** — a decisions report with tabs for Summary,
   Multi-Parent Resolutions, No Parent Found, and Inactive Concepts.
3. **`<output-name>_terms_en.csv`** — English translation terms (`context,target`, concept id + term).
4. **`<output-name>_terms_he.csv`** — Hebrew translation terms (`context,target`, concept id + term).

Translation terms are taken from `*_Alias.txt` where `SourceCode` contains the
namespace and `AliasPurpose` is `Alternate`. The `context` column is the concept
id (`TermSourceCode`). Hebrew terms are detected by Hebrew characters in the term
text; the `Language` column is ignored.

Full details of the extraction rules (preferred term source, synonym rules,
parent resolution) are documented in the docstring at the top of the script.

## Setup

Requires Python 3.8+.

1. Open a terminal in this folder.
2. Create and activate a virtual environment:

   ```bash
   python3 -m venv venv
   source venv/bin/activate          # on Windows: venv\Scripts\activate
   ```

3. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

## Running the script

```bash
python convert_symedical_to_simplex.py \
    --symedical-dir /path/to/folder/with/symedical/export \
    --output-dir /path/to/folder/for/output
```

By default, the script auto-detects the relationship, Terms, and Alias files
inside `--symedical-dir` by filename pattern. If auto-detection fails (e.g.
more than one matching file), point to them explicitly:

```bash
python convert_symedical_to_simplex.py \
    --symedical-dir /path/to/folder \
    --output-dir /path/to/output \
    --relationship-file "IMOH - SNOMED CT Israel Edition.txt" \
    --terms-file "IMOH - SNOMED CT Israel Edition_Terms.txt" \
    --alias-file "IMOH - SNOMED CT Israel Edition_Alias.txt"
```

### Other options

| Flag | Default | Purpose                                                     |
|---|---|-------------------------------------------------------------|
| `--namespace` | `1000316` | Namespace of the concept codes to be extracted |
| `--output-name` | `Israel_Simplex_Import` | Base filename (no extension) for all output files |

Run `python convert_symedical_to_simplex.py --help` for the full list.

## Example

```bash
source venv/bin/activate
python convert_symedical_to_simplex.py \
    --symedical-dir "." \
    --output-dir "."
```

This reads the Symedical export files from the current folder and writes
`Israel_Simplex_Import.xlsx`, `Israel_Simplex_Import_Report.xlsx`,
`Israel_Simplex_Import_terms_en.csv`, and `Israel_Simplex_Import_terms_he.csv`
back into it.

## Deactivating the environment

```bash
deactivate
```
