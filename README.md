# asg-imss-processing
Prepares and validates subsets of Mexico’s IMSS open data for collaboration, with versioned releases that document data sources, coverage, and variables.

## Build an IMSS release

Install Python dependencies with `uv sync --locked`. Run from the repository root.

```bash
uv run --locked python datasets/imss/preparar.py \
  --origen "/path/to/monthly-csvs" \
  --dictionary "/path/to/imss-dictionary.xlsx" \
  --config datasets/imss/configs/pilot.toml
```

The pilot processes January 2011 and October 2026. Use
`datasets/imss/configs/historica.toml` to process every month starting in January
2011. Set `periodos.hasta` to a specific YYYY-MM to reproduce the same coverage.
The historical profile writes one Parquet file per year. Each release is staged
and validated before it appears in `releases/imss/`. Use a new release version
or a separate output directory to rerun an existing version.

Provide `--fechas-descarga dates.csv` if download dates are documented.
The date file must have columns `filename,downloaded_on,evidence`, with
dates in YYYY-MM-DD format. Unknown download dates are recorded as null.

The workbook supplies the variable dictionary and the IMSS reference tables
for economic group, employer size and municipality. The municipality export
retains delegation rows. Multiple rows can share an entity and municipality
key, so review the catalog coverage in the manifest before joining. The INEGI
crosswalk is pending. For catalog coverage checks, the program compares state
and economic group codes numerically. The Parquet preserves the source codes,
including the literal employer size code `NA`.

Month selection uses the YYYY-MM part of the filename. This also supports
historical names such as `asg-2011-02-29.csv`, which has an invalid day but a
valid reference month. Missing months or multiple files for a selected month
stop the build.
