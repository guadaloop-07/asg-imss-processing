"""Build a versioned delivery from monthly IMSS source files."""

import argparse
import codecs
import csv
import hashlib
import json
import re
import subprocess
import tomllib
from collections import defaultdict
from datetime import date, datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory

import duckdb
from openpyxl import load_workbook

DIMENSIONS = ("cve_entidad", "cve_municipio", "sector_economico_2", "tamaño_patron")
KEY = ("year", "month", *DIMENSIONS)
MEASURES = ("asegurados", "no_trabajadores", "ta", "tpu", "tpc", "teu", "tec",
            "ta_sal", "masa_sal_ta")
MASS = "masa_sal_ta"
MASS_TYPE = "DECIMAL(38, 12)"

ENGLISH_DESCRIPTIONS = {
    "year": "Reference year",
    "month": "Reference month",
    "cve_entidad": "Federal entity code (IMSS catalog)",
    "cve_municipio": "Municipality code (IMSS catalog)",
    "sector_economico_2": "Two-digit economic activity group code (IMSS catalog)",
    "tamaño_patron": "Employer registration size category code",
    "asegurados": "Number of insured persons",
    "no_trabajadores": "Insured persons without an associated job",
    "ta": "Jobs insured by IMSS",
    "tpu": "Permanent urban jobs",
    "tpc": "Permanent agricultural jobs",
    "teu": "Temporary urban jobs",
    "tec": "Temporary agricultural jobs",
    "ta_sal": "IMSS-insured jobs with an associated wage",
    "masa_sal_ta": "Total wages associated with IMSS-insured jobs",
}


ECONOMIC_GROUP_ENGLISH = {
    1: "Agriculture",
    2: "Livestock farming",
    3: "Forestry",
    4: "Fishing",
    5: "Hunting",
    11: "Mining and processing of coal, graphite and nonmetallic minerals, except salt",
    12: "Exploration and extraction of crude oil and natural gas",
    13: "Mining and processing of metal ores",
    14: "Salt extraction",
    20: "Food manufacturing",
    21: "Beverage manufacturing",
    22: "Processing or manufacturing of tobacco products",
    23: "Textile manufacturing",
    24: "Manufacture of clothing and other articles from textiles and other materials, except footwear",
    25: "Footwear manufacturing and leather industry",
    26: "Wood and cork products, except furniture",
    27: "Manufacture or repair of wooden furniture and its parts, excluding metal and molded plastic furniture",
    28: "Paper manufacturing",
    29: "Publishing, printing and related industries",
    30: "Chemical manufacturing",
    31: "Petroleum refining and coal derivatives",
    32: "Manufacture of rubber and plastic products",
    33: "Manufacture of nonmetallic mineral products, excluding petroleum and coal products",
    34: "Basic metal industries",
    35: "Manufacture of metal products, except machinery and equipment",
    36: "Manufacture, assembly or repair of machinery, equipment and parts, except electrical items",
    37: "Manufacture or assembly of electrical and electronic machinery, equipment, devices, accessories, articles and parts",
    38: "Construction, rebuilding and assembly of transportation equipment and parts",
    39: "Other manufacturing industries",
    41: "Building construction and civil engineering works",
    42: "Work performed by specialized contractors",
    50: "Electric power generation, transmission and distribution",
    51: "Collection and supply of drinking water and treated water",
    61: "Trade in food, beverages and tobacco products",
    62: "Trade in clothing and other personal-use goods",
    63: "Trade in household goods",
    64: "Trade through self-service stores and department stores specializing by product line",
    65: "Trade in gases, fuels and lubricants",
    66: "Trade in raw materials, supplies and auxiliary materials",
    67: "Trade in machinery, equipment, instruments, devices, tools, spare parts and accessories",
    68: "Trade in transportation equipment, spare parts and accessories",
    69: "Trade in real estate and miscellaneous goods",
    71: "Land transportation",
    72: "Water transportation",
    73: "Air transportation",
    74: "Transportation support services",
    75: "General transportation-related services",
    76: "Communications",
    81: "Financial and insurance services, including banks, finance companies and insurers",
    82: "Support services for financial and insurance institutions",
    83: "Real estate services",
    84: "Professional and technical services",
    85: "Rental services, except real estate",
    86: "Short-term accommodation services",
    87: "Food and beverage preparation and service",
    88: "Recreation and leisure services",
    89: "Personal, household and miscellaneous services",
    91: "Education, scientific research and cultural outreach services",
    92: "Medical, social assistance and veterinary services",
    93: "Trade, professional, civic, political, labor and religious organizations",
    94: "Public administration and social security services",
    99: "Services of international organizations and other extraterritorial bodies",
}

EMPLOYER_SIZE_ENGLISH = {
    "S1": "1 job",
    "S2": "2 to 5 jobs",
    "S3": "6 to 50 jobs",
    "S4": "51 to 250 jobs",
    "S5": "251 to 500 jobs",
    "S6": "501 to 1,000 jobs",
    "S7": "More than 1,000 jobs",
    "NA": "Not applicable",
}

def identify(path):
    with path.open("rb") as source:
        return {"filename": path.name, "sha256": hashlib.file_digest(source, "sha256").hexdigest()}


def valid_period(value):
    if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}", value):
        raise ValueError(f"Periodo inválido: {value!r}")
    date.fromisoformat(value + "-01")
    return value


def inventory(directory, periods):
    files = defaultdict(list)
    for path in directory.glob("asg-*.csv"):
        match = re.fullmatch(r"asg-(\d{4}-\d{2}-\d{2})\.csv", path.name)
        if match and path.is_file():
            period = valid_period(match[1][:7])
            files[period].append(path)
    if not files:
        raise ValueError(f"No se encontraron CSV mensuales en {directory}")

    if set(periods) == {"meses"} and isinstance(periods["meses"], list):
        requested = sorted(valid_period(month) for month in periods["meses"])
        if not requested or len(set(requested)) != len(requested):
            raise ValueError("La lista de meses debe contener meses distintos")
    elif set(periods) == {"desde", "hasta"}:
        start = valid_period(periods["desde"])
        end = max(files) if periods["hasta"] == "ultimo_disponible" else valid_period(periods["hasta"])
        if start > end:
            raise ValueError("El periodo inicial es posterior al final")
        year, month = map(int, start.split("-"))
        requested = []
        while (current := f"{year:04d}-{month:02d}") <= end:
            requested.append(current)
            year, month = (year + 1, 1) if month == 12 else (year, month + 1)
    else:
        raise ValueError("Configura meses o el rango desde/hasta")
    invalid = [f"{month} ({len(files[month])} CSV)" for month in requested if len(files[month]) != 1]
    if invalid:
        raise ValueError("Se requiere un CSV por mes: " + ", ".join(invalid))
    return {month: files[month][0] for month in requested}


def quote(identifier):
    return '"' + identifier.replace('"', '""') + '"'


def output_csv(path, headers, rows):
    with path.open("w", encoding="utf-8", newline="") as out:
        writer = csv.writer(out)
        writer.writerow(headers)
        writer.writerows(rows)


def write_dictionary(book, path):
    definitions = {row[0]: row[1] for row in book["Layout"].values if row[0]}
    definitions.update(year="Año de referencia", month="Mes de referencia")
    output_csv(path, ("variable", "type", "description_spanish", "description_english"), (
        (field, "integer" if field in ("year", "month") else
         "string" if field in DIMENSIONS else
         "decimal(38,12)" if field == MASS else "int64",
         definitions[field], ENGLISH_DESCRIPTIONS[field])
        for field in (*KEY, *MEASURES)
    ))


def export_dictionary(path, release):
    catalog_dir = release / "lookups"
    catalog_dir.mkdir()
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        write_dictionary(book, release / "dictionary.csv")
        tables = {
            "sector 2": ("sector_economico_2.csv", ("sector_economico_2", "description_spanish", "description_english"), (2, 3)),
            "Tamaño de registro patronal": ("tamano_patron.csv", ("tamaño_patron", "description_spanish", "description_english"), (0, 1)),
            "entidad-municipio": (
                "municipios_imss.csv",
                ("cve_entidad", "cve_municipio", "cve_delegacion", "entidad", "municipio"),
                (2, 0, 1, 3, 4),
            ),
        }
        for sheet, (filename, headers, columns) in tables.items():
            rows = (
                tuple(row[index] for index in columns)
                for row in book[sheet].iter_rows(min_row=3, values_only=True)
                if row[0] is not None
            )
            if filename == "sector_economico_2.csv":
                rows = ((code, description, ECONOMIC_GROUP_ENGLISH[int(code)])
                        for code, description in rows)
            elif filename == "tamano_patron.csv":
                rows = ((code.upper(), description, EMPLOYER_SIZE_ENGLISH[code.upper()])
                        for code, description in rows)
            output_csv(catalog_dir / filename, headers, rows)
    finally:
        book.close()


def read_download_dates(path):
    if path is None:
        return {}
    dates = {}
    with path.open(encoding="utf-8-sig", newline="") as source:
        reader = csv.DictReader(source)
        if not {"filename", "downloaded_on", "evidence"}.issubset(reader.fieldnames or []):
            raise ValueError("Se requieren filename, downloaded_on y evidence")
        for row in reader:
            name = row["filename"]
            evidence = row["evidence"]
            if not name or name in dates or not evidence or not evidence.strip():
                raise ValueError(f"Registro de descarga incompleto o duplicado: {name!r}")
            dates[name] = {
                "downloaded_on": date.fromisoformat(row["downloaded_on"]).isoformat(),
                "download_date_evidence": evidence.strip(),
            }
    return dates


def catalog_coverage(db, release):
    catalogs = {
        "sector_economico_2.csv": ["try_cast(sector_economico_2 AS INTEGER)"],
        "tamano_patron.csv": ['"tamaño_patron"'],
        "municipios_imss.csv": ["try_cast(cve_entidad AS INTEGER)", "cve_municipio"],
    }
    checks = {}
    for filename, expressions in catalogs.items():
        keys = ", ".join(f"{expression} AS k{i}" for i, expression in enumerate(expressions))
        aliases = ", ".join(f"k{i}" for i in range(len(expressions)))
        nonnull = " AND ".join(f"k{i} IS NOT NULL" for i in range(len(expressions)))
        result = db.execute(f"""
            WITH observed AS (SELECT DISTINCT {keys} FROM monthly),
                 catalog AS (
                     SELECT {keys}, count(*) AS matches
                     FROM read_csv(?, header=true, all_varchar=true, delim=',')
                     GROUP BY {aliases}
                 )
            SELECT count(*) FILTER (WHERE NOT ({nonnull})),
                   count(*) FILTER (WHERE {nonnull} AND matches IS NULL),
                   count(*) FILTER (WHERE {nonnull} AND matches > 1)
            FROM observed LEFT JOIN catalog USING ({aliases})
        """, [str(release / "lookups" / filename)]).fetchone()
        checks[filename] = dict(zip(
            ("null_keys", "unmatched_keys", "keys_with_multiple_catalog_rows"), result
        ))
    return checks


def trailing_fragment(path, header):
    """Return the bytes after the last line end if they are not a complete row.

    asg-2025-01-31.csv ends in a stray "0" after its last complete line. A final
    line without a line end is kept when it has as many fields as the header.
    """
    size = path.stat().st_size
    with path.open("rb") as stream:
        stream.seek(max(0, size - 1024 * 1024))
        tail = stream.read()
    if tail.endswith(b"\n"):
        return b""
    if b"\n" not in tail:
        raise ValueError(f"{path.name}: no se encontró el final de la última fila")
    fragment = tail[tail.rindex(b"\n") + 1:]
    return b"" if fragment.count(b"|") == header.count(b"|") else fragment


def normalize_csv(path, target):
    """Write the CSV as UTF-8 and repair known line-end defects.

    Some IMSS files (2017-2018) have a stray CR before the line end. The fields
    are complete; only the extra CR is removed. An incomplete fragment after
    the last line end is dropped. Returns the encoding read, the number of
    repaired lines and the dropped fragment (None when there is none).
    """
    with path.open("rb") as stream:
        header = stream.readline()
    try:
        header.decode("utf-8-sig")
        encoding = "utf-8-sig"
    except UnicodeDecodeError:
        encoding = "latin-1"
    fragment = trailing_fragment(path, header)
    remaining = path.stat().st_size - len(fragment)
    decoder = codecs.getincrementaldecoder(encoding)()
    repaired = 0
    carry = b""
    with path.open("rb") as original, target.open("w", encoding="utf-8", newline="") as converted:
        while remaining and (chunk := original.read(min(remaining, 16 * 1024 * 1024))):
            remaining -= len(chunk)
            data = carry + chunk
            # Hold back trailing CRs so a CR CR LF split between chunks is seen whole.
            end = len(data.rstrip(b"\r"))
            data, carry = data[:end], data[end:]
            repaired += data.count(b"\r\r\n")
            converted.write(decoder.decode(data.replace(b"\r\r\n", b"\r\n")))
        converted.write(decoder.decode(carry, final=True))
    dropped = fragment.decode(encoding.removesuffix("-sig")) if fragment else None
    return encoding.removesuffix("-sig"), repaired, dropped


def monthly_stage(db, path, period, stage):
    source = identify(path)
    csv_path = stage.with_suffix(".csv")
    encoding, repaired, dropped = normalize_csv(path, csv_path)

    fields = ", ".join(map(quote, (*DIMENSIONS, *MEASURES)))
    db.execute(f"""
        CREATE OR REPLACE TEMP TABLE raw AS
        SELECT {fields}
        FROM read_csv(?, delim='|', header=true, all_varchar=true, nullstr='', sample_size=1)
    """, [str(csv_path)])
    csv_path.unlink()

    # DuckDB can round a decimal cast. Check the source precision first.
    too_precise = db.execute(
        "SELECT count(*) FROM raw WHERE regexp_matches(masa_sal_ta, '\\.[0-9]{12,}[1-9]')"
    ).fetchone()[0]
    if too_precise:
        raise ValueError(f"{period}: masa salarial con más de 12 decimales significativos")

    year, month = map(int, period.split("-"))
    dimensions = ", ".join(map(quote, DIMENSIONS))
    sum_expressions = [
        f"sum(CAST({quote(field)} AS {MASS_TYPE if field == MASS else 'BIGINT'}))"
        for field in MEASURES
    ]
    sums = ", ".join(sum_expressions)
    aggregates = ", ".join(
        f"CAST({expression} AS {MASS_TYPE if field == MASS else 'BIGINT'}) AS {quote(field)}"
        for field, expression in zip(MEASURES, sum_expressions)
    )
    keys = ", ".join(map(quote, KEY))
    db.execute(f"""
        CREATE OR REPLACE TEMP TABLE monthly AS
        SELECT {year}::INTEGER AS year, {month}::INTEGER AS month,
               {dimensions}, {aggregates}
        FROM raw GROUP BY {dimensions}
    """)
    db.execute("COPY monthly TO ? (FORMAT PARQUET, COMPRESSION ZSTD)", [str(stage)])
    source_rows, *source_totals = db.execute(f"SELECT count(*), {sums} FROM raw").fetchone()
    output_rows, distinct_rows = db.execute(
        f"SELECT count(*), count(DISTINCT ({keys})) FROM read_parquet(?)", [str(stage)]
    ).fetchone()
    output_sums = ", ".join(f"sum({quote(field)})" for field in MEASURES)
    output_totals = db.execute(f"SELECT {output_sums} FROM read_parquet(?)", [str(stage)]).fetchone()
    db.execute("DROP TABLE raw")
    if not source_rows or output_rows != distinct_rows or tuple(source_totals) != output_totals:
        raise ValueError(f"{period}: la reconciliación del Parquet falló")
    return {
        "period": period, **source, "downloaded_on": None,
        "download_date_evidence": None, "source_rows": source_rows, "output_rows": output_rows,
        "validation": {
            "status": "passed", "unique_output_key": True,
            "ta_source_total": source_totals[MEASURES.index("ta")],
            "ta_output_total": output_totals[MEASURES.index("ta")],
            "all_measure_totals_reconciled": True,
            "source_encoding": encoding,
            "line_endings_repaired": repaired,
            "trailing_fragment_removed": dropped,
        },
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--origen", type=Path, required=True)
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--dictionary", "--diccionario", type=Path, required=True)
    parser.add_argument("--fechas-descarga", type=Path)
    parser.add_argument("--salida", type=Path, default=Path("releases/imss"))
    args = parser.parse_args()
    with args.config.open("rb") as source:
        config = tomllib.load(source)
    version = config["version"]
    if not isinstance(version, str) or not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+(?:-[a-zA-Z0-9.-]+)?", version):
        raise ValueError("Versión de entrega inválida")
    output = config["salida"]
    if output["formato"] != "parquet" or output["compresion"] != "zstd":
        raise ValueError("Formato disponible: Parquet con compresión zstd")
    grouping = output["archivo_por"]
    if grouping not in {"mes", "anio"}:
        raise ValueError("archivo_por debe ser mes o anio")
    files = inventory(args.origen, config["periodos"])
    dates = read_download_dates(args.fechas_descarga)
    destination = args.salida / f"v{version}"
    if destination.exists():
        raise FileExistsError(destination)
    args.salida.mkdir(parents=True, exist_ok=True)

    with TemporaryDirectory(dir=args.salida) as temporary:
        work = Path(temporary)
        release = work / "release"
        (release / "data").mkdir(parents=True)
        export_dictionary(args.dictionary, release)
        sources = []
        with duckdb.connect() as db:
            db.execute("SET threads = 4")
            db.execute("SET temp_directory = ?", [str(work / "duckdb-spill")])
            partitions = defaultdict(list)
            for period, path in files.items():
                target = period if grouping == "mes" else period[:4]
                relative = f"data/imss_{target}.parquet"
                stage = work / f"{period}.parquet"
                entry = monthly_stage(db, path, period, stage)
                entry.update(dates.get(path.name, {}))
                entry["publisher"] = "IMSS"
                entry["output_path"] = relative
                entry["validation"]["catalog_coverage"] = catalog_coverage(db, release)
                sources.append(entry)
                partitions[relative].append(stage)
                print(f"{period}: {entry['output_rows']:,} filas validadas", flush=True)

            for relative, stages in partitions.items():
                output_path = release / relative
                if len(stages) == 1:
                    stages[0].rename(output_path)
                else:
                    db.read_parquet([str(stage) for stage in stages]).write_parquet(
                        str(output_path), compression="zstd"
                    )
                    differences = db.execute("""
                        SELECT count(*) FROM (
                            SELECT * FROM read_parquet(?)
                            EXCEPT ALL
                            SELECT * FROM read_parquet(?)
                        )
                    """, [[str(stage) for stage in stages], str(output_path)]).fetchone()[0]
                    expected = sum(entry["output_rows"] for entry in sources
                                   if entry["output_path"] == relative)
                    actual = db.execute("SELECT count(*) FROM read_parquet(?)",
                                        [str(output_path)]).fetchone()[0]
                    if differences or expected != actual:
                        raise ValueError(f"{relative}: el archivo anual difiere de los parciales")

        (release / "README.md").write_text(
            f"# IMSS ASG {version}\n\nMonthly periods included: {', '.join(files)}.\n\n"
            "The primary measure, `ta`, counts IMSS-insured jobs. Codes in the Parquet "
            "preserve the original CSV values. Employer size codes in its lookup are uppercased "
            "to match the monthly CSVs. Compare entity and economic group codes without leading "
            "zero differences. The IMSS municipality catalog contains names "
            "and IMSS codes. The municipality key may repeat by delegation. "
            "Review duplicate and unmatched keys before joining. INEGI crosswalk and "
            "historical validity have yet to be verified.\n\n"
            "In R, use `arrow::open_dataset('data')` from the release directory.\n",
            encoding="utf-8",
        )
        root = Path(__file__).resolve().parents[2]
        revision = subprocess.run(["git", "rev-parse", "HEAD"], cwd=root, text=True,
                                  capture_output=True, check=False)
        dirty = subprocess.run(["git", "status", "--porcelain"], cwd=root, text=True,
                               capture_output=True, check=False)
        manifest = {
            "manifest_schema_version": "1.0", "dataset": "imss-asg",
            "release_version": version, "generated_at": datetime.now(timezone.utc).isoformat(),
            "code_commit": revision.stdout.strip() or None,
            "code_worktree_dirty": bool(dirty.stdout) if dirty.returncode == 0 else None,
            "coverage": {"frequency": "monthly", "periods": list(files)},
            "configuration": config, "configuration_source": identify(args.config),
            "dictionary_source": identify(args.dictionary),
            "download_dates_source": identify(args.fechas_descarga) if args.fechas_descarga else None,
            "aggregation": {"group_by": KEY, "sum": MEASURES, "primary_measure": "ta"},
            "monthly_sources": sources,
            "files": [
                {"path": path.relative_to(release).as_posix(), "sha256": identify(path)["sha256"]}
                for path in sorted(release.rglob("*")) if path.is_file()
            ],
        }
        (release / "manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        if destination.exists():
            raise FileExistsError(destination)
        release.rename(destination)
    print(destination)


if __name__ == "__main__":
    main()
