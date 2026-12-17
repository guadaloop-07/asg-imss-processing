"""Derive the --fechas-descarga CSV from the IMSS source inventory.

Only current files (estado = vigente) are listed. The evidence column states
whether a date was recorded at download time or inferred from the preserved
file modification time.
"""

import argparse
import csv
from pathlib import Path

# Files from 1998-01 to 2020-04 share this modification date. They come from
# the bulk download made when the IIEG started processing this source.
BULK_DOWNLOAD_DATE = "2020-06-16"


def evidence(row):
    if row["origen"] == "descarga_trazable":
        if not row["fecha_descarga_registrada"] or not row["url_descarga"]:
            raise ValueError(f"{row['archivo']}: descarga trazable sin fecha o URL")
        return (row["fecha_descarga_registrada"][:10],
                f"Recorded download at {row['fecha_descarga_registrada']} "
                f"from {row['url_descarga']} (source inventory)")
    if row["origen"] != "copia_previa":
        raise ValueError(f"{row['archivo']}: origen desconocido {row['origen']!r}")
    modified = row["fecha_modificacion"]
    if modified[:10] == BULK_DOWNLOAD_DATE:
        return (modified[:10],
                f"Inferred: IIEG initial bulk download of the historical series; "
                f"preserved file modification time {modified} (source inventory)")
    return (modified[:10],
            f"Inferred: preserved file modification time {modified} (source inventory)")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--inventario", type=Path, required=True)
    parser.add_argument("--salida", type=Path, required=True)
    args = parser.parse_args()

    with args.inventario.open(encoding="utf-8-sig", newline="") as source:
        current = [row for row in csv.DictReader(source) if row["estado"] == "vigente"]
    names = [row["archivo"] for row in current]
    if len(names) != len(set(names)):
        raise ValueError("El inventario tiene más de una versión vigente por archivo")

    args.salida.parent.mkdir(parents=True, exist_ok=True)
    with args.salida.open("w", encoding="utf-8", newline="") as out:
        writer = csv.writer(out)
        writer.writerow(("filename", "downloaded_on", "evidence"))
        for row in sorted(current, key=lambda row: row["archivo"]):
            writer.writerow((row["archivo"], *evidence(row)))
    print(f"{args.salida}: {len(current)} archivos")


if __name__ == "__main__":
    main()
