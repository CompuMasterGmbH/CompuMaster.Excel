"""Build the embedded chart dataset from Natural Earth admin-0 GeoJSON."""

import argparse
import gzip
import json
from pathlib import Path


def write_country_data(source, destination):
    data = json.loads(source.read_text(encoding="utf-8"))
    alias_fields = (
        "ADMIN", "NAME", "NAME_LONG", "FORMAL_EN", "FORMAL_FR",
        "ISO_A2", "ISO_A2_EH", "ISO_A3", "ISO_A3_EH", "ADM0_A3",
    )
    with destination.open("wb") as output, gzip.GzipFile(
        filename="", mode="wb", fileobj=output, mtime=0
    ) as compressed:
        for feature in data["features"]:
            properties = feature["properties"]
            language_names = (key for key in properties if key.startswith("NAME_") and len(key) in (7, 8))
            names = {properties.get(key) for key in (*alias_fields, *language_names)}
            aliases = "|".join(sorted(name for name in names if isinstance(name, str) and name and name != "-99"))
            geometry = feature["geometry"]
            polygons = [geometry["coordinates"]] if geometry["type"] == "Polygon" else geometry["coordinates"]
            rings = (
                " ".join(f"{longitude:.4f},{latitude:.4f}" for longitude, latitude in ring[:-1])
                for polygon in polygons for ring in polygon if len(ring) >= 4
            )
            row = f"{properties['CONTINENT']}\t{aliases}\t{'|'.join(rings)}\n"
            compressed.write(row.encode("utf-8"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("destination", type=Path)
    arguments = parser.parse_args()
    write_country_data(arguments.source, arguments.destination)
