from pathlib import Path

from pea_extractor import parse_curricular_document


if __name__ == "__main__":
    source = Path(__file__).resolve().parents[1] / "PEA.pdf"
    structure = parse_curricular_document(source.read_bytes(), source.name)
    for unit in structure["units"]:
        print(unit["title"])
        for outcome in unit["ra_list"]:
            print(f"  - {outcome}")
    print(f"Semanas detectadas: {len(structure['weeks'])}")
