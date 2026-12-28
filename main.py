import argparse
from pathlib import Path

from extractor import extract_document
from report import write_report


def run(inputs, output):
    files = set()
    for item in inputs:
        path = Path(item)
        if path.is_dir():
            files.update(p.resolve() for p in path.iterdir()
                         if p.is_file() and p.suffix.lower() in (".pdf", ".docx"))
        elif path.is_file() and path.suffix.lower() in (".pdf", ".docx"):
            files.add(path.resolve())
        else:
            raise ValueError(f"Unsupported or missing input: {path}")

    output = Path(output).resolve()
    if output.suffix.lower() != ".docx":
        raise ValueError("Output must be a DOCX file")
    if output in files:
        raise ValueError("Output cannot overwrite an input document")
    if not files:
        raise ValueError("No PDF or DOCX documents found")

    records, reviews, sources = [], [], []
    for number, path in enumerate(sorted(files), 1):
        document_id = f"D{number}"
        sources.append((document_id, path.name))
        try:
            found, flagged = extract_document(path, document_id)
            records.extend(found)
            reviews.extend(flagged)
        except Exception as error:
            reviews.append((document_id, f"Could not read document ({type(error).__name__})"))

    output.parent.mkdir(parents=True, exist_ok=True)
    write_report(output, records, reviews, sources)
    print(f"Processed {len(sources)} document(s): "
          f"{len(records)} accepted, {len(reviews)} require review.")
    print(f"Report: {output}")
    return records, reviews


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Local document-to-report automation")
    parser.add_argument("inputs", nargs="+", help="PDF/DOCX files or folders")
    parser.add_argument("-o", "--output", required=True, help="Output DOCX path")
    args = parser.parse_args()
    try:
        run(args.inputs, args.output)
    except ValueError as error:
        parser.error(str(error))
