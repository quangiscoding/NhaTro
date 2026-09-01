import os
from pypdf import PdfWriter


def merge_pdfs_in_dir(output_filename="merged.pdf"):
    merger = PdfWriter()

    # Get all PDF files in current directory, excluding the output file if it exists
    pdf_files = [
        f
        for f in os.listdir(".")
        if f.lower().endswith(".pdf") and f != output_filename
    ]

    # Sort files alphabetically to ensure predictable order
    pdf_files.sort()

    if not pdf_files:
        print("No PDF files found in the current directory.")
        return

    print(f"Found {len(pdf_files)} PDF file(s) to merge:")
    for pdf in pdf_files:
        print(f" - Adding: {pdf}")
        merger.append(pdf)

    merger.write(output_filename)
    merger.close()
    print(f"\nSuccessfully merged into '{output_filename}'!")


if __name__ == "__main__":
    merge_pdfs_in_dir()