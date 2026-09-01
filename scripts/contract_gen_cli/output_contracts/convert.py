import os
from docx2pdf import convert


def convert_docx_to_pdf_in_dir():
    # Find all .docx files (excluding temporary files starting with ~$)
    docx_files = [
        f
        for f in os.listdir(".")
        if f.lower().endswith(".docx") and not f.startswith("~$")
    ]

    if not docx_files:
        print("No .docx files found in the current directory.")
        return

    print(f"Converting {len(docx_files)} .docx file(s) to PDF...\n")

    # Converts all docx files in the current directory to pdf
    convert(".")

    print("\nConversion completed successfully!")


if __name__ == "__main__":
    convert_docx_to_pdf_in_dir()