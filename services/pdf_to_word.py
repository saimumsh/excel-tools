from pdf2docx import Converter


def convert_pdf_to_word(input_path, output_path):
    # pdf2docx (PyMuPDF-based) reconstructs actual document layout — fonts,
    # bold/italic runs, alignment, spacing, real tables, images — rather
    # than treating the PDF as tabular data to extract. That's the right
    # model for prose documents (resumes, letters, reports): the
    # table/text-block extraction used by pdf_to_excel (services/
    # pdf_extraction.py) assumes the PDF *is* a table, and mangles ordinary
    # paragraph text by misreading normal word-spacing as column gaps.
    converter = Converter(input_path)
    try:
        converter.convert(output_path)
    finally:
        converter.close()
    return output_path
