from docx import Document
import re

# ---------------- Header ----------------
HEADER = [
    "Radial Coordinate",
    "Vertical Coordinate",
    "Vertical Displacement",
    "Vertical Stress (Strain)",
    "Radial Stress (Strain)",
    "Tangential Stress (Strain)",
    "Shear Stress (Strain)"
]

# ---------------- Functions ----------------
def parse_numeric_row(line):
    """Extract 7 numeric values from a numeric row."""
    parts = line.split()
    if len(parts) != 7:
        raise ValueError(f"Invalid numeric row: {line}")
    return parts

def parse_strain_row(line):
    """Extract last 4 numeric values from the STRAIN row."""
    # Match scientific notation or decimal
    pattern = r"[-+]?\d*\.?\d+(?:E[-+]?\d+)?|\.\d+E[-+]?\d+"
    parts = re.findall(pattern, line)
    if len(parts) < 4:
        raise ValueError(f"Invalid STRAIN row: {line}")
    return parts[-4:]

def build_docx_table(input_path, output_path):
    """Build Word table with stacked numeric + strain."""
    with open(input_path, "r") as f:
        lines = [line.strip() for line in f if line.strip()]

    # Skip TXT header if present
    if "RADIAL" in lines[0].upper():
        lines = lines[3:]

    document = Document()
    table = document.add_table(rows=0, cols=7)
    table.style = "Table Grid"

    # Add header row
    header_cells = table.add_row().cells
    for i, text in enumerate(HEADER):
        header_cells[i].text = text

    # Process numeric + strain pairs
    i = 0
    while i < len(lines):
        numeric_line = lines[i]
        strain_line = lines[i + 1]

        num_vals = parse_numeric_row(numeric_line)
        st_vals = parse_strain_row(strain_line)

        row = table.add_row().cells

        # Column 1: numeric + strain
        row[0].text = f"{num_vals[0]}\n(STRAIN)"

        # Column 2 and 3: numeric only
        row[1].text = num_vals[1]
        row[2].text = num_vals[2]

        # Columns 4–7: numeric + strain stacked
        row[3].text = f"{num_vals[3]}\n{st_vals[0]}"
        row[4].text = f"{num_vals[4]}\n{st_vals[1]}"
        row[5].text = f"{num_vals[5]}\n{st_vals[2]}"
        row[6].text = f"{num_vals[6]}\n{st_vals[3]}"

        i += 2

    document.save(output_path)
    print(f"✔ DOCX file created: {output_path}")


# ---------------- Main ----------------
if __name__ == "__main__":
    input_file = "datasets.txt"  # TXT file path
    output_file = "output20.docx"  # Output Word file
    build_docx_table(input_file, output_file)
