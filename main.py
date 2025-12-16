
from __future__ import annotations

import shutil
from pathlib import Path
import numpy as np
import pandas as pd
import seaborn as sns
import matplotlib.pyplot as plt

from docx2pdf import convert
from docx import Document
from docx.shared import Inches


def generate_heating_chart_png(output_png: Path) -> None:
    # --- Made-up heating sensor data (hourly, 2 days) ---
    rng = pd.date_range("2025-12-01", periods=48, freq="H")
    np.random.seed(7)

    # Outdoor temp: daily wave + noise
    outdoor = 2 + 3 * np.sin(np.linspace(0, 4 * np.pi, len(rng))) + np.random.normal(0, 0.4, len(rng))
    # Room temp: controlled around setpoint with small drift/noise
    setpoint = np.where((rng.hour >= 6) & (rng.hour <= 21), 21.0, 19.0)
    room = setpoint + 0.3 * np.sin(np.linspace(0, 3 * np.pi, len(rng))) + np.random.normal(0, 0.25, len(rng))
    # Heating valve (%): higher when outdoor is low and when room below setpoint
    valve = np.clip(35 + (19 - outdoor) * 3 + (setpoint - room) * 40 + np.random.normal(0, 5, len(rng)), 0, 100)

    df = pd.DataFrame(
        {
            "timestamp": rng,
            "Room Temperature (°C)": room,
            "Outdoor Temperature (°C)": outdoor,
            "Heating Valve (%)": valve,
            "Setpoint (°C)": setpoint,
        }
    )

    # --- Plot (seaborn) ---
    sns.set_theme(style="whitegrid")
    fig = plt.figure(figsize=(11, 5.5), dpi=200)

    ax = plt.gca()
    sns.lineplot(data=df, x="timestamp", y="Room Temperature (°C)", linewidth=2.2, ax=ax)
    sns.lineplot(data=df, x="timestamp", y="Setpoint (°C)", linewidth=1.8, ax=ax)
    sns.lineplot(data=df, x="timestamp", y="Outdoor Temperature (°C)", linewidth=2.0, ax=ax)

    ax.set_title("Heating Sensor Telemetry (Example Data)")
    ax.set_xlabel("Time")
    ax.set_ylabel("Temperature (°C)")

    # Secondary axis for valve position
    ax2 = ax.twinx()
    sns.lineplot(data=df, x="timestamp", y="Heating Valve (%)", linewidth=2.0, ax=ax2)
    ax2.set_ylabel("Heating Valve (%)")
    ax2.set_ylim(0, 100)

    # Make x labels nicer
    fig.autofmt_xdate()

    plt.tight_layout()
    output_png.parent.mkdir(parents=True, exist_ok=True)
    plt.savefig(output_png, bbox_inches="tight")
    plt.close(fig)


def paragraph_contains(paragraph, token: str) -> bool:
    return token in paragraph.text


def clear_paragraph(paragraph) -> None:
    # Remove all runs from paragraph
    for run in paragraph.runs:
        run.text = ""


def insert_image_at_token_in_paragraph(paragraph, token: str, image_path: Path, width_inches: float = 6.5) -> bool:
    """
    If token exists in paragraph, replace paragraph content with an image.
    Returns True if inserted.
    """
    if not paragraph_contains(paragraph, token):
        return False

    clear_paragraph(paragraph)
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=Inches(width_inches))
    return True


def insert_image_at_token(doc: Document, token: str, image_path: Path, width_inches: float = 6.5) -> int:
    """
    Insert image where token appears in:
      - body paragraphs
      - table cells
      - headers/footers
    Returns count of insertions.
    """
    count = 0

    # Body paragraphs
    for p in doc.paragraphs:
        if insert_image_at_token_in_paragraph(p, token, image_path, width_inches):
            count += 1

    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if insert_image_at_token_in_paragraph(p, token, image_path, width_inches):
                        count += 1

    # Headers/Footers
    for section in doc.sections:
        for p in section.header.paragraphs:
            if insert_image_at_token_in_paragraph(p, token, image_path, width_inches):
                count += 1
        for p in section.footer.paragraphs:
            if insert_image_at_token_in_paragraph(p, token, image_path, width_inches):
                count += 1

    return count


def replace_tokens_simple(doc: Document, replacements: dict[str, str]) -> None:
    """
    Simple replacement in runs. Works when tokens aren't split across runs.
    Covers paragraphs, tables, headers/footers.
    """
    def repl_in_paragraph(p):
        for run in p.runs:
            for old, new in replacements.items():
                if old in run.text:
                    run.text = run.text.replace(old, new)

    for p in doc.paragraphs:
        repl_in_paragraph(p)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    repl_in_paragraph(p)

    for section in doc.sections:
        for p in section.header.paragraphs:
            repl_in_paragraph(p)
        for p in section.footer.paragraphs:
            repl_in_paragraph(p)

def docx_to_pdf(docx_path: Path, pdf_path: Path) -> None:
    if not docx_path.exists():
        raise FileNotFoundError(f"DOCX not found: {docx_path}")

    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    # Convert single file
    convert(str(docx_path), str(pdf_path))

def main() -> None:
    # ---- CONFIG ----

    source_docx = Path(r"C:\Daten\VS\ReportGenerator\SensordataReportGenerator\data\templates\ReportStandortA.docx")
    target_dir = Path(r"C:\Daten\VS\ReportGenerator\SensordataReportGenerator\data\report_raw")
    new_docx_name = "Sensordaten_Report_Gebaeude_A_2025-12-16.docx"
    target_pdf = Path(r"C:\Daten\VS\ReportGenerator\SensordataReportGenerator\data\report\Sensordaten_Report_Gebaeude_A_2025-12-16.pdf")

    # Values for stopcodes
    replacements = {
        "#001#": "Gebäude A4",
        "#002#": "16.12.2025",
        "#003#": "B3F1"
    }

    chart_token = "#101#"
    chart_png = target_dir / "heating_sensor_chart.png"
    # ----------------

    if not source_docx.exists():
        raise FileNotFoundError(f"Source docx not found: {source_docx}")

    target_dir.mkdir(parents=True, exist_ok=True)
    target_docx = target_dir / new_docx_name

    # 1) Copy + rename
    shutil.copy2(source_docx, target_docx)

    # 2) Create seaborn chart
    generate_heating_chart_png(chart_png)

    # 3) Open docx and replace tokens
    doc = Document(str(target_docx))
    replace_tokens_simple(doc, replacements)

    # 4) Insert image at #101#
    inserted = insert_image_at_token(doc, chart_token, chart_png, width_inches=6.5)

    # Optional: if you want to remove the token even if not found in a paragraph-run split,
    # you could add a more advanced replacement here. For most templates this is enough.

    doc.save(str(target_docx))

    docx_to_pdf(target_docx, target_pdf)
    print(f"PDF created: {target_pdf}")

    print(f"Saved: {target_docx}")
    print(f"Chart inserted {inserted} time(s) at {chart_token}.")
    print(f"Chart file: {chart_png}")


if __name__ == "__main__":
    main()
