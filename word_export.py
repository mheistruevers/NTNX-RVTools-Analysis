from datetime import datetime
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure

# Corporate Farben
COLOR_PRIMARY_HEX = "034EA2"
COLOR_PRIMARY_RGB = RGBColor(0x03, 0x4E, 0xA2)
COLOR_ACCENT_GREEN_HEX = "#B0D235"
COLOR_LIGHT_BLUE_HEX = "#BBE3F3"
COLOR_ROW_ALT_HEX = "F4F7FB"
COLOR_BORDER_HEX = "D6DCE5"
COLOR_WARN_BG_HEX = "EAF3FC"
COLOR_MUTED_RGB = RGBColor(0x55, 0x5A, 0x60)

BASE_DIR = Path(__file__).resolve().parent


######################
# Matplotlib Chart Generators (Cached, No Kaleido / No Global pyplot State)
######################
@st.cache_data(show_spinner=False)
def render_cluster_donuts_png(
    cpu_pct: float,
    consumed_ghz: float,
    total_ghz: float,
    mem_pct: float,
    consumed_mem: float,
    total_mem: float,
    storage_pct: float,
    storage_consumed: float,
    storage_provisioned: float,
) -> bytes:
    """Rendert die 3 vCluster-Donut-Diagramme nebeneinander als hochauflösendes PNG."""
    fig = Figure(figsize=(9.6, 3.1), dpi=220, facecolor="white")
    canvas = FigureCanvasAgg(fig)

    specs = [
        ("pCPU", cpu_pct, f"{consumed_ghz} GHz verwendet\n{total_ghz} GHz verfügbar"),
        ("pMemory", mem_pct, f"{consumed_mem} GiB verwendet\n{total_mem} GiB verfügbar"),
        ("vDatastore", storage_pct, f"{storage_consumed} TiB verwendet\n{storage_provisioned} TiB zugewiesen"),
    ]

    for idx, (title, pct, subtitle) in enumerate(specs, start=1):
        ax = fig.add_subplot(1, 3, idx)
        pct_safe = float(pct) if pd.notna(pct) else 0.0
        used = min(max(pct_safe, 0.0), 100.0)
        free = max(100.0 - used, 0.0)
        if used == 0.0 and free == 0.0:
            free = 100.0

        ax.pie(
            [used, free],
            colors=[f"#{COLOR_PRIMARY_HEX}", COLOR_LIGHT_BLUE_HEX],
            startangle=90,
            counterclock=False,
            wedgeprops={"width": 0.22, "edgecolor": "white", "linewidth": 1.5},
        )
        ax.text(
            0,
            0,
            f"{round(pct_safe, 2)} %",
            ha="center",
            va="center",
            fontsize=13,
            fontweight="bold",
            color="#111111",
        )
        ax.set_title(title, fontsize=12, fontweight="bold", color=f"#{COLOR_PRIMARY_HEX}", pad=8)
        ax.text(
            0,
            -1.32,
            subtitle,
            ha="center",
            va="top",
            fontsize=9,
            color="#333333",
            linespacing=1.35,
        )
        ax.set_aspect("equal")

    fig.subplots_adjust(left=0.03, right=0.97, top=0.86, bottom=0.22, wspace=0.25)
    buf = BytesIO()
    canvas.print_png(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def render_bar_chart_png(
    labels: tuple[str, ...],
    counts: tuple[int, ...],
    title: str,
    xlabel: str,
    ylabel: str,
) -> bytes:
    """Rendert ein vertikales Balkendiagramm im Corporate-Design als PNG."""
    fig = Figure(figsize=(7.6, 3.4), dpi=220, facecolor="white")
    canvas = FigureCanvasAgg(fig)
    ax = fig.add_subplot(1, 1, 1)

    if len(labels) == 0:
        ax.text(0.5, 0.5, "Keine Daten vorhanden", ha="center", va="center", fontsize=11, color="#555555")
        ax.set_axis_off()
    else:
        x_pos = np.arange(len(labels))
        bars = ax.bar(x_pos, counts, color=f"#{COLOR_PRIMARY_HEX}", width=0.58, zorder=3)

        max_val = max(counts) if len(counts) > 0 and max(counts) > 0 else 1
        ax.set_ylim(0, max_val * 1.18)
        ax.grid(axis="y", linestyle="--", alpha=0.4, color="#CCCCCC", zorder=0)

        ax.set_xticks(x_pos)
        rot = 30 if len(labels) > 10 or any(len(str(lbl)) > 10 for lbl in labels) else 0
        ha_align = "right" if rot > 0 else "center"
        ax.set_xticklabels(labels, rotation=rot, ha=ha_align, fontsize=8.5)
        ax.tick_params(axis="y", labelsize=8.5)

        ax.set_title(title, fontsize=11, fontweight="bold", color=f"#{COLOR_PRIMARY_HEX}", pad=10)
        ax.set_xlabel(xlabel, fontsize=9.5, fontweight="bold", color="#222222", labelpad=6)
        ax.set_ylabel(ylabel, fontsize=9.5, fontweight="bold", color="#222222", labelpad=6)

        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color("#BBBBBB")
        ax.spines["bottom"].set_color("#BBBBBB")

        for bar in bars:
            height = bar.get_height()
            ax.annotate(
                f"{int(height)}",
                xy=(bar.get_x() + bar.get_width() / 2.0, height),
                xytext=(0, 3),
                textcoords="offset points",
                ha="center",
                va="bottom",
                fontsize=8.5,
                fontweight="bold",
                color="#222222",
            )

    fig.tight_layout()
    buf = BytesIO()
    canvas.print_png(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def render_vm_storage_comparison_png(provisioned_tib: float, consumed_tib: float) -> bytes:
    """Rendert den VM-Capacity-Total-Vergleich (Provisioned vs. Consumed) als horizontales Funnel-/Balkendiagramm."""
    fig = Figure(figsize=(6.8, 2.5), dpi=220, facecolor="white")
    canvas = FigureCanvasAgg(fig)
    ax = fig.add_subplot(1, 1, 1)

    categories = ["Consumed", "Provisioned"]
    values = [float(consumed_tib), float(provisioned_tib)]
    colors = [COLOR_ACCENT_GREEN_HEX, f"#{COLOR_PRIMARY_HEX}"]

    y_pos = np.arange(len(categories))
    bars = ax.barh(y_pos, values, color=colors, height=0.55, zorder=3)

    max_val = max(values) if max(values) > 0 else 1.0
    ax.set_xlim(0, max_val * 1.28)
    ax.grid(axis="x", linestyle="--", alpha=0.4, color="#CCCCCC", zorder=0)

    ax.set_yticks(y_pos)
    ax.set_yticklabels(categories, fontsize=9.5, fontweight="bold", color="#222222")
    ax.tick_params(axis="x", labelsize=8.5)
    ax.set_xlabel("Kapazität (TiB)", fontsize=9, color="#333333")
    ax.set_title("VM Capacity - Total (Provisioned vs. Consumed)", fontsize=11, fontweight="bold", color=f"#{COLOR_PRIMARY_HEX}", pad=10)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#BBBBBB")
    ax.spines["bottom"].set_color("#BBBBBB")

    for bar in bars:
        width = bar.get_width()
        ax.annotate(
            f"{width:.2f} TiB",
            xy=(width, bar.get_y() + bar.get_height() / 2.0),
            xytext=(6, 0),
            textcoords="offset points",
            ha="left",
            va="center",
            fontsize=9.5,
            fontweight="bold",
            color="#222222",
        )

    fig.tight_layout()
    buf = BytesIO()
    canvas.print_png(buf)
    return buf.getvalue()


######################
# python-docx XML Styling Helpers
######################
def _set_cell_background(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=90, bottom=90, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m_name, m_val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m_name}")
        node.set(qn("w:w"), str(m_val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, border_color: str = COLOR_BORDER_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{COLOR_PRIMARY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    trPr.append(tblHeader)


def _prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    trPr.append(cantSplit)


def _add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _add_section_heading(doc: Document, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(14 if level == 1 else 11.5)
    run.font.color.rgb = COLOR_PRIMARY_RGB

    if level == 1:
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="6" w:space="3" w:color="{COLOR_PRIMARY_HEX}"/>'
            f"</w:pBdr>"
        )
        p._p.get_or_add_pPr().append(pBdr)
    return p


def _add_info_box(doc: Document, title: str, body_lines: list[str], bg_hex: str = COLOR_WARN_BG_HEX):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(17.0)
    _set_cell_background(cell, bg_hex)
    _set_cell_margins(cell, top=120, bottom=120, left=180, right=180)

    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{COLOR_PRIMARY_HEX}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f"</w:tcBorders>"
    )
    cell._tc.get_or_add_tcPr().append(tcBorders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r_title = p.add_run(title)
    r_title.bold = True
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(10)
    r_title.font.color.rgb = COLOR_PRIMARY_RGB

    for line in body_lines:
        p_line = cell.add_paragraph()
        p_line.paragraph_format.space_before = Pt(1)
        p_line.paragraph_format.space_after = Pt(1)
        r_line = p_line.add_run(line)
        r_line.font.name = "Calibri"
        r_line.font.size = Pt(9.5)
        r_line.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _add_dataframe_table(
    doc: Document,
    df: pd.DataFrame,
    col_widths_cm: list[float] | None = None,
    right_align_last_col: bool = True,
):
    """Fügt einen Pandas-DataFrame als formatierte Corporate-Word-Tabelle in das Dokument ein."""
    if df is None or df.empty:
        p = doc.add_paragraph("Keine Einträge vorhanden.")
        p.runs[0].italic = True
        p.runs[0].font.size = Pt(9.5)
        p.runs[0].font.color.rgb = COLOR_MUTED_RGB
        return

    n_rows, n_cols = df.shape
    table = doc.add_table(rows=n_rows + 1, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    if col_widths_cm is None:
        total_cm = 17.0
        if n_cols == 2:
            col_widths_cm = [11.2, 5.8]
        else:
            col_widths_cm = [total_cm / n_cols] * n_cols

    # Header
    hdr_row = table.rows[0]
    _repeat_header_row(hdr_row)
    _prevent_row_split(hdr_row)
    for c_idx, col_name in enumerate(df.columns):
        cell = hdr_row.cells[c_idx]
        cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_background(cell, COLOR_PRIMARY_HEX)
        _set_cell_margins(cell, top=100, bottom=100, left=130, right=130)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if right_align_last_col and c_idx == n_cols - 1 and n_cols >= 2:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(str(col_name))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for r_idx in range(n_rows):
        row = table.rows[r_idx + 1]
        _prevent_row_split(row)
        bg_color = COLOR_ROW_ALT_HEX if r_idx % 2 == 1 else "FFFFFF"
        for c_idx in range(n_cols):
            cell = row.cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if bg_color != "FFFFFF":
                _set_cell_background(cell, bg_color)
            _set_cell_margins(cell, top=75, bottom=75, left=130, right=130)

            val = df.iloc[r_idx, c_idx]
            text_val = "" if pd.isna(val) else str(val)

            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if right_align_last_col and c_idx == n_cols - 1 and n_cols >= 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            run = p.add_run(text_val)
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor(0x1F, 0x23, 0x28)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _add_image_bytes(doc: Document, png_bytes: bytes, width_cm: float = 16.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run()
    run.add_picture(BytesIO(png_bytes), width=Cm(width_cm))


######################
# Histogram Data Helpers for Word Export
######################
def _prepare_cpu_distribution(df_vCPU_filtered: pd.DataFrame) -> tuple[tuple[str, ...], tuple[int, ...]]:
    cpus_series = pd.to_numeric(df_vCPU_filtered["CPUs"], errors="coerce").dropna().astype(int)
    if cpus_series.empty:
        return (), ()
    grouped = cpus_series.groupby(cpus_series).size().sort_index()
    return tuple(str(k) for k in grouped.index), tuple(int(v) for v in grouped.values)


def _prepare_memory_distribution(df_vMemory_filtered: pd.DataFrame) -> tuple[tuple[str, ...], tuple[int, ...]]:
    mem_mib = pd.to_numeric(df_vMemory_filtered["Size MiB"], errors="coerce").dropna()
    if mem_mib.empty:
        return (), ()
    grouped = mem_mib.groupby(mem_mib).size().sort_index()
    labels = tuple(str(int(k / 1024.0)) for k in grouped.index)
    counts = tuple(int(v) for v in grouped.values)
    return labels, counts


def _prepare_vdisk_distribution(df_vDisk_filtered: pd.DataFrame) -> tuple[tuple[str, ...], tuple[int, ...]]:
    cap_gib = pd.to_numeric(df_vDisk_filtered["Capacity MiB"], errors="coerce").fillna(0.0) / 1024.0
    bins = [0, 10.01, 100.01, 1024.01, 2048.01, 4096.01, 63488.01]
    labels = ["0 - 10 GB", ">10 - 100 GB", ">100 GB - 1 TB", ">1 TB - 2 TB", ">2 TB - 4TB", "> 4 TB"]
    binned = pd.cut(cap_gib, bins=bins, labels=labels, include_lowest=True)
    counts_series = binned.value_counts(sort=False).reindex(labels, fill_value=0)
    return tuple(labels), tuple(int(v) for v in counts_series.values)


def _parse_tib(val_str: str) -> float:
    try:
        return float(str(val_str).replace("TiB", "").strip())
    except ValueError:
        return 0.0


######################
# Main Word Report Builder
######################
def generate_word_report(
    source_filename: str,
    selected_clusters: list[str],
    all_clusters_count: int,
    has_standalone: bool,
    standalone_info: list[tuple[str, int]],
    datacenter_count: int,
    cluster_count: int,
    host_count: int,
    vm_total_count: int,
    vm_on_count: int,
    vm_off_count: int,
    vm_suspended_count: int,
    cpu_infos: tuple,
    memory_infos: tuple,
    storage_infos: tuple,
    pCPU_df: pd.DataFrame,
    memory_df: pd.DataFrame,
    hardware_df: pd.DataFrame,
    top10_vcpu_df: pd.DataFrame,
    top10_vram_df: pd.DataFrame,
    top10_vstorage_df: pd.DataFrame,
    guest_os_config_df: pd.DataFrame,
    guest_os_tools_df: pd.DataFrame,
    vCPU_provisioned_df: pd.DataFrame,
    df_vCPU_filtered: pd.DataFrame,
    vRAM_provisioned_df: pd.DataFrame,
    df_vMemory_filtered: pd.DataFrame,
    vPartition_df: pd.DataFrame,
    vDisk_df: pd.DataFrame,
    vDataStore_df: pd.DataFrame,
    vm_storage_df: pd.DataFrame,
    vInfo_df: pd.DataFrame,
    df_vDisk_filtered: pd.DataFrame,
    sizing_settings_and_results: dict,
) -> bytes:
    """
    Erzeugt einen vollständigen A4-Word-Bericht (.docx) mit sämtlichen KPIs, Hinweisen,
    echten Corporate-Word-Tabellen, Matplotlib-Diagrammen und den aktuellen Sizing-Ergebnissen.
    """
    doc = Document()

    # A4-Seitenlayout konfigurieren
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    # Basis-Schriftart
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    export_timestamp = datetime.now().strftime("%d.%m.%Y %H:%M")

    # Kopfzeile
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hp.add_run(f"RVTools Analyse-Report | Datei: {source_filename}")
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(8.5)
    hrun.font.color.rgb = COLOR_MUTED_RGB

    # Fußzeile mit Seitenzahl
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frun_left = fp.add_run(f"Erstellt am {export_timestamp} | Seite ")
    frun_left.font.name = "Calibri"
    frun_left.font.size = Pt(8.5)
    frun_left.font.color.rgb = COLOR_MUTED_RGB
    frun_page = fp.add_run()
    frun_page.font.name = "Calibri"
    frun_page.font.size = Pt(8.5)
    frun_page.font.color.rgb = COLOR_MUTED_RGB
    _add_page_number_to_run(frun_page)

    # Titelbereich (mit optionalem Logo)
    logo_path = BASE_DIR / "images" / "rvtools.png"
    if not logo_path.exists():
        logo_path = BASE_DIR / "rvtools.png"

    title_tbl = doc.add_table(rows=1, cols=2)
    title_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    title_tbl.autofit = False
    c_left, c_right = title_tbl.rows[0].cells
    c_left.width = Cm(14.0)
    c_right.width = Cm(3.0)
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p_title = c_left.paragraphs[0]
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    r_main = p_title.add_run("RVTools Infrastruktur- & Sizing-Analyse")
    r_main.bold = True
    r_main.font.name = "Calibri"
    r_main.font.size = Pt(20)
    r_main.font.color.rgb = COLOR_PRIMARY_RGB

    p_sub = c_left.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(2)
    r_sub = p_sub.add_run(
        "Automatisch generierter Auswertungsbericht | Weiterentwickelt und gepflegt von Michael Heistrüvers"
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(9.5)
    r_sub.font.color.rgb = COLOR_MUTED_RGB

    if logo_path.exists():
        p_logo = c_right.paragraphs[0]
        p_logo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_logo.add_run().add_picture(str(logo_path), width=Cm(1.8))

    # Metadaten & Aktive Filter
    cluster_filter_text = (
        f"Alle Cluster ausgewählt ({len(selected_clusters)} von {all_clusters_count}): "
        + ", ".join(selected_clusters)
        if len(selected_clusters) == all_clusters_count
        else f"Gefiltert ({len(selected_clusters)} von {all_clusters_count} Clustern): "
        + ", ".join(selected_clusters)
    )
    meta_df = pd.DataFrame(
        {
            "Parameter": [
                "Quelldatei (RVTools Export)",
                "Export-Zeitpunkt",
                "Aktive vCluster-Auswahl",
                "Umfang der Auswertung",
            ],
            "Details": [
                source_filename,
                export_timestamp,
                cluster_filter_text,
                f"{datacenter_count} Datacenter | {cluster_count} Cluster | {host_count} Hosts | {vm_total_count} VMs",
            ],
        }
    )
    doc.add_paragraph()
    _add_dataframe_table(doc, meta_df, col_widths_cm=[5.2, 11.8], right_align_last_col=False)

    _add_info_box(
        doc,
        "Disclaimer",
        [
            "Hierbei handelt es sich um ein Hobby-Projekt zur einfachen Analyse einer RVTools-Auswertung – "
            "keine Garantie auf Vollständigkeit oder Korrektheit der Auswertung / Daten."
        ],
    )

    if has_standalone and standalone_info:
        standalone_lines = [
            f"Es wurden {len(standalone_info)} Host(s) ohne Cluster-Zuordnung gefunden. "
            "Diese werden als '[Standalone Hosts]' gruppiert:"
        ]
        for h_name, h_vms in standalone_info:
            standalone_lines.append(f"• {h_name} (VMs: {h_vms})")
        _add_info_box(doc, "Hinweis: Standalone-Hosts erkannt", standalone_lines)

    # 1. vCluster Übersicht
    _add_section_heading(doc, "1. vCluster Übersicht", level=1)
    p_overview = doc.add_paragraph(
        f"Die aktuelle Auswahl umfasst {datacenter_count} Datacenter, {cluster_count} Cluster, "
        f"{host_count} Host(s) und {vm_total_count} virtuelle Maschinen."
    )
    p_overview.paragraph_format.space_after = Pt(4)

    total_ghz, consumed_ghz, cpu_pct = cpu_infos
    total_mem, consumed_mem, mem_pct = memory_infos
    storage_prov, storage_cons, storage_pct = storage_infos

    donuts_png = render_cluster_donuts_png(
        float(cpu_pct[0]),
        float(consumed_ghz),
        float(total_ghz),
        float(mem_pct[0]),
        float(consumed_mem),
        float(total_mem),
        float(storage_pct[0]),
        float(storage_cons),
        float(storage_prov),
    )
    _add_image_bytes(doc, donuts_png, width_cm=16.8)

    cluster_kpi_df = pd.DataFrame(
        {
            "Ressource": ["pCPU", "pMemory", "vDatastore (gesamt im vCenter)"],
            "Verwendet": [f"{consumed_ghz} GHz", f"{consumed_mem} GiB", f"{storage_cons} TiB"],
            "Verfügbar / Zugewiesen": [
                f"{total_ghz} GHz verfügbar",
                f"{total_mem} GiB verfügbar",
                f"{storage_prov} TiB zugewiesen",
            ],
            "Auslastung": [
                f"{round(float(cpu_pct[0]), 2)} %",
                f"{round(float(mem_pct[0]), 2)} %",
                f"{round(float(storage_pct[0]), 2)} %",
            ],
        }
    )
    _add_dataframe_table(doc, cluster_kpi_df, col_widths_cm=[5.5, 3.8, 4.7, 3.0], right_align_last_col=True)

    # 2. vHosts Details
    _add_section_heading(doc, "2. vHosts Details", level=1)
    _add_section_heading(doc, "2.1 pCPU Details", level=2)
    _add_dataframe_table(doc, pCPU_df)

    _add_section_heading(doc, "2.2 pMemory Details", level=2)
    _add_dataframe_table(doc, memory_df)

    _add_section_heading(doc, "2.3 pHost Hardware Details", level=2)
    _add_dataframe_table(doc, hardware_df)

    # 3. VM Details & Top 10
    _add_section_heading(doc, "3. VM Details & Top-10 Verbraucher", level=1)
    vm_state_df = pd.DataFrame(
        {
            "VM Powerstate": ["VMs On (poweredOn)", "VMs Off (poweredOff)", "VMs Suspended", "VMs Total"],
            "Anzahl VMs": [str(vm_on_count), str(vm_off_count), str(vm_suspended_count), str(vm_total_count)],
        }
    )
    _add_dataframe_table(doc, vm_state_df)

    _add_section_heading(doc, "3.1 Top 10 VMs nach vCPU (On)", level=2)
    _add_dataframe_table(doc, top10_vcpu_df)

    _add_section_heading(doc, "3.2 Top 10 VMs nach vMemory (On)", level=2)
    _add_dataframe_table(doc, top10_vram_df)

    _add_section_heading(doc, "3.3 Top 10 VMs nach vStorage consumed", level=2)
    _add_dataframe_table(doc, top10_vstorage_df)

    # 4. VM Gastbetriebssystem Details
    _add_section_heading(doc, "4. VM Gastbetriebssystem Details", level=1)
    _add_info_box(
        doc,
        "Hinweis zur Erfassung der Gastbetriebssysteme",
        [
            "Das Auslesen der Gastbetriebssysteme basiert entweder auf der Konfigurationsdatei (.vmx) oder auf "
            "den installierten VMware Tools. VMware Tools liefern genauere Angaben, setzen aber eine aktive "
            "Installation in der jeweiligen VM voraus."
        ],
    )

    _add_section_heading(
        doc,
        f"4.1 Gastbetriebssysteme nach Konfigurationsdatei (Summe: {int(guest_os_config_df['Guest OS'].sum()) if not guest_os_config_df.empty else 0} VMs)",
        level=2,
    )
    _add_dataframe_table(doc, guest_os_config_df, col_widths_cm=[13.0, 4.0])

    _add_section_heading(
        doc,
        f"4.2 Gastbetriebssysteme nach VMware Tools (Summe: {int(guest_os_tools_df['Guest OS'].sum()) if not guest_os_tools_df.empty else 0} VMs)",
        level=2,
    )
    _add_dataframe_table(doc, guest_os_tools_df, col_widths_cm=[13.0, 4.0])

    # 5. vCPU Details
    _add_section_heading(doc, "5. vCPU Details", level=1)
    _add_dataframe_table(doc, vCPU_provisioned_df)
    cpu_labels, cpu_counts = _prepare_cpu_distribution(df_vCPU_filtered)
    if cpu_labels:
        cpu_bar_png = render_bar_chart_png(
            cpu_labels, cpu_counts, "vCPU-Verteilung pro VM", "CPUs / VM", "Anzahl VMs"
        )
        _add_image_bytes(doc, cpu_bar_png, width_cm=15.5)

    # 6. vMemory Details
    _add_section_heading(doc, "6. vMemory Details", level=1)
    _add_dataframe_table(doc, vRAM_provisioned_df)
    mem_labels, mem_counts = _prepare_memory_distribution(df_vMemory_filtered)
    if mem_labels:
        mem_bar_png = render_bar_chart_png(
            mem_labels, mem_counts, "vMemory-Verteilung pro VM", "vMemory GiB / VM", "Anzahl VMs"
        )
        _add_image_bytes(doc, mem_bar_png, width_cm=15.5)

    # 7. vStorage Details
    _add_section_heading(doc, "7. vStorage Details", level=1)

    _add_section_heading(doc, "7.1 vDatastore Auswertung", level=2)
    _add_dataframe_table(doc, vDataStore_df)
    p_ds_note = doc.add_paragraph(
        "Hinweis: vDatastore enthält sämtliche Datastores im vCenter (ohne Cluster-Filterung). "
        "Durch lokale Datastores oder Backup-Storage kann die Gesamtkapazität höher ausfallen als für den reinen VM-Workload erforderlich."
    )
    p_ds_note.runs[0].font.size = Pt(9)
    p_ds_note.runs[0].font.color.rgb = COLOR_MUTED_RGB

    _add_section_heading(doc, "7.2 vInfo Storage Auswertung", level=2)
    _add_dataframe_table(doc, vInfo_df)

    _add_section_heading(doc, "7.3 vPartition Auswertung", level=2)
    _add_dataframe_table(doc, vPartition_df)

    _add_section_heading(doc, "7.4 vDisk Auswertung & Größenverteilung", level=2)
    _add_dataframe_table(doc, vDisk_df)
    vdisk_labels, vdisk_counts = _prepare_vdisk_distribution(df_vDisk_filtered)
    vdisk_bar_png = render_bar_chart_png(
        vdisk_labels, vdisk_counts, "vDisk Größenverteilung", "vDisk Capacity", "Anzahl vDisks"
    )
    _add_image_bytes(doc, vdisk_bar_png, width_cm=15.5)

    _add_section_heading(doc, "7.5 Kombinierte VM Storage Auswertung (vPartition + vDisk Fallback)", level=2)
    _add_info_box(
        doc,
        "Berechnungsmethodik VM Storage",
        [
            "Primär werden die vPartition-Daten herangezogen. Für VMs ohne vPartition-Einträge (z. B. fehlende Guest Tools) "
            "wird auf die vDisk-Daten zurückgegriffen: Bei 'Provisioned' werden 100 % der vDisk-Kapazität angesetzt, "
            "bei 'Consumed' 80 % der vDisk-Kapazität."
        ],
    )
    _add_dataframe_table(doc, vm_storage_df)

    prov_tib = _parse_tib(vm_storage_df.iloc[8]["Werte"])
    cons_tib = _parse_tib(vm_storage_df.iloc[5]["Werte"])
    storage_comp_png = render_vm_storage_comparison_png(prov_tib, cons_tib)
    _add_image_bytes(doc, storage_comp_png, width_cm=14.5)

    # 8. Sizing-Eckdaten & Ergebnisse
    _add_section_heading(doc, "8. Sizing-Eckdaten (Konfiguration & Ergebnis)", level=1)
    sizing_df = pd.DataFrame(
        {
            "Dimension": ["vCPU Sizing", "vMemory (vRAM) Sizing", "vStorage Sizing"],
            "Gewählte Berechnungsgrundlage": [
                sizing_settings_and_results["vCPU_base_option"],
                sizing_settings_and_results["vRAM_base_option"],
                sizing_settings_and_results["vStorage_base_option"],
            ],
            "Wachstum": [
                f"{sizing_settings_and_results['vCPU_growth_pct']} %",
                f"{sizing_settings_and_results['vRAM_growth_pct']} %",
                f"{sizing_settings_and_results['vStorage_growth_pct']} %",
            ],
            "Ausgangswert": [
                f"{sizing_settings_and_results['vCPU_basis']} vCPUs",
                f"{sizing_settings_and_results['vRAM_basis']} GiB",
                f"{sizing_settings_and_results['vStorage_basis']} TiB",
            ],
            "Zuwachs (Delta)": [
                f"+{sizing_settings_and_results['vCPU_growth']} vCPUs",
                f"+{sizing_settings_and_results['vRAM_growth']} GiB",
                f"+{sizing_settings_and_results['vStorage_growth']} TiB",
            ],
            "Endwert (Ziel-Sizing)": [
                f"{sizing_settings_and_results['vCPU_final']} vCPUs",
                f"{sizing_settings_and_results['vRAM_final']} GiB",
                f"{sizing_settings_and_results['vStorage_final']} TiB",
            ],
        }
    )
    _add_dataframe_table(
        doc,
        sizing_df,
        col_widths_cm=[2.8, 5.2, 1.8, 2.4, 2.3, 2.5],
        right_align_last_col=True,
    )

    p_sizing_note = doc.add_paragraph(
        "Hinweis: Die mit * markierten Grundlagen stellen die jeweilige Standard-Empfehlung für vCPU, vRAM und vStorage dar."
    )
    p_sizing_note.runs[0].italic = True
    p_sizing_note.runs[0].font.size = Pt(9)
    p_sizing_note.runs[0].font.color.rgb = COLOR_MUTED_RGB

    output_buffer = BytesIO()
    doc.save(output_buffer)
    return output_buffer.getvalue()