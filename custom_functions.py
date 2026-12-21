from io import BytesIO
from pathlib import Path
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from PIL import Image

######################
# Paths & Assets
######################
BASE_DIR = Path(__file__).resolve().parent


def _get_background_image():
    """Lädt das Wasserzeichen-Hintergrundbild für Plotly-Diagramme robust über BASE_DIR."""
    img_path = BASE_DIR / "images" / "nutanix-x.png"
    if img_path.exists():
        return dict(
            source=Image.open(img_path),
            xref="paper",
            yref="paper",
            x=0.5,
            y=0.5,
            sizex=0.95,
            sizey=0.95,
            xanchor="center",
            yanchor="middle",
            opacity=0.04,
            layer="below",
            sizing="contain",
        )
    return None


def _apply_background_image(fig):
    """Fügt einer Plotly-Figur das Hintergrundbild hinzu, sofern die Datei vorhanden ist."""
    bg = _get_background_image()
    if bg is not None:
        fig.add_layout_image(bg)
    return fig


def local_css(file_name: str) -> str:
    """Liest eine lokale CSS-Datei relativ zum Projektverzeichnis ein."""
    css_path = BASE_DIR / file_name
    if not css_path.exists():
        css_path = Path(file_name)
    with open(css_path, encoding="utf-8") as f:
        return f.read()


def df_to_styled_html(df: pd.DataFrame) -> str:
    """Rendert einen DataFrame als saubere, scrollfreie HTML-Tabelle mit Corporate-CSS-Klasse."""
    return df.to_html(index=False, classes="rv-table", border=0, escape=True)


######################
# Helper Functions for Robust Parsing
######################
def _normalize_col_name(col_name) -> str:
    """Normalisiert Spaltennamen (Trimming & Vereinheitlichung mehrfacher Leerzeichen)."""
    return " ".join(str(col_name).strip().split())


def _parse_sheet_robust(
    excel_file: pd.ExcelFile,
    sheet_aliases: list[str],
    required_cols: list[str],
    optional_cols: list[str] | None = None,
    numeric_cols: list[str] | None = None,
) -> pd.DataFrame:
    """
    Liest ein Arbeitsblatt tolerant gegenüber leichten Abweichungen bei Tab- und Spaltennamen ein
    und liefert bei fehlenden Pflichtspalten eine präzise Fehlermeldung mit vorhandenen Spalten.
    """
    optional_cols = optional_cols or []
    numeric_cols = numeric_cols or []

    available_sheets_map = {s.strip().lower(): s for s in excel_file.sheet_names}
    target_sheet = None
    for alias in sheet_aliases:
        if alias.strip().lower() in available_sheets_map:
            target_sheet = available_sheets_map[alias.strip().lower()]
            break

    if target_sheet is None:
        raise ValueError(
            f"Tab '{sheet_aliases[0]}' wurde in der Excel-Datei nicht gefunden. "
            f"Vorhandene Tabs: {', '.join(excel_file.sheet_names)}"
        )

    # Header-Zeile prüfen, um aussagekräftige Fehlermeldungen zu ermöglichen
    header_df = excel_file.parse(target_sheet, nrows=0)
    raw_columns = [str(c) for c in header_df.columns]
    norm_to_canonical = {}
    for req in required_cols + optional_cols:
        norm_to_canonical[_normalize_col_name(req).lower()] = req

    available_norm_map = {_normalize_col_name(c).lower(): c for c in raw_columns}
    missing_required = [
        req for req in required_cols if _normalize_col_name(req).lower() not in available_norm_map
    ]
    if missing_required:
        raise ValueError(
            f"Im Tab '{target_sheet}' fehlen folgende Pflichtspalten: {', '.join(missing_required)}. "
            f"Gefundene Spalten im Tab '{target_sheet}': {', '.join(raw_columns)}"
        )

    allowed_norm_names = set(norm_to_canonical.keys())
    df_sheet = excel_file.parse(
        target_sheet,
        usecols=lambda c: _normalize_col_name(c).lower() in allowed_norm_names,
    )

    # Spalten exakt auf die erwarteten Standardnamen mappen
    rename_map = {
        col: norm_to_canonical[_normalize_col_name(col).lower()]
        for col in df_sheet.columns
        if _normalize_col_name(col).lower() in norm_to_canonical
    }
    df_sheet = df_sheet.rename(columns=rename_map).copy()

    # Numerische Pflichtspalten sicher in Float/Numeric überführen (verhindert Pandas 2.x/3.x Dtype-Fehler)
    for num_col in numeric_cols:
        if num_col in df_sheet.columns:
            df_sheet[num_col] = pd.to_numeric(df_sheet[num_col], errors="coerce")

    return df_sheet


def _normalize_thin_bool(series: pd.Series) -> pd.Series:
    """Normalisiert die 'Thin'-Spalte aus RVTools zuverlässig auf boolesche Werte (True/False)."""
    if pd.api.types.is_bool_dtype(series):
        return series.fillna(False)
    return (
        series.astype(str)
        .str.strip()
        .str.lower()
        .isin(["true", "1", "yes", "ja", "wahr"])
    )


def _normalize_cluster_col(df: pd.DataFrame) -> pd.DataFrame:
    """Ersetzt leere/fehlende Cluster-Einträge sauber durch '[Standalone Hosts]'."""
    df_out = df.copy()
    cluster_series = df_out["Cluster"].astype("object")
    empty_mask = cluster_series.isna() | (cluster_series.astype(str).str.strip() == "")
    df_out["Cluster"] = cluster_series.where(~empty_mask, "[Standalone Hosts]").astype(str).str.strip()
    return df_out


def check_standalone_hosts(df_vHosts: pd.DataFrame) -> tuple[bool, list[tuple[str, int]]]:
    """
    Prüft, ob Standalone-Hosts (ohne Cluster-Zuordnung) vorhanden sind.

    Args:
        df_vHosts: DataFrame mit vHost-Daten (ORIGINAL, vor fillna/Normalisierung)

    Returns:
        tuple: (has_standalone_hosts: bool, standalone_hosts_info: list of tuples)
               Liste enthält (Hostname, VM-Anzahl) für jeden Standalone-Host
    """
    cluster_series = df_vHosts["Cluster"]
    standalone_mask = cluster_series.isna() | (cluster_series.astype(str).str.strip() == "")

    if standalone_mask.any():
        host_col = "Host" if "Host" in df_vHosts.columns else None
        standalone_subset = df_vHosts.loc[standalone_mask].copy()
        standalone_info = []
        for idx, row in standalone_subset.iterrows():
            host_name = str(row[host_col]).strip() if host_col and pd.notna(row[host_col]) else f"Host #{idx + 1}"
            vm_val = pd.to_numeric(row.get("# VMs", 0), errors="coerce")
            vm_count = int(vm_val) if pd.notna(vm_val) else 0
            standalone_info.append((host_name, vm_count))
        return True, standalone_info

    return False, []


######################
# Cached Excel Import
######################
@st.cache_data(show_spinner=False)
def _load_excel_bytes(file_bytes: bytes):
    """Gecachter Excel-Import auf Basis der Datei-Bytes."""
    excel_file = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")

    vInfo_cols = [
        "VM",
        "Powerstate",
        "CPUs",
        "Memory",
        "Provisioned MiB",
        "In Use MiB",
        "Datacenter",
        "Cluster",
        "Host",
        "OS according to the configuration file",
        "OS according to the VMware Tools",
        "VM ID",
    ]
    vCPU_cols = ["VM", "Powerstate", "CPUs", "Cluster", "VM ID"]
    vMemory_cols = ["VM", "Powerstate", "Size MiB", "Cluster", "VM ID"]
    vDisk_cols = ["Powerstate", "Capacity MiB", "Thin", "Cluster", "VM ID"]
    vPartition_cols = ["Powerstate", "Capacity MiB", "Consumed MiB", "Cluster", "VM ID"]
    vHosts_cols = [
        "Cluster",
        "Speed",
        "# CPU",
        "Cores per CPU",
        "# Cores",
        "CPU usage %",
        "# Memory",
        "Memory usage %",
        "# VMs",
    ]
    vDatastore_cols = ["Capacity MiB", "Provisioned MiB", "In Use MiB", "Object ID"]

    df_vInfo = _parse_sheet_robust(
        excel_file,
        ["vInfo"],
        vInfo_cols,
        numeric_cols=["CPUs", "Memory", "Provisioned MiB", "In Use MiB"],
    )
    df_vCPU = _parse_sheet_robust(
        excel_file,
        ["vCPU"],
        vCPU_cols,
        numeric_cols=["CPUs"],
    )
    df_vMemory = _parse_sheet_robust(
        excel_file,
        ["vMemory"],
        vMemory_cols,
        numeric_cols=["Size MiB"],
    )
    df_vDisk = _parse_sheet_robust(
        excel_file,
        ["vDisk"],
        vDisk_cols,
        numeric_cols=["Capacity MiB"],
    )
    df_vPartition = _parse_sheet_robust(
        excel_file,
        ["vPartition"],
        vPartition_cols,
        numeric_cols=["Capacity MiB", "Consumed MiB"],
    )
    df_vHosts = _parse_sheet_robust(
        excel_file,
        ["vHost", "vHosts"],
        vHosts_cols,
        optional_cols=["Host"],
        numeric_cols=["Speed", "# CPU", "Cores per CPU", "# Cores", "CPU usage %", "# Memory", "Memory usage %", "# VMs"],
    )
    df_vDataStore = _parse_sheet_robust(
        excel_file,
        ["vDatastore"],
        vDatastore_cols,
        numeric_cols=["Capacity MiB", "Provisioned MiB", "In Use MiB"],
    )

    # Standalone-Hosts vor der Cluster-Normalisierung prüfen
    has_standalone, standalone_info = check_standalone_hosts(df_vHosts)

    # Boolean-Normalisierung für Thin-Provisioning
    df_vDisk["Thin"] = _normalize_thin_bool(df_vDisk["Thin"])

    # Powerstate-Strings trimmen, damit Queries zuverlässig greifen
    for df_tmp in (df_vInfo, df_vCPU, df_vMemory, df_vDisk, df_vPartition):
        df_tmp["Powerstate"] = df_tmp["Powerstate"].fillna("").astype(str).str.strip()

    # Leere Cluster-Einträge auf '[Standalone Hosts]' normalisieren
    df_vHosts = _normalize_cluster_col(df_vHosts)
    df_vInfo = _normalize_cluster_col(df_vInfo)
    df_vCPU = _normalize_cluster_col(df_vCPU)
    df_vMemory = _normalize_cluster_col(df_vMemory)
    df_vDisk = _normalize_cluster_col(df_vDisk)
    df_vPartition = _normalize_cluster_col(df_vPartition)

    return (
        df_vInfo,
        df_vCPU,
        df_vMemory,
        df_vDisk,
        df_vPartition,
        df_vHosts,
        df_vDataStore,
        has_standalone,
        standalone_info,
    )


def get_data_from_excel(uploaded_file):
    """
    Liest die hochgeladene RVTools-Excel-Datei gecacht ein und gibt die 7 DataFrames zurück.
    Für den Standalone-Check steht zusätzlich `get_data_and_standalone_from_excel` bereit.
    """
    file_bytes = uploaded_file.getvalue()
    (
        df_vInfo,
        df_vCPU,
        df_vMemory,
        df_vDisk,
        df_vPartition,
        df_vHosts,
        df_vDataStore,
        _,
        _,
    ) = _load_excel_bytes(file_bytes)
    return df_vInfo, df_vCPU, df_vMemory, df_vDisk, df_vPartition, df_vHosts, df_vDataStore


def get_data_and_standalone_from_excel(uploaded_file):
    """
    Liest alle 7 RVTools-DataFrames sowie das Standalone-Host-Ergebnis in einem einzigen
    gecachten Durchlauf aus.
    """
    file_bytes = uploaded_file.getvalue()
    return _load_excel_bytes(file_bytes)


######################
# Cluster KPI & Donut Functions
######################
def generate_donut_charts(usage_percentage):
    used_pct = float(usage_percentage[0]) if pd.notna(usage_percentage[0]) else 0.0
    used_clamped = min(max(used_pct, 0.0), 100.0)
    free_clamped = max(100.0 - used_clamped, 0.0)

    donut_chart = go.Figure(
        data=go.Pie(
            values=[used_clamped, free_clamped],
            hole=0.9,
            marker_colors=["#034EA2", "#BBE3F3"],
            sort=False,
            textinfo="none",
            hoverinfo="skip",
        )
    )
    donut_chart.add_annotation(
        x=0.5,
        y=0.5,
        text=f"{round(used_pct, 2)} %",
        font=dict(size=20, family="Arial Black", color="black"),
        showarrow=False,
    )
    donut_chart.update(layout_showlegend=False)
    donut_chart.update_layout(margin=dict(l=10, r=10, t=10, b=10, pad=4), autosize=True, height=150)
    donut_chart_config = {"staticPlot": True}

    return donut_chart, donut_chart_config


def generate_CPU_infos(df_vHosts_filtered: pd.DataFrame):
    cores = df_vHosts_filtered["# Cores"].fillna(0)
    speed = df_vHosts_filtered["Speed"].fillna(0)
    cpu_usage = df_vHosts_filtered["CPU usage %"].fillna(0)

    total_ghz = (cores * speed) / 1000.0
    consumed_ghz = (cores * speed * (cpu_usage / 100.0)) / 1000.0
    total_sum = float(total_ghz.sum())
    consumed_sum = float(consumed_ghz.sum())

    cpu_percentage_temp = (consumed_sum / total_sum * 100.0) if total_sum > 0 else 0.0
    cpu_percentage = [cpu_percentage_temp, max(100.0 - cpu_percentage_temp, 0.0)]

    return round(total_sum, 2), round(consumed_sum, 2), cpu_percentage


def generate_Memory_infos(df_vHosts_filtered: pd.DataFrame):
    mem = df_vHosts_filtered["# Memory"].fillna(0)
    mem_usage = df_vHosts_filtered["Memory usage %"].fillna(0)

    total_memory = mem / 1024.0
    consumed_memory = (mem * (mem_usage / 100.0)) / 1024.0
    mean_val = df_vHosts_filtered["Memory usage %"].mean()
    memory_percentage_temp = float(mean_val) if pd.notna(mean_val) else 0.0
    memory_percentage = [memory_percentage_temp, max(100.0 - memory_percentage_temp, 0.0)]

    return round(float(total_memory.sum()), 2), round(float(consumed_memory.sum()), 2), memory_percentage


def generate_Storage_infos(df_vDataStore: pd.DataFrame):
    storage_consumed = float(df_vDataStore["In Use MiB"].fillna(0).sum()) / 1048576.0
    storage_provisioned = float(df_vDataStore["Provisioned MiB"].fillna(0).sum()) / 1048576.0

    storage_percentage_temp = (
        (storage_consumed / storage_provisioned) * 100.0 if storage_provisioned > 0 else 0.0
    )
    storage_percentage = [storage_percentage_temp, max(100.0 - storage_percentage_temp, 0.0)]

    return round(storage_provisioned, 2), round(storage_consumed, 2), storage_percentage


######################
# Table & Overview Generators
######################
def _safe_round_str(val, decimals: int = 2, suffix: str = "", na_rep: str = "nicht vorhanden") -> str:
    if val is None or pd.isna(val):
        return na_rep
    if decimals == 0:
        return f"{int(round(float(val)))}{suffix}"
    return f"{float(val):.{decimals}f}{suffix}"


def generate_vHosts_overview_df(df_vHosts_filtered: pd.DataFrame):
    cores = df_vHosts_filtered["# Cores"].fillna(0)
    speed = df_vHosts_filtered["Speed"].fillna(0)
    cpu_usage = df_vHosts_filtered["CPU usage %"].fillna(0)
    mem = df_vHosts_filtered["# Memory"].fillna(0)
    mem_usage = df_vHosts_filtered["Memory usage %"].fillna(0)

    # pCPU Details
    consumed_ghz = f"{round(((cores * speed * (cpu_usage / 100.0)) / 1000.0).sum(), 2)} Ghz"
    total_ghz = f"{round(((cores * speed) / 1000.0).sum(), 2)} Ghz"
    max_core_amount = str(round(float(cores.max()), 2)) if len(cores) > 0 else "0"
    max_frequency_amount = f"{round(float(speed.max()) / 1000.0, 2)} Ghz" if len(speed) > 0 else "0 Ghz"
    average_frequency_amount = f"{round(float(speed.mean()) / 1000.0, 2)} Ghz" if len(speed) > 0 else "0 Ghz"
    max_usage_amount = f"{round(float(cpu_usage.max()), 2)} %" if len(cpu_usage) > 0 else "0 %"
    average_usage_amount = f"{round(float(cpu_usage.mean()), 2)} %" if len(cpu_usage) > 0 else "0 %"

    pCPU_df = pd.DataFrame(
        {
            "Kennzahl": [
                "Ghz in Benutzung",
                "Total Ghz",
                "Max Core pro Host",
                "Max Taktrate / Prozessor",
                "Ø Taktrate / Prozessor",
                "Max CPU Nutzung",
                "Ø CPU Nutzung",
            ],
            "Werte": [
                consumed_ghz,
                total_ghz,
                max_core_amount,
                max_frequency_amount,
                average_frequency_amount,
                max_usage_amount,
                average_usage_amount,
            ],
        }
    )

    # pMemory Details
    consumed_memory = f"{round(((mem * (mem_usage / 100.0)) / 1024.0).sum(), 2)} GiB"
    total_memory = f"{round(float(mem.sum()) / 1024.0, 2)} GiB"
    max_pRAM_amount = f"{round(float(mem.max()) / 1024.0, 2)} GiB" if len(mem) > 0 else "0 GiB"
    max_pRAM_usage = f"{round(float(mem_usage.max()), 2)} %" if len(mem_usage) > 0 else "0 %"
    average_pRAM_usage = f"{round(float(mem_usage.mean()), 2)} %" if len(mem_usage) > 0 else "0 %"

    memory_df = pd.DataFrame(
        {
            "Kennzahl": [
                "pMemory in Benutzung",
                "Total pMemory",
                "Max pMemory pro Host",
                "Max pMemory Nutzung",
                "Ø pMemory Nutzung",
            ],
            "Werte": [
                consumed_memory,
                total_memory,
                max_pRAM_amount,
                max_pRAM_usage,
                average_pRAM_usage,
            ],
        }
    )

    # pHost Details
    vms_series = df_vHosts_filtered["# VMs"].fillna(0)
    host_amount = str(int(df_vHosts_filtered.shape[0]))
    sockets_amount = str(int(round(float(df_vHosts_filtered["# CPU"].fillna(0).sum()))))
    cores_amount = str(int(round(float(cores.sum()))))
    max_vm_host = str(int(round(float(vms_series.max())))) if len(vms_series) > 0 else "0"
    average_vm_host = str(round(float(vms_series.mean()), 2)) if len(vms_series) > 0 else "0"

    hardware_df = pd.DataFrame(
        {
            "Kennzahl": [
                "Anzahl Hosts",
                "Anzahl pSockets",
                "Anzahl pCores",
                "Max VM pro Host (On)",
                "Ø VM pro Host (On)",
            ],
            "Werte": [
                host_amount,
                sockets_amount,
                cores_amount,
                max_vm_host,
                average_vm_host,
            ],
        }
    )

    return pCPU_df, memory_df, hardware_df


def generate_top10_vCPU_VMs_df(df_vInfo_filtered_vm_on: pd.DataFrame) -> pd.DataFrame:
    df_sub = df_vInfo_filtered_vm_on[["VM", "CPUs"]].copy()
    df_sub["CPUs"] = pd.to_numeric(df_sub["CPUs"], errors="coerce").fillna(0)
    top_vms = df_sub.nlargest(10, "CPUs").copy()
    top_vms["CPUs"] = top_vms["CPUs"].round(0).astype(int)
    return top_vms.reset_index(drop=True)


def generate_top10_vMemory_VMs_df(df_vInfo_filtered_vm_on: pd.DataFrame) -> pd.DataFrame:
    df_sub = df_vInfo_filtered_vm_on[["VM", "Memory"]].copy()
    df_sub["Memory"] = pd.to_numeric(df_sub["Memory"], errors="coerce").fillna(0.0)
    top_vms = df_sub.nlargest(10, "Memory").copy()
    top_vms["Memory (GiB)"] = (top_vms["Memory"] / 1024.0).map(lambda x: f"{x:.0f}")
    return top_vms[["VM", "Memory (GiB)"]].reset_index(drop=True)


def generate_top10_vStorage_consumed_VMs_df(df_vmList_filtered: pd.DataFrame) -> pd.DataFrame:
    df_sub = df_vmList_filtered[["VM", "In Use MiB"]].copy()
    df_sub["In Use MiB"] = pd.to_numeric(df_sub["In Use MiB"], errors="coerce").fillna(0.0)
    top_vms = df_sub.nlargest(10, "In Use MiB").copy()
    top_vms["In Use (TiB)"] = (top_vms["In Use MiB"] / 1048576.0).map(lambda x: f"{x:.2f}")
    return top_vms[["VM", "In Use (TiB)"]].reset_index(drop=True)


def generate_guest_os_df(df_vInfo_filtered: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    config_counts = df_vInfo_filtered["OS according to the configuration file"].value_counts(dropna=True)
    guest_os_df_config = config_counts.reset_index()
    guest_os_df_config.columns = ["Gastbetriebssystem", "Guest OS"]

    tools_counts = df_vInfo_filtered["OS according to the VMware Tools"].value_counts(dropna=True)
    guest_os_df_tools = tools_counts.reset_index()
    guest_os_df_tools.columns = ["Gastbetriebssystem", "Guest OS"]

    return guest_os_df_config, guest_os_df_tools


def generate_vRAM_overview_df(df_vMemory_filtered: pd.DataFrame) -> pd.DataFrame:
    df_on = df_vMemory_filtered[df_vMemory_filtered["Powerstate"] == "poweredOn"]
    df_off = df_vMemory_filtered[df_vMemory_filtered["Powerstate"] == "poweredOff"]
    df_suspended = df_vMemory_filtered[df_vMemory_filtered["Powerstate"] == "suspended"]

    vRAM_provisioned_on = float(df_on["Size MiB"].fillna(0).sum()) / 1024.0
    vRAM_provisioned_off = float(df_off["Size MiB"].fillna(0).sum()) / 1024.0
    vRAM_provisioned_suspended = float(df_suspended["Size MiB"].fillna(0).sum()) / 1024.0
    vRAM_provisioned_total = float(df_vMemory_filtered["Size MiB"].fillna(0).sum()) / 1024.0
    vRAM_provisioned_max_on = (float(df_on["Size MiB"].max()) / 1024.0) if not df_on.empty else np.nan
    vRAM_provisioned_average_on = (float(df_on["Size MiB"].mean()) / 1024.0) if not df_on.empty else np.nan

    raw_values = [
        vRAM_provisioned_on,
        vRAM_provisioned_off,
        vRAM_provisioned_suspended,
        vRAM_provisioned_total,
        vRAM_provisioned_max_on,
        vRAM_provisioned_average_on,
    ]

    vRAM_provisioned_df = pd.DataFrame(
        {
            "Kennzahl": [
                "vMemory - On",
                "vMemory - Off",
                "vMemory - Suspended",
                "vMemory - Total",
                "Max vMemory pro VM (On)",
                "Ø vMemory pro VM (On)",
            ],
            "GiB": [_safe_round_str(v, decimals=2, na_rep="nicht vorhanden") for v in raw_values],
        }
    )
    # Speichere numerische Rohwerte für exakte Sizing-Berechnungen in DataFrame.attrs
    vRAM_provisioned_df.attrs["raw_values"] = raw_values
    return vRAM_provisioned_df


def generate_vCPU_overview_df(df_vCPU_filtered: pd.DataFrame, df_vHosts_filtered: pd.DataFrame) -> pd.DataFrame:
    df_on = df_vCPU_filtered[df_vCPU_filtered["Powerstate"] == "poweredOn"]
    df_off = df_vCPU_filtered[df_vCPU_filtered["Powerstate"] == "poweredOff"]
    df_suspended = df_vCPU_filtered[df_vCPU_filtered["Powerstate"] == "suspended"]

    vCPU_provisioned_on = float(df_on["CPUs"].fillna(0).sum())
    vCPU_provisioned_off = float(df_off["CPUs"].fillna(0).sum())
    vCPU_provisioned_suspended = float(df_suspended["CPUs"].fillna(0).sum())
    vCPU_provisioned_total = float(df_vCPU_filtered["CPUs"].fillna(0).sum())
    vCPU_provisioned_max_on = float(df_on["CPUs"].max()) if not df_on.empty else np.nan
    vCPU_provisioned_average_on = float(df_on["CPUs"].mean()) if not df_on.empty else np.nan

    total_cores = float(df_vHosts_filtered["# Cores"].fillna(0).sum())
    host_count = df_vHosts_filtered.shape[0]

    vCPU_provisioned_core_on = (vCPU_provisioned_on / total_cores) if total_cores > 0 else 0.0
    vCPU_provisioned_core_total = (vCPU_provisioned_total / total_cores) if total_cores > 0 else 0.0

    if host_count > 1 and total_cores > 0:
        n_1_cores = (total_cores / host_count) * (host_count - 1)
        vCPU_provisioned_core_on_n_1 = vCPU_provisioned_on / n_1_cores
        vCPU_provisioned_core_total_n_1 = vCPU_provisioned_total / n_1_cores
    else:
        vCPU_provisioned_core_on_n_1 = 0.0
        vCPU_provisioned_core_total_n_1 = 0.0

    raw_values = [
        vCPU_provisioned_on,
        vCPU_provisioned_off,
        vCPU_provisioned_suspended,
        vCPU_provisioned_total,
        vCPU_provisioned_max_on,
        vCPU_provisioned_average_on,
        vCPU_provisioned_core_on,
        vCPU_provisioned_core_on_n_1,
        vCPU_provisioned_core_total,
        vCPU_provisioned_core_total_n_1,
    ]

    vCPU_provisioned_df = pd.DataFrame(
        {
            "Kennzahl": [
                "vCPU - On",
                "vCPU - Off",
                "vCPU - Suspended",
                "vCPU - Total",
                "Max vCPU pro VM (On)",
                "Ø vCPU pro VM (On)",
                "vCPU pro Core (On)",
                "vCPU pro Core bei N-1 (On)",
                "vCPU pro Core (Total)",
                "vCPU pro Core bei N-1 (Total)",
            ],
            "vCPUs": [_safe_round_str(v, decimals=2, na_rep="nicht vorhanden") for v in raw_values],
        }
    )
    vCPU_provisioned_df.attrs["raw_values"] = raw_values
    return vCPU_provisioned_df


def generate_vStorage_overview_df(
    df_vDisk_filtered: pd.DataFrame,
    df_vPartition_filtered: pd.DataFrame,
    df_vDataStore: pd.DataFrame,
    df_vInfo_filtered: pd.DataFrame,
):
    ########################
    ## vPartition Auswertung
    ########################
    df_vPart_on = df_vPartition_filtered[df_vPartition_filtered["Powerstate"] == "poweredOn"]
    df_vPart_off = df_vPartition_filtered[
        df_vPartition_filtered["Powerstate"].isin(["poweredOff", "suspended"])
    ]

    vPartition_amount_vms = str(df_vPartition_filtered["VM ID"].nunique())
    vPartition_amount_on = str(df_vPart_on.shape[0])
    vPartition_amount_off = str(df_vPart_off.shape[0])
    vPartition_amount_total = str(df_vPartition_filtered.shape[0])

    vPartition_capacity_on = f"{round(float(df_vPart_on['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vPartition_capacity_off = f"{round(float(df_vPart_off['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vPartition_capacity_total = f"{round(float(df_vPartition_filtered['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"

    vPartition_capacity_consumed_on = f"{round(float(df_vPart_on['Consumed MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vPartition_capacity_consumed_off = f"{round(float(df_vPart_off['Consumed MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vPartition_capacity_consumed_total = f"{round(float(df_vPartition_filtered['Consumed MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"

    vPartition_df = pd.DataFrame(
        {
            "Kennzahl": [
                "Anzahl VMs mit vPartitions",
                "Anzahl vPartition (On)",
                "Anzahl vPartition (Off/Suspended)",
                "Anzahl vPartition (Total)",
                "Capacity consumed (On)",
                "Capacity consumed (Off/Suspended)",
                "Capacity consumed (Total)",
                "Capacity provisioned (On)",
                "Capacity provisioned (Off/Suspended)",
                "Capacity provisioned (Total)",
            ],
            "Werte": [
                vPartition_amount_vms,
                vPartition_amount_on,
                vPartition_amount_off,
                vPartition_amount_total,
                vPartition_capacity_consumed_on,
                vPartition_capacity_consumed_off,
                vPartition_capacity_consumed_total,
                vPartition_capacity_on,
                vPartition_capacity_off,
                vPartition_capacity_total,
            ],
        }
    )

    ########################
    ## vDisk Auswertung
    ########################
    df_vDisk_on = df_vDisk_filtered[df_vDisk_filtered["Powerstate"] == "poweredOn"]
    df_vDisk_off = df_vDisk_filtered[df_vDisk_filtered["Powerstate"].isin(["poweredOff", "suspended"])]

    df_vDisk_on_thin = df_vDisk_on[df_vDisk_on["Thin"] == True]  # noqa: E712
    df_vDisk_off_thin = df_vDisk_off[df_vDisk_off["Thin"] == True]  # noqa: E712
    df_vDisk_total_thin = df_vDisk_filtered[df_vDisk_filtered["Thin"] == True]  # noqa: E712

    vDisk_amount_vms = str(df_vDisk_filtered["VM ID"].nunique())
    vDisk_amount_on = f"{df_vDisk_on.shape[0]} ({df_vDisk_on_thin.shape[0]} Thin)"
    vDisk_amount_off = f"{df_vDisk_off.shape[0]} ({df_vDisk_off_thin.shape[0]} Thin)"
    vDisk_amount_total = f"{df_vDisk_filtered.shape[0]} ({df_vDisk_total_thin.shape[0]} Thin)"

    vDisk_capacity_on = f"{round(float(df_vDisk_on['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vDisk_capacity_off = f"{round(float(df_vDisk_off['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vDisk_capacity_total = f"{round(float(df_vDisk_filtered['Capacity MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"

    vDisk_df = pd.DataFrame(
        {
            "Kennzahl": [
                "Anzahl VMs mit vDisks",
                "Anzahl vDisk (On)",
                "Anzahl vDisk (Off/Suspended)",
                "Anzahl vDisk (Total)",
                "Capacity (On)",
                "Capacity (Off/Suspended)",
                "Capacity (Total)",
            ],
            "Werte": [
                vDisk_amount_vms,
                vDisk_amount_on,
                vDisk_amount_off,
                vDisk_amount_total,
                vDisk_capacity_on,
                vDisk_capacity_off,
                vDisk_capacity_total,
            ],
        }
    )

    ########################
    ## vDataStore Auswertung
    ########################
    ds_cap_sum = float(df_vDataStore["Capacity MiB"].fillna(0).sum())
    ds_prov_sum = float(df_vDataStore["Provisioned MiB"].fillna(0).sum())
    ds_inuse_sum = float(df_vDataStore["In Use MiB"].fillna(0).sum())

    vDataStore_amount = str(df_vDataStore["Object ID"].nunique())
    vDataStore_capacity = f"{round(ds_cap_sum / 1048576.0, 2)} TiB"
    vDataStore_provisioned = f"{round(ds_prov_sum / 1048576.0, 2)} TiB"
    vDataStore_in_use = f"{round(ds_inuse_sum / 1048576.0, 2)} TiB"
    if ds_prov_sum > 0:
        vDataStore_free_percentage = f"{int((1 - round(ds_inuse_sum / ds_prov_sum, 2)) * 100)} %"
    else:
        vDataStore_free_percentage = "0 %"

    vDataStore_df = pd.DataFrame(
        {
            "Kennzahl": ["Anzahl vDatastores", "Capacity", "Provisioned", "In Use", "Free"],
            "Werte": [
                vDataStore_amount,
                vDataStore_capacity,
                vDataStore_provisioned,
                vDataStore_in_use,
                vDataStore_free_percentage,
            ],
        }
    )

    ########################
    ## VM Storage Auswertung
    ########################
    part_vm_ids = set(df_vPartition_filtered["VM ID"].dropna().unique())
    vDisks_not_in_vPartition = df_vDisk_filtered[~df_vDisk_filtered["VM ID"].isin(part_vm_ids)][
        ["Powerstate", "Capacity MiB", "VM ID"]
    ].copy()

    vDisk_missing_on = vDisks_not_in_vPartition[vDisks_not_in_vPartition["Powerstate"] == "poweredOn"]
    vDisk_missing_on_val = round(float(vDisk_missing_on["Capacity MiB"].fillna(0).sum()) / 1048576.0, 2)

    vDisk_missing_off = vDisks_not_in_vPartition[
        vDisks_not_in_vPartition["Powerstate"].isin(["poweredOff", "suspended"])
    ]
    vDisk_missing_off_val = round(float(vDisk_missing_off["Capacity MiB"].fillna(0).sum()) / 1048576.0, 2)
    vDisk_missing_total_val = round(float(vDisks_not_in_vPartition["Capacity MiB"].fillna(0).sum()) / 1048576.0, 2)

    df_vInfo_on = df_vInfo_filtered[df_vInfo_filtered["Powerstate"] == "poweredOn"]
    df_vInfo_off = df_vInfo_filtered[df_vInfo_filtered["Powerstate"].isin(["poweredOff", "suspended"])]

    df_vInfo_amount_on = str(df_vInfo_on.shape[0])
    df_vInfo_amount_off = str(df_vInfo_off.shape[0])
    df_vInfo_amount_total = str(df_vInfo_filtered.shape[0])

    raw_vm_prov_on = round(
        (float(df_vPart_on["Capacity MiB"].fillna(0).sum()) / 1048576.0) + vDisk_missing_on_val, 2
    )
    raw_vm_prov_off = round(
        (float(df_vPart_off["Capacity MiB"].fillna(0).sum()) / 1048576.0) + vDisk_missing_off_val, 2
    )
    raw_vm_prov_total = round(
        (float(df_vPartition_filtered["Capacity MiB"].fillna(0).sum()) / 1048576.0) + vDisk_missing_total_val, 2
    )

    raw_vm_cons_on = round(
        (float(df_vPart_on["Consumed MiB"].fillna(0).sum()) / 1048576.0) + (vDisk_missing_on_val * 0.8), 2
    )
    raw_vm_cons_off = round(
        (float(df_vPart_off["Consumed MiB"].fillna(0).sum()) / 1048576.0) + (vDisk_missing_off_val * 0.8), 2
    )
    raw_vm_cons_total = round(
        (float(df_vPartition_filtered["Consumed MiB"].fillna(0).sum()) / 1048576.0)
        + (vDisk_missing_total_val * 0.8),
        2,
    )

    vm_storage_df = pd.DataFrame(
        {
            "VMs": [
                "Anzahl VMs (On)",
                "Anzahl VMs (Off/Suspended)",
                "Anzahl VMs (Total)",
                "VM Consumed Capacity (On)",
                "VM Consumed Capacity (Off/Suspended)",
                "VM Consumed Capacity (Total)",
                "VM Provisioned Capacity (On)",
                "VM Provisioned Capacity (Off/Suspended)",
                "VM Provisioned Capacity (Total)",
            ],
            "Werte": [
                df_vInfo_amount_on,
                df_vInfo_amount_off,
                df_vInfo_amount_total,
                f"{raw_vm_cons_on} TiB",
                f"{raw_vm_cons_off} TiB",
                f"{raw_vm_cons_total} TiB",
                f"{raw_vm_prov_on} TiB",
                f"{raw_vm_prov_off} TiB",
                f"{raw_vm_prov_total} TiB",
            ],
        }
    )

    ########################
    ## vInfo Auswertung
    ########################
    vInfo_capacity_consumed_on = f"{round(float(df_vInfo_on['In Use MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vInfo_capacity_consumed_off = f"{round(float(df_vInfo_off['In Use MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vInfo_capacity_consumed_total = f"{round(float(df_vInfo_filtered['In Use MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vInfo_capacity_on = f"{round(float(df_vInfo_on['Provisioned MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vInfo_capacity_off = f"{round(float(df_vInfo_off['Provisioned MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"
    vInfo_capacity_total = f"{round(float(df_vInfo_filtered['Provisioned MiB'].fillna(0).sum()) / 1048576.0, 2)} TiB"

    vInfo_df = pd.DataFrame(
        {
            "Kennzahl": [
                "Capacity Consumed (On)",
                "Capacity Consumed (Off/Suspended)",
                "Capacity Consumed (Total)",
                "Capacity provisioned (On)",
                "Capacity provisioned (Off/Suspended)",
                "Capacity provisioned (Total)",
            ],
            "Werte": [
                vInfo_capacity_consumed_on,
                vInfo_capacity_consumed_off,
                vInfo_capacity_consumed_total,
                vInfo_capacity_on,
                vInfo_capacity_off,
                vInfo_capacity_total,
            ],
        }
    )

    return vPartition_df, vDisk_df, vDataStore_df, vm_storage_df, vInfo_df


######################
# Plotly Chart Generators
######################
def _parse_tib_value(val_str: str) -> float:
    cleaned = str(val_str).replace("TiB", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def generate_vDisk_bar_chart(df_vDisk_filtered: pd.DataFrame):
    capacity_gib = pd.to_numeric(df_vDisk_filtered["Capacity MiB"], errors="coerce").fillna(0.0) / 1024.0
    bins = [0, 10.01, 100.01, 1024.01, 2048.01, 4096.01, 63488.01]
    labels = ["0 - 10 GB", ">10 - 100 GB", ">100 GB - 1 TB", ">1 TB - 2 TB", ">2 TB - 4TB", "> 4 TB"]

    binned = pd.cut(capacity_gib, bins=bins, labels=labels, include_lowest=True)
    vDisk_df = binned.value_counts(sort=False).reindex(labels, fill_value=0).reset_index()
    vDisk_df.columns = ["label", "counts"]

    bar_chart = px.bar(vDisk_df, x="label", y="counts")
    bar_chart.update_traces(
        marker_color="#034EA2",
        texttemplate="%{y}",
        textposition="outside",
        textfont_size=14,
        cliponaxis=False,
    )
    bar_chart.update_layout(
        margin=dict(l=10, r=10, t=20, b=10, pad=4),
        autosize=True,
        height=375,
        xaxis={"visible": True, "showticklabels": True, "title": "vDisk Capacity"},
        yaxis={"visible": True, "showticklabels": True, "title": "Anzahl vDisk"},
    )
    _apply_background_image(bar_chart)
    bar_chart_config = {"staticPlot": True}

    return bar_chart, bar_chart_config


def generate_vm_storage_chart(vm_storage_df: pd.DataFrame):
    vm_capacity_provisioned_overall = _parse_tib_value(vm_storage_df.iloc[8]["Werte"])
    vm_capacity_consumed_overall = _parse_tib_value(vm_storage_df.iloc[5]["Werte"])

    storage_df = pd.DataFrame(
        {
            "Type": ["Provisioned", "Consumed"],
            "Werte": [vm_capacity_provisioned_overall, vm_capacity_consumed_overall],
        }
    )

    storage_chart = px.funnel(storage_df, x="Type", y="Werte")
    storage_chart.update_layout(
        margin=dict(l=10, r=10, t=10, b=10, pad=4),
        autosize=True,
        height=295,
        xaxis={"visible": False, "showticklabels": True},
        yaxis={"visible": False, "showticklabels": False},
    )
    storage_chart.update_traces(
        marker_color=["#034EA2", "#B0D235"],
        texttemplate="<b>%{label}:</b><br> %{value} TiB",
        textposition="inside",
        textfont_size=18,
        cliponaxis=False,
    )
    _apply_background_image(storage_chart)
    storage_chart_config = {"staticPlot": True}

    return storage_chart, storage_chart_config


def generate_cpu_bar_chart(df_vCPU_filtered: pd.DataFrame):
    cpus_series = pd.to_numeric(df_vCPU_filtered["CPUs"], errors="coerce").dropna().astype(int)
    df_counts = cpus_series.groupby(cpus_series).size().reset_index(name="counts")
    df_counts.columns = ["CPUs", "counts"]
    df_counts = df_counts.sort_values("CPUs")
    df_counts["CPUs"] = df_counts["CPUs"].astype(str)

    bar_chart = px.bar(df_counts, x="CPUs", y="counts")
    bar_chart.update_traces(
        marker_color="#034EA2",
        texttemplate="%{y}",
        textposition="outside",
        textfont_size=14,
        cliponaxis=False,
    )
    bar_chart.update_layout(
        margin=dict(l=10, r=10, t=20, b=10, pad=4),
        autosize=True,
        height=375,
        xaxis={"visible": True, "showticklabels": True, "title": "CPUs / VM", "tickmode": "linear"},
        yaxis={"visible": True, "showticklabels": True, "title": "Anzahl VMs"},
    )
    _apply_background_image(bar_chart)
    bar_chart_config = {"staticPlot": True}

    return bar_chart, bar_chart_config


def generate_memory_bar_chart(df_vMemory_filtered: pd.DataFrame):
    mem_mib = pd.to_numeric(df_vMemory_filtered["Size MiB"], errors="coerce").dropna()
    df_counts = mem_mib.groupby(mem_mib).size().reset_index(name="counts")
    df_counts.columns = ["Size MiB", "counts"]
    df_counts = df_counts.sort_values("Size MiB")
    df_counts["Size GiB"] = (df_counts["Size MiB"] / 1024.0).astype(int).astype(str)

    bar_chart = px.bar(df_counts, x="Size GiB", y="counts")
    bar_chart.update_layout(
        margin=dict(l=10, r=10, t=20, b=10, pad=4),
        autosize=True,
        height=375,
        xaxis={"visible": True, "showticklabels": True, "title": "vMemory GiB / VM"},
        yaxis={"visible": True, "showticklabels": True, "title": "Anzahl VMs"},
    )
    bar_chart.update_traces(
        texttemplate="%{y}",
        textposition="outside",
        textfont_size=14,
        cliponaxis=False,
        marker_color="#034EA2",
    )
    _apply_background_image(bar_chart)
    bar_chart_config = {"staticPlot": True}

    return bar_chart, bar_chart_config


######################
# Sizing Calculation Callbacks
######################
def _extract_raw_metric(df_or_styler, row_idx: int) -> float:
    """Liest den ungerundeten numerischen Wert aus DataFrame.attrs oder direkt aus der Wertespalte."""
    if hasattr(df_or_styler, "data"):
        df_obj = df_or_styler.data
    else:
        df_obj = df_or_styler

    raw_list = getattr(df_obj, "attrs", {}).get("raw_values")
    if raw_list is not None and len(raw_list) > row_idx:
        val = raw_list[row_idx]
        return float(val) if pd.notna(val) else 0.0

    val_raw = df_obj.iloc[row_idx, 1]
    val_num = pd.to_numeric(val_raw, errors="coerce")
    return float(val_num) if pd.notna(val_num) else 0.0


def calculate_sizing_result_vCPU(vCPU_provisioned_df):
    selected = st.session_state.get("vCPU_selectbox", "vCPUs VMs - On *")
    if selected == "vCPUs VMs - On *":
        vCPU_value = _extract_raw_metric(vCPU_provisioned_df, 0)
    else:
        vCPU_value = _extract_raw_metric(vCPU_provisioned_df, 3)

    vCPU_value = int(np.ceil(vCPU_value))
    slider_pct = int(st.session_state.get("vCPU_slider", 10))
    vCPU_value_calc = int(np.ceil(vCPU_value * (1 + (slider_pct / 100.0))))

    st.session_state["vCPU_basis"] = str(vCPU_value)
    st.session_state["vCPU_final"] = str(vCPU_value_calc)
    st.session_state["vCPU_growth"] = str(vCPU_value_calc - vCPU_value)


def calculate_sizing_result_vRAM(vRAM_provisioned_df):
    selected = st.session_state.get("vRAM_selectbox", "vMemory VMs - On *")
    if selected == "vMemory VMs - On *":
        vRAM_value = _extract_raw_metric(vRAM_provisioned_df, 0)
    else:
        vRAM_value = _extract_raw_metric(vRAM_provisioned_df, 3)

    vRAM_value = round(vRAM_value, 2)
    slider_pct = int(st.session_state.get("vRAM_slider", 30))
    vRAM_value_calc = int(np.ceil(vRAM_value * (1 + (slider_pct / 100.0))))
    vRAM_value_diff = round(vRAM_value_calc - vRAM_value, 2)

    st.session_state["vRAM_basis"] = str(vRAM_value)
    st.session_state["vRAM_final"] = str(vRAM_value_calc)
    st.session_state["vRAM_growth"] = str(vRAM_value_diff)


def calculate_sizing_result_vStorage(vm_storage_df):
    selected = st.session_state.get(
        "vStorage_selectbox", "Consumed VM Storage - Total (On/Off/Suspended) *"
    )
    if selected == "Consumed VM Storage - Total (On/Off/Suspended) *":
        vStorage_value = _parse_tib_value(vm_storage_df.iloc[5]["Werte"])
    elif selected == "Consumed VM Storage - On":
        vStorage_value = _parse_tib_value(vm_storage_df.iloc[3]["Werte"])
    elif selected == "Provisioned VM Storage - Total (On/Off/Suspended)":
        vStorage_value = _parse_tib_value(vm_storage_df.iloc[8]["Werte"])
    else:
        vStorage_value = _parse_tib_value(vm_storage_df.iloc[6]["Werte"])

    vStorage_value = round(vStorage_value, 2)
    slider_pct = int(st.session_state.get("vStorage_slider", 20))
    vStorage_value_calc = int(np.ceil(vStorage_value * (1 + (slider_pct / 100.0))))
    vStorage_value_diff = round(vStorage_value_calc - vStorage_value, 2)

    st.session_state["vStorage_basis"] = str(vStorage_value)
    st.session_state["vStorage_final"] = str(vStorage_value_calc)
    st.session_state["vStorage_growth"] = str(vStorage_value_diff)