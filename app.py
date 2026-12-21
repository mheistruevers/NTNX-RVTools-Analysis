import base64
import warnings
from datetime import datetime
from pathlib import Path

import streamlit as st

import custom_functions
import word_export

######################
# Paths & Helpers
######################
BASE_DIR = Path(__file__).resolve().parent


def _resolve_asset_path(*relative_candidates: str) -> Path | None:
    """Sucht eine Asset-Datei robust über mehrere mögliche relative Pfade."""
    for rel in relative_candidates:
        candidate = BASE_DIR / rel
        if candidate.exists():
            return candidate
    return None


def _render_icon_html(filename: str) -> str:
    """Rendert ein lokales Icon als Base64-HTML-Tag (mit transparentem 1x1-Fallback, falls Datei fehlt)."""
    img_path = _resolve_asset_path(f"images/{filename}", filename)
    if img_path is not None:
        b64_data = base64.b64encode(img_path.read_bytes()).decode("utf-8")
    else:
        # Transparentes 1x1 PNG als Fallback (z. B. falls blank.png lokal fehlt)
        b64_data = (
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
        )
    return f'<div class="container"><img class="logo-img" src="data:image/png;base64,{b64_data}"></div>'


######################
# Page Config
######################
favicon_path = _resolve_asset_path("style/favicon.png", "favicon.png", "style/rvtools.ico", "rvtools.ico")
st.set_page_config(
    page_title="RVTools Analyse",
    page_icon=str(favicon_path) if favicon_path else "📊",
    layout="wide",
)

# Use CSS Modifications stored in CSS file
css_file_path = _resolve_asset_path("style/style.css", "style.css")
if css_file_path is not None:
    st.markdown(f"<style>{custom_functions.local_css(str(css_file_path))}</style>", unsafe_allow_html=True)

######################
# Initialize variables
######################
uploaded_file_valid = False
vCluster_selected = []
has_standalone = False
standalone_info = []
all_clusters_options = []
warnings.simplefilter("ignore")  # Ignore openpyxl Excel File Warning while reading (no default style)

######################
# Page sections
######################
header_section = st.container()
upload_filter_section = st.container()
analysis_section = st.container()
sizing_section = st.container()
export_section = st.container()

######################
# Page content
######################
with header_section:
    st.markdown("<h1 style='text-align: left; color:#034ea2;'>RVTools Analyse</h1>", unsafe_allow_html=True)
    st.markdown(
        "Ursprünglich initiiert von Martin Stenke & Michael Heistrüvers zur einfachen Analyse einer "
        "[**RVTools**](https://www.robware.net/rvtools/) Auswertung. "
        "Weiterentwickelt und gepflegt von [**Michael Heistrüvers**](https://www.linkedin.com/in/michael-heistruevers/) "
        "(Zuletzt aktualisiert: 21.12.2026)"
    )
    st.info(
        "***Disclaimer: Hierbei handelt es sich lediglich um ein Hobby Projekt - keine Garantie auf Vollständigkeit oder Korrektheit der Auswertung / Daten.***"
    )
    st.markdown("---")

with upload_filter_section:
    st.markdown("### **Upload & Filter**")
    column_upload, column_filter = st.columns(2)

    with column_upload:
        uploaded_file = st.file_uploader(
            label="Laden Sie Ihre Excel basierte RVTools Auswertung (> v4.1.2) hier hoch.",
            type=["xlsx"],
            help="Diesen Excel Export können Sie direkt aus RVTools als Excel Datei exportieren.",
        )

    if uploaded_file is not None:
        with column_filter:
            try:
                (
                    df_vInfo,
                    df_vCPU,
                    df_vMemory,
                    df_vDisk,
                    df_vPartition,
                    df_vHosts,
                    df_vDataStore,
                    has_standalone,
                    standalone_info,
                ) = custom_functions.get_data_and_standalone_from_excel(uploaded_file)

                if has_standalone:
                    st.info(
                        f"ℹ️ **Standalone-Hosts erkannt**: Es wurden {len(standalone_info)} Host(s) ohne Cluster-Zuordnung gefunden. "
                        f"Diese werden als '[Standalone Hosts]' gruppiert und in die Auswertung einbezogen."
                    )

                    with st.expander("📋 Details zu Standalone-Hosts anzeigen"):
                        st.markdown("**Folgende Hosts haben keine Cluster-Zuordnung:**")
                        for host, vm_count in standalone_info:
                            st.markdown(f"- **{host}** (VMs: {vm_count})")

                all_clusters_options = sorted(df_vHosts["Cluster"].unique())
                vCluster_selected = st.multiselect(
                    "vCluster selektieren:",
                    options=all_clusters_options,
                    default=all_clusters_options,
                )

                uploaded_file_valid = True
                st.success(
                    "Die RVTools Auswertung wurde erfolgreich hochgeladen. Filtern Sie bei Bedarf nach einzelnen Clustern."
                )

            except Exception as e:
                uploaded_file_valid = False
                analysis_section.error(
                    "##### FEHLER: Die hochgeladene RVTools Excel Datei konnte leider nicht ausgelesen werden. "
                    "Stellen Sie bitte sicher, dass mindestens RVTools in der Version v4.1.2 (05.04.2021) oder neuer "
                    "zum Einsatz kommt und die Excel Datei nicht manuell editiert wurde."
                )
                analysis_section.markdown("Für ein Auslesen werden folgende Tabs & Spalten benötigt:")
                analysis_section.markdown(
                    """
                    * ***vInfo***
                        * VM, Powerstate, CPUs, Memory, Provisioned MiB, In Use MiB, Datacenter, Cluster, Host, OS according to the configuration file, OS according to the VMware Tools, VM ID
                    * ***vCPU***
                        * VM, Powerstate, CPUs, Cluster, VM ID
                    * ***vMemory***
                        * VM, Powerstate, Size MiB, Cluster, VM ID
                    * ***vDisk***
                        * Powerstate, Capacity MiB, Thin, Cluster, VM ID
                    * ***vPartition***
                        * Powerstate, Capacity MiB, Consumed MiB, Cluster, VM ID
                    * ***vHost***
                        * Cluster, Speed, # CPU, Cores per CPU, # Cores, CPU usage %, # Memory, Memory usage %, # VMs
                    * ***vDatastore***
                        * Capacity MiB, Provisioned MiB, In Use MiB, Object ID
                    """
                )
                analysis_section.markdown("---")
                analysis_section.markdown("Im Folgenden die genaue Fehlermeldung für ein Troubleshooting:")
                analysis_section.exception(e)
                st.session_state[uploaded_file.name] = True

if uploaded_file is not None and uploaded_file_valid is True and len(vCluster_selected) != 0:
    # Filter DataFrames based on selected vClusters
    df_vHosts_filtered = df_vHosts[df_vHosts["Cluster"].isin(vCluster_selected)]
    df_vInfo_filtered = df_vInfo[df_vInfo["Cluster"].isin(vCluster_selected)]
    df_vCPU_filtered = df_vCPU[df_vCPU["Cluster"].isin(vCluster_selected)]
    df_vMemory_filtered = df_vMemory[df_vMemory["Cluster"].isin(vCluster_selected)]
    df_vDisk_filtered = df_vDisk[df_vDisk["Cluster"].isin(vCluster_selected)]
    df_vPartition_filtered = df_vPartition[df_vPartition["Cluster"].isin(vCluster_selected)]
    # vDatastore has no filled cluster name therefore no filter on Cluster level possible

    # Pre-calculate all dataframes & metrics (used both in UI expanders and in Word export)
    datacenter_count = int(df_vInfo_filtered["Datacenter"].nunique())
    cluster_count = int(df_vInfo_filtered["Cluster"].nunique())
    host_count = int(df_vInfo_filtered["Host"].nunique())
    vm_total_count = int(df_vInfo_filtered.shape[0])

    total_ghz, consumed_ghz, cpu_percentage = custom_functions.generate_CPU_infos(df_vHosts_filtered)
    total_memory, consumed_memory, memory_percentage = custom_functions.generate_Memory_infos(df_vHosts_filtered)
    storage_provisioned, storage_consumed, storage_percentage = custom_functions.generate_Storage_infos(df_vDataStore)

    pCPU_df, memory_df, hardware_df = custom_functions.generate_vHosts_overview_df(df_vHosts_filtered)

    df_vInfo_filtered_vm_on = df_vInfo_filtered[df_vInfo_filtered["Powerstate"] == "poweredOn"]
    df_vInfo_filtered_vm_off = df_vInfo_filtered[df_vInfo_filtered["Powerstate"] == "poweredOff"]
    df_vInfo_filtered_vm_suspended = df_vInfo_filtered[df_vInfo_filtered["Powerstate"] == "suspended"]

    vm_on_count = int(df_vInfo_filtered_vm_on["VM ID"].shape[0])
    vm_off_count = int(df_vInfo_filtered_vm_off["VM ID"].shape[0])
    vm_suspended_count = int(df_vInfo_filtered_vm_suspended["VM ID"].shape[0])

    top_vms_vCPU = custom_functions.generate_top10_vCPU_VMs_df(df_vInfo_filtered_vm_on)
    top_vms_vMemory = custom_functions.generate_top10_vMemory_VMs_df(df_vInfo_filtered_vm_on)
    top_vms_vStorage_consumed = custom_functions.generate_top10_vStorage_consumed_VMs_df(df_vInfo_filtered)

    guest_os_df_config, guest_os_df_tools = custom_functions.generate_guest_os_df(df_vInfo_filtered)
    vCPU_provisioned_df = custom_functions.generate_vCPU_overview_df(df_vCPU_filtered, df_vHosts_filtered)
    vRAM_provisioned_df = custom_functions.generate_vRAM_overview_df(df_vMemory_filtered)
    vPartition_df, vDisk_df, vDataStore_df, vm_storage_df, vInfo_df = custom_functions.generate_vStorage_overview_df(
        df_vDisk_filtered, df_vPartition_filtered, df_vDataStore, df_vInfo_filtered
    )

    with analysis_section:
        st.markdown("---")
        st.markdown("### Auswertung")

        vCluster_expander = st.expander(label="vCluster Übersicht")
        with vCluster_expander:
            st.markdown(
                f"<h4 style='text-align: center;'>Die Auswertung umfasst <b>{datacenter_count} Datacenter</b>, "
                f"<b>{cluster_count} Cluster</b>, <b>{host_count} Host</b> und <b>{vm_total_count} VMs</b>.</h4>",
                unsafe_allow_html=True,
            )

            column_cpu, column_memory, column_storage = st.columns(3)
            with column_cpu:
                st.markdown("<h4 style='text-align: center; color:#034ea2;'>pCPU:</h4>", unsafe_allow_html=True)
                cpu_donut_chart, cpu_donut_chart_config = custom_functions.generate_donut_charts(cpu_percentage)
                st.plotly_chart(cpu_donut_chart, width="stretch", config=cpu_donut_chart_config)
                st.markdown(f"<p style='text-align: center;'>{consumed_ghz} GHz verwendet</p>", unsafe_allow_html=True)
                st.markdown(f"<p style='text-align: center;'>{total_ghz} GHz verfügbar</p>", unsafe_allow_html=True)

            with column_memory:
                st.markdown("<h4 style='text-align: center; color:#034ea2;'>pMemory:</h4>", unsafe_allow_html=True)
                memory_donut_chart, memory_donut_chart_config = custom_functions.generate_donut_charts(
                    memory_percentage
                )
                st.plotly_chart(memory_donut_chart, width="stretch", config=memory_donut_chart_config)
                st.markdown(
                    f"<p style='text-align: center;'>{consumed_memory} GiB verwendet</p>", unsafe_allow_html=True
                )
                st.markdown(
                    f"<p style='text-align: center;'>{total_memory} GiB verfügbar</p>", unsafe_allow_html=True
                )

            with column_storage:
                st.markdown("<h4 style='text-align: center; color:#034ea2;'>vDatastore:</h4>", unsafe_allow_html=True)
                vDatastore_donut_chart, vDatastore_donut_chart_config = custom_functions.generate_donut_charts(
                    storage_percentage
                )
                st.plotly_chart(vDatastore_donut_chart, width="stretch", config=vDatastore_donut_chart_config)
                st.markdown(
                    f"<p style='text-align: center;'>{storage_consumed} TiB verwendet</p>", unsafe_allow_html=True
                )
                st.markdown(
                    f"<p style='text-align: center;'>{storage_provisioned} TiB zugewiesen</p>", unsafe_allow_html=True
                )

        vHosts_expander = st.expander(label="vHosts Details")
        with vHosts_expander:
            column_pCPU, column_pRAM, column_hardware = st.columns(3)

            with column_pCPU:
                st.markdown("<h5 style='text-align: center; color:#034ea2;'>pCPU Details:</h5>", unsafe_allow_html=True)
                st.dataframe(pCPU_df, hide_index=True, width="stretch")
            with column_pRAM:
                st.markdown(
                    "<h5 style='text-align: center; color:#034ea2;'>pMemory Details:</h5>", unsafe_allow_html=True
                )
                st.dataframe(memory_df, hide_index=True, width="stretch")
            with column_hardware:
                st.markdown("<h5 style='text-align: center; color:#034ea2;'>pHost Details:</h5>", unsafe_allow_html=True)
                st.dataframe(hardware_df, hide_index=True, width="stretch")

        VM_expander = st.expander(label="VM Details")
        with VM_expander:
            column_vm_on, column_vm_off, column_vm_suspended, column_vm_total = st.columns(4)

            with column_vm_on:
                st.markdown(
                    f"<h5 style='text-align: center; color:#B0D235;'>VMs On: {vm_on_count}</h5>",
                    unsafe_allow_html=True,
                )
            with column_vm_off:
                st.markdown(
                    f"<h5 style='text-align: center; color:#F36D21;'>VMs Off: {vm_off_count}</h5>",
                    unsafe_allow_html=True,
                )
            with column_vm_suspended:
                st.markdown(
                    f"<h5 style='text-align: center; color:#76787A;'>VMs Suspended: {vm_suspended_count}</h5>",
                    unsafe_allow_html=True,
                )
            with column_vm_total:
                st.markdown(
                    f"<h5 style='text-align: center; color:#034ea2;'>VMs Total: {vm_total_count}</h5>",
                    unsafe_allow_html=True,
                )

            st.write("---")

            column_top10_vCPU, column_top10_vRAM, column_top10_vStorage = st.columns(3)

            with column_top10_vCPU:
                st.markdown(
                    "<h6 style='text-align: center; color:#000000;'>Top 10 VMs: vCPU (On)</h6>",
                    unsafe_allow_html=True,
                )
                st.dataframe(top_vms_vCPU, hide_index=True, width="stretch")
            with column_top10_vRAM:
                st.markdown(
                    "<h6 style='text-align: center; color:#000000;'>Top 10 VMs: vMemory (On)</h6>",
                    unsafe_allow_html=True,
                )
                st.dataframe(top_vms_vMemory, hide_index=True, width="stretch")
            with column_top10_vStorage:
                st.markdown(
                    "<h6 style='text-align: center; color:#000000;'>Top 10 VMs: vStorage consumed</h6>",
                    unsafe_allow_html=True,
                )
                st.dataframe(top_vms_vStorage_consumed, hide_index=True, width="stretch")

        guest_os_expander = st.expander(label="VM Gastbetriebssystem Details")
        with guest_os_expander:
            column_guestos_1, column_guestos_2 = st.columns(2)
            with column_guestos_1:
                st.markdown(
                    "<h5 style='text-align: center; color:#034ea2;'>Gastbetriebssysteme nach Configurations-File:</h5>",
                    unsafe_allow_html=True,
                )
                # Scrollfreie Vollansicht über gestylte Corporate-HTML-Tabelle
                st.markdown(custom_functions.df_to_styled_html(guest_os_df_config), unsafe_allow_html=True)
                st.markdown(
                    f"<u>Gesamtanzahl VMs mit Guest OS nach Configurations-File:</u> "
                    f"<b>{int(guest_os_df_config['Guest OS'].sum())}</b>",
                    unsafe_allow_html=True,
                )
            with column_guestos_2:
                st.markdown(
                    "<h5 style='text-align: center; color:#034ea2;'>Gastbetriebssysteme nach VMware Tools:</h5>",
                    unsafe_allow_html=True,
                )
                st.markdown(custom_functions.df_to_styled_html(guest_os_df_tools), unsafe_allow_html=True)
                st.markdown(
                    f"<u>Gesamtanzahl VMs mit Guest OS nach VMware Tools:</u> "
                    f"<b>{int(guest_os_df_tools['Guest OS'].sum())}</b>",
                    unsafe_allow_html=True,
                )

            st.write(
                "Ein Auslesen der Gastbetriebssysteme basiert entweder auf der Konfigurationsdatei oder auf einer "
                "Auswertung der installierten VMware Tools. Ein Auslesen durch die VMware Tools ist zwar genauer, "
                "setzt aber voraus, dass passende VMware Tools installiert sind, was i.d.R. nicht überall der Fall "
                "ist, daher wurde hier beides aufgelistet."
            )

        vCPU_expander = st.expander(label="vCPU Details")
        with vCPU_expander:
            column_vCPU_1, column_vCPU_2 = st.columns([1, 2])
            with column_vCPU_1:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vCPU Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    vCPU_provisioned_df,
                    hide_index=True,
                    width="stretch",
                    height=(len(vCPU_provisioned_df) + 1) * 35 + 3,
                )
            with column_vCPU_2:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vCPU-Verteilung</u></h5>",
                    unsafe_allow_html=True,
                )
                cpu_chart, cpu_chart_config = custom_functions.generate_cpu_bar_chart(df_vCPU_filtered)
                st.plotly_chart(cpu_chart, width="stretch", config=cpu_chart_config)

        vRAM_expander = st.expander(label="vMemory Details")
        with vRAM_expander:
            column_vRAM_table, column_vRAM_plot = st.columns([1, 2])
            with column_vRAM_table:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vMemory Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(vRAM_provisioned_df, hide_index=True, width="stretch")

            with column_vRAM_plot:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vMemory-Verteilung</u></h5>",
                    unsafe_allow_html=True,
                )
                bar_chart_vMemory, vMemory_bar_chart_config = custom_functions.generate_memory_bar_chart(
                    df_vMemory_filtered
                )
                st.plotly_chart(bar_chart_vMemory, width="stretch", config=vMemory_bar_chart_config)

        vStorage_expander = st.expander(label="vStorage Details")
        with vStorage_expander:
            column_vDatastore, column_vInfo = st.columns(2)
            with column_vDatastore:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vDatastore Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(vDataStore_df, hide_index=True, width="stretch")
                st.write(
                    "vDatastore enthält sämtliche Datastores die in vCenter hinterlegt sind. Diese lassen sich nicht "
                    "ohne Weiteres auf einzelne VMs oder Cluster herunterbrechen und die Storage Kapazität kann z.B. "
                    "durch lokale Datastores oder Backup Storage höher erscheinen als für den VM Workload tatsächlich benötigt."
                )
            with column_vInfo:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vInfo Storage Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(vInfo_df, hide_index=True, width="stretch")
                st.write(
                    "Die vInfo Storage Informationen setzen auf zugewiesenen / verwendeten vDatastore Informationen für die VMs auf."
                )

            column_vPartition, column_vDisk_table, column_vDisk_plot = st.columns(3)
            with column_vPartition:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vPartition Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    vPartition_df,
                    hide_index=True,
                    width="stretch",
                    height=(len(vPartition_df) + 1) * 35 + 3,
                )
            with column_vDisk_table:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vDisk Auswertung</u></h5>",
                    unsafe_allow_html=True,
                )
                st.dataframe(vDisk_df, hide_index=True, width="stretch")
            with column_vDisk_plot:
                st.markdown(
                    "<h5 style='text-align: left; color:#034ea2;'><u>vDisk Verteilung</u></h5>",
                    unsafe_allow_html=True,
                )
                bar_chart_vDisk, vDisk_bar_chart_config = custom_functions.generate_vDisk_bar_chart(df_vDisk_filtered)
                st.plotly_chart(bar_chart_vDisk, width="stretch", config=vDisk_bar_chart_config)

            st.markdown(
                "<h5 style='text-align: left; color:#034ea2;'><u>VM Storage Auswertung</u></h5>",
                unsafe_allow_html=True,
            )
            st.write(
                "In der Regel werden bei einer Auswertung des VM Workloads die vPartition Daten herangezogen. "
                "Jedoch kann es sein, dass nicht für alle VMs die vPartition Daten vorliegen (z.B. durch fehlende "
                "Guest Tools), daher wird für diese VMs auf die vDisk Daten zurückgegriffen um so für alle VMs den "
                "Storage Bedarf bestmöglich erfassen zu können. Für diese Disks wird bei einer `provisioned` Storage "
                "Berechnung 100% der vDisk Kapazität angenommen, für eine `consumed` Storage Berechnung wird 80% der "
                "vDisk Kapazität angenommen."
            )

            column_vm_storage_table, column_vm_storage_chart = st.columns(2)
            with column_vm_storage_table:
                st.dataframe(
                    vm_storage_df,
                    hide_index=True,
                    width="stretch",
                    height=(len(vm_storage_df) + 1) * 35 + 3,
                )
            with column_vm_storage_chart:
                st.markdown(
                    "<h5 style='text-align: center; color:#034ea2;'>VM Capacity - Total:</h5>",
                    unsafe_allow_html=True,
                )
                storage_chart, storage_chart_config = custom_functions.generate_vm_storage_chart(vm_storage_df)
                st.plotly_chart(storage_chart, width="stretch", config=storage_chart_config)

    with sizing_section:
        st.markdown("---")
        st.markdown("### Sizing-Eckdaten-Berechnung")

        form_column_vCPU, form_column_vRAM, form_column_vStorage = st.columns(3)
        with form_column_vCPU:
            st.markdown("<h4 style='text-align: center; color:#034ea2;'><u>vCPU Sizing:</u></h4>", unsafe_allow_html=True)

            if "vCPU_selectbox" not in st.session_state:
                st.session_state["vCPU_selectbox"] = "vCPUs VMs - On *"
            if "vCPU_slider" not in st.session_state:
                st.session_state["vCPU_slider"] = 10

            st.selectbox(
                "vCPU Sizing Grundlage wählen:",
                ("vCPUs VMs - On *", "vCPUs VMs - Total (On/Off/Suspended)"),
                key="vCPU_selectbox",
                on_change=custom_functions.calculate_sizing_result_vCPU,
                args=(vCPU_provisioned_df,),
            )
            st.slider(
                "Wieviel % vCPU Wachstum?",
                0,
                100,
                key="vCPU_slider",
                on_change=custom_functions.calculate_sizing_result_vCPU,
                args=(vCPU_provisioned_df,),
            )

        with form_column_vRAM:
            st.markdown(
                "<h4 style='text-align: center; color:#034ea2;'><u>vMemory Sizing:</u></h4>", unsafe_allow_html=True
            )

            if "vRAM_selectbox" not in st.session_state:
                st.session_state["vRAM_selectbox"] = "vMemory VMs - On *"
            if "vRAM_slider" not in st.session_state:
                st.session_state["vRAM_slider"] = 30

            st.selectbox(
                "vMemory Sizing Grundlage wählen:",
                ("vMemory VMs - On *", "vMemory VMs - Total (On/Off/Suspended)"),
                key="vRAM_selectbox",
                on_change=custom_functions.calculate_sizing_result_vRAM,
                args=(vRAM_provisioned_df,),
            )
            st.slider(
                "Wieviel % vMemory Wachstum?",
                0,
                100,
                key="vRAM_slider",
                on_change=custom_functions.calculate_sizing_result_vRAM,
                args=(vRAM_provisioned_df,),
            )

        with form_column_vStorage:
            st.markdown(
                "<h4 style='text-align: center; color:#034ea2;'><u>vStorage Sizing:</u></h4>", unsafe_allow_html=True
            )

            if "vStorage_selectbox" not in st.session_state:
                st.session_state["vStorage_selectbox"] = "Consumed VM Storage - Total (On/Off/Suspended) *"
            if "vStorage_slider" not in st.session_state:
                st.session_state["vStorage_slider"] = 20

            st.selectbox(
                "vStorage Sizing Grundlage wählen:",
                (
                    "Consumed VM Storage - Total (On/Off/Suspended) *",
                    "Consumed VM Storage - On",
                    "Provisioned VM Storage - Total (On/Off/Suspended)",
                    "Provisioned VM Storage - On",
                ),
                key="vStorage_selectbox",
                on_change=custom_functions.calculate_sizing_result_vStorage,
                args=(vm_storage_df,),
            )
            st.slider(
                "Wieviel % Storage Wachstum?",
                0,
                100,
                key="vStorage_slider",
                on_change=custom_functions.calculate_sizing_result_vStorage,
                args=(vm_storage_df,),
            )

        st.markdown(
            "<p><u>Hinweis:</u> Die mit * markierten Optionen stellen die jeweilige Empfehlung für vCPU, vRAM und vStorage dar.</p>",
            unsafe_allow_html=True,
        )

        st.write("---")
        st.markdown("### Sizing-Eckdaten-Ergebnis")
        st.write("")

        # Aktualisiere Sizing-Ergebnisse zuverlässig (auch bei Änderung der Cluster-Filterauswahl)
        custom_functions.calculate_sizing_result_vCPU(vCPU_provisioned_df)
        custom_functions.calculate_sizing_result_vRAM(vRAM_provisioned_df)
        custom_functions.calculate_sizing_result_vStorage(vm_storage_df)

        type_column, result_column_vCPU, result_column_vRAM, result_column_vStorage = st.columns(4)

        with type_column:
            st.markdown(_render_icon_html("blank.png"), unsafe_allow_html=True)
            st.markdown("<h4 style='color:#FFFFFF;'>_</h4>", unsafe_allow_html=True)
            st.write("")
            st.markdown("<h4 style='text-align: left; color:#000000;'>Ausgangswert</h4>", unsafe_allow_html=True)
            st.write("")
            st.write("")
            st.markdown("<h4 style='text-align: left; color:#000000;'>Endwert</h4>", unsafe_allow_html=True)

        with result_column_vCPU:
            st.markdown(_render_icon_html("vCPU.png"), unsafe_allow_html=True)
            st.markdown("<h4 style='text-align: left; color:#034ea2;'>vCPU</h4>", unsafe_allow_html=True)

            st.metric(
                label="vCPU Ausgangswert",
                value=f"{st.session_state['vCPU_basis']} vCPUs",
                label_visibility="collapsed",
            )
            st.metric(
                label="vCPU Endwert",
                value=f"{st.session_state['vCPU_final']} vCPUs",
                delta=f"{st.session_state['vCPU_growth']} vCPUs",
                label_visibility="collapsed",
            )

        with result_column_vRAM:
            st.markdown(_render_icon_html("vRAM.png"), unsafe_allow_html=True)
            st.markdown("<h4 style='text-align: left; color:#034ea2;'>vRAM</h4>", unsafe_allow_html=True)

            st.metric(
                label="vRAM Ausgangswert",
                value=f"{st.session_state['vRAM_basis']} GiB",
                label_visibility="collapsed",
            )
            st.metric(
                label="vRAM Endwert",
                value=f"{st.session_state['vRAM_final']} GiB",
                delta=f"{st.session_state['vRAM_growth']} GiB",
                label_visibility="collapsed",
            )

        with result_column_vStorage:
            st.markdown(_render_icon_html("vStorage.png"), unsafe_allow_html=True)
            st.markdown("<h4 style='text-align: left; color:#034ea2;'>vStorage</h4>", unsafe_allow_html=True)

            st.metric(
                label="vStorage Ausgangswert",
                value=f"{st.session_state['vStorage_basis']} TiB",
                label_visibility="collapsed",
            )
            st.metric(
                label="vStorage Endwert",
                value=f"{st.session_state['vStorage_final']} TiB",
                delta=f"{st.session_state['vStorage_growth']} TiB",
                label_visibility="collapsed",
            )

    with export_section:
        st.markdown("---")
        st.markdown("### Report-Export (.docx)")
        st.write(
            "Exportieren Sie sämtliche Auswertungen, Tabellen, Diagramme, Warnhinweise sowie Ihre aktuellen "
            "vCluster-Filter und Sizing-Einstellungen als formatiertes Word-Dokument (DIN A4)."
        )

        sizing_summary = {
            "vCPU_base_option": st.session_state["vCPU_selectbox"],
            "vCPU_growth_pct": st.session_state["vCPU_slider"],
            "vCPU_basis": st.session_state["vCPU_basis"],
            "vCPU_growth": st.session_state["vCPU_growth"],
            "vCPU_final": st.session_state["vCPU_final"],
            "vRAM_base_option": st.session_state["vRAM_selectbox"],
            "vRAM_growth_pct": st.session_state["vRAM_slider"],
            "vRAM_basis": st.session_state["vRAM_basis"],
            "vRAM_growth": st.session_state["vRAM_growth"],
            "vRAM_final": st.session_state["vRAM_final"],
            "vStorage_base_option": st.session_state["vStorage_selectbox"],
            "vStorage_growth_pct": st.session_state["vStorage_slider"],
            "vStorage_basis": st.session_state["vStorage_basis"],
            "vStorage_growth": st.session_state["vStorage_growth"],
            "vStorage_final": st.session_state["vStorage_final"],
        }

        docx_bytes = word_export.generate_word_report(
            source_filename=uploaded_file.name,
            selected_clusters=vCluster_selected,
            all_clusters_count=len(all_clusters_options),
            has_standalone=has_standalone,
            standalone_info=standalone_info,
            datacenter_count=datacenter_count,
            cluster_count=cluster_count,
            host_count=host_count,
            vm_total_count=vm_total_count,
            vm_on_count=vm_on_count,
            vm_off_count=vm_off_count,
            vm_suspended_count=vm_suspended_count,
            cpu_infos=(total_ghz, consumed_ghz, cpu_percentage),
            memory_infos=(total_memory, consumed_memory, memory_percentage),
            storage_infos=(storage_provisioned, storage_consumed, storage_percentage),
            pCPU_df=pCPU_df,
            memory_df=memory_df,
            hardware_df=hardware_df,
            top10_vcpu_df=top_vms_vCPU,
            top10_vram_df=top_vms_vMemory,
            top10_vstorage_df=top_vms_vStorage_consumed,
            guest_os_config_df=guest_os_df_config,
            guest_os_tools_df=guest_os_df_tools,
            vCPU_provisioned_df=vCPU_provisioned_df,
            df_vCPU_filtered=df_vCPU_filtered,
            vRAM_provisioned_df=vRAM_provisioned_df,
            df_vMemory_filtered=df_vMemory_filtered,
            vPartition_df=vPartition_df,
            vDisk_df=vDisk_df,
            vDataStore_df=vDataStore_df,
            vm_storage_df=vm_storage_df,
            vInfo_df=vInfo_df,
            df_vDisk_filtered=df_vDisk_filtered,
            sizing_settings_and_results=sizing_summary,
        )

        clean_stem = Path(uploaded_file.name).stem
        export_filename = f"RVTools_Analyse_{clean_stem}_{datetime.now().strftime('%Y-%m-%d')}.docx"

        st.download_button(
            label="📄 Vollständigen Analyse-Report als Word-Dokument (.docx) herunterladen",
            data=docx_bytes,
            file_name=export_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )