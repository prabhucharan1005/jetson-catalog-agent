"""Deterministic PDF-to-Excel ingestion pipeline for edge AI datasheets.

Extracts structured tables and page-1 summary text from all PDFs in ./datasheets
using pdfplumber and regex/rule-based parsing (NO LLM or AI model calls).
Writes catalog.xlsx with four sheets:
  - Catalog
  - Sources_Audit
  - Unmapped_Attributes
  - Readme

Usage:
    python ingest.py
"""

from __future__ import annotations

import datetime as dt
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pdfplumber

DATASHEETS_DIR = Path(__file__).parent / "datasheets"
OUTPUT_XLSX = Path(__file__).parent / "catalog.xlsx"

# ---------------------------------------------------------------------------
# Catalog schema definition
# ---------------------------------------------------------------------------
# Tuple: (column_name, group, data_type, unit_or_format, description)
SCHEMA: list[tuple[str, str, str, str, str]] = [
    # Identity & Classification
    ("product_id", "Meta", "str", "slug", "Unique stable join key derived from filename"),
    ("product_name", "Identity", "str", "text", "Product title from page 1 heading"),
    ("manufacturer", "Identity", "str", "text", "Manufacturer (NVIDIA inferred from filename when omitted)"),
    ("product_line", "Identity", "str", "text", "Partner product family/series"),
    ("device_type", "Identity", "str", "text", "System-on-Module, Developer Kit, Board Kit, or Edge AI System"),
    ("compute_platform", "Identity", "str", "text", "NVIDIA Jetson or NVIDIA IGX"),
    ("module_family", "Identity", "str", "text", "Module generation/family"),
    ("paired_module", "Identity", "str", "text", "Specific compute module installed in partner system"),
    ("part_number", "Identity", "str", "text", "NVIDIA P/N if stated in datasheet"),
    ("lifecycle_status", "Identity", "str", "text", "Active, EOL, or stated lifecycle duration"),
    ("jetpack_sdk", "Identity", "str", "text", "Supported JetPack SDK version"),
    # AI Performance & Compute
    ("ai_tops_base", "Performance", "num", "TOPS", "Base/standard max AI performance (INT8 TOPS where stated)"),
    ("ai_tops_super", "Performance", "num", "TOPS", "Super-mode max AI performance (TOPS)"),
    ("ai_tops_basis", "Performance", "str", "text", "Precision/sparsity basis for ai_tops_base (e.g. dense vs sparse)"),
    ("ai_fp4_tflops", "Performance", "num", "TFLOPS", "Max FP4 AI performance (Blackwell Thor)"),
    ("ai_fp4_basis", "Performance", "str", "text", "Sparsity basis for ai_fp4_tflops if stated"),
    ("fp32_tflops_base", "Performance", "num", "TFLOPS", "Base max FP32 compute performance"),
    ("fp32_tflops_super", "Performance", "num", "TFLOPS", "Super-mode max FP32 compute performance"),
    ("tops_per_watt", "Calculated", "num", "TOPS/W", "CALCULATED (not extracted): ai_tops_base / max wattage (env or system)"),
    ("gpu_architecture", "Compute", "str", "text", "GPU microarchitecture"),
    ("cuda_cores", "Compute", "int", "count", "Number of CUDA cores"),
    ("tensor_cores", "Compute", "int", "count", "Number of Tensor cores"),
    ("nvdla_engines", "Compute", "int", "count", "Number of NVDLA engines"),
    ("cpu_cores", "Compute", "int", "count", "Number of CPU cores"),
    ("cpu_architecture", "Compute", "str", "text", "CPU core microarchitecture (from prose summary)"),
    # Memory & Storage
    ("memory_gb", "Memory", "num", "GB", "System memory capacity"),
    ("memory_type", "Memory", "str", "text", "DRAM technology (LPDDR4, LPDDR4x, LPDDR5, LPDDR5X)"),
    ("memory_ecc", "Memory", "str", "Yes/blank", "ECC memory support if stated"),
    ("memory_bw_gb_s_base", "Memory", "num", "GB/s", "Base memory bandwidth"),
    ("memory_bw_gb_s_super", "Memory", "num", "GB/s", "Super-mode memory bandwidth"),
    ("onboard_storage_gb", "Storage", "num", "GB", "Embedded/bundled onboard storage capacity"),
    ("storage_notes", "Storage", "str", "text", "Storage medium/bays (e.g. NVMe, 2.5\" drive bays)"),
    # Power & Thermal
    ("power_env_min_w", "Power", "num", "W", "Module/kit power envelope minimum (base mode)"),
    ("power_env_max_w", "Power", "num", "W", "Module/kit power envelope maximum (base mode)"),
    ("power_env_super_min_w", "Power", "num", "W", "Module/kit power envelope minimum (Super mode)"),
    ("power_env_super_max_w", "Power", "num", "W", "Module/kit power envelope maximum (Super mode)"),
    ("power_input_min_v", "Power", "num", "V DC", "System DC power input voltage minimum"),
    ("power_input_max_v", "Power", "num", "V DC", "System DC power input voltage maximum"),
    ("max_power_consumption_w", "Power", "num", "W", "System-level max power consumption"),
    ("poe_supported", "Power", "str", "Yes/blank", "PoE support flag from I/O table"),
    ("poe_standard", "Power", "str", "text", "IEEE PoE standard (802.3af, 802.3at)"),
    ("poe_budget_w", "Power", "num", "W", "Total PoE power budget"),
    ("poe_port_count", "Power", "int", "count", "Number of PoE-capable Ethernet ports"),
    ("cooling_type", "Thermal", "str", "text", "Cooling design (Fanless, Fan/Fanless)"),
    ("op_temp_min_c", "Thermal", "num", "°C", "Device ambient min operating temperature"),
    ("op_temp_max_c", "Thermal", "num", "°C", "Device ambient max operating temperature"),
    ("op_temp_condition", "Thermal", "str", "text", "Ambient operating temperature caveats"),
    ("module_max_ttp_c", "Thermal", "num", "°C", "Module max thermal transfer plate (TTP) temperature"),
    ("module_max_tj_c", "Thermal", "num", "°C", "Module max junction (Tj) temperature"),
    # Mechanical, Ruggedness & Compliance
    ("form_factor", "Mechanical", "str", "text", "Module/board connector & form factor"),
    ("length_mm", "Mechanical", "num", "mm", "Device/chassis 1st dimension from Dimensions"),
    ("width_mm", "Mechanical", "num", "mm", "Device/chassis 2nd dimension from Dimensions"),
    ("height_mm", "Mechanical", "num", "mm", "Device/chassis 3rd dimension from Dimensions"),
    ("weight_g", "Mechanical", "num", "g", "System weight"),
    ("ip_rating", "Mechanical", "str", "text", "Ingress protection rating"),
    ("mounting_type", "Mechanical", "str", "text", "Supported mounting options"),
    ("shock_rating", "Mechanical", "str", "text", "Shock test standard/rating"),
    ("vibration_rating", "Mechanical", "str", "text", "Vibration test standard/rating"),
    ("humidity_rating", "Environmental", "str", "text", "Operating humidity specification"),
    ("certifications", "Compliance", "str", "text", "Regulatory/environmental certifications"),
    ("application_domain", "Application", "str", "text", "Stated vertical/application domain"),
    # Interfaces & Connectivity
    ("eth_port_count", "I/O", "int", "count", "Total Ethernet ports"),
    ("max_eth_speed", "I/O", "str", "text", "Highest Ethernet link speed"),
    ("sfp_qsfp_ports", "I/O", "int", "count", "SFP/QSFP optical port count"),
    ("usb_port_count", "I/O", "int", "count", "Total USB port count"),
    ("serial_port_count", "I/O", "int", "count", "Serial COM port count"),
    ("can_port_count", "I/O", "int", "count", "CAN bus port count"),
    ("dio_total_ch", "I/O", "int", "count", "Total digital I/O channels"),
    ("dio_in_ch", "I/O", "int", "count", "Digital input channels"),
    ("dio_out_ch", "I/O", "int", "count", "Digital output channels"),
    ("mipi_cam_inputs", "I/O", "int", "count", "MIPI CSI camera input count"),
    ("gmsl_cam_inputs", "I/O", "int", "count", "GMSL camera input count"),
    ("m2_slot_count", "I/O", "int", "count", "Total M.2 slot count"),
    ("m2_keys", "I/O", "str", "text", "M.2 slot key types and sizes"),
    ("mpcie_slot_count", "I/O", "int", "count", "Mini-PCIe slot count"),
    ("pcie_max_gen", "I/O", "int", "gen", "Maximum supported PCIe generation"),
    ("sim_slot", "I/O", "str", "Yes/blank", "SIM card slot availability"),
    ("hdmi", "I/O", "str", "Yes/blank", "HDMI output availability"),
    ("displayport", "I/O", "str", "Yes/blank", "DisplayPort output availability"),
    ("sd_tf_card", "I/O", "str", "Yes/blank", "SD/TF card slot availability"),
    ("wifi_bt", "Connectivity", "str", "text", "Wi-Fi/Bluetooth support or standard"),
    ("cellular", "Connectivity", "str", "text", "Cellular generation support (4G/LTE, 5G)"),
    # Notes & Provenance Summary
    ("prose_highlights", "Notes", "str", "text", "Additional specs stated only in page-1 summary prose"),
    ("data_quality_flags", "Notes", "str", "text", "Detected anomalies, caveats, or missing-field notes"),
    ("source_pdf", "Meta", "str", "filename", "Source datasheet PDF filename"),
    ("source_pages", "Meta", "str", "pages", "Total page count / pages cited"),
]

CATALOG_COLUMNS = [c[0] for c in SCHEMA]
NUMERIC_COLUMNS = {c[0] for c in SCHEMA if c[2] in ("num", "int")}
INT_COLUMNS = {c[0] for c in SCHEMA if c[2] == "int"}
META_COLUMNS = {"product_id", "source_pdf", "source_pages"}
AUDIT_EXCLUDED_COLUMNS = META_COLUMNS  # All non-meta non-blank cells require Sources_Audit rows

# Attributes mapped directly 1:1 from table (spec_type, attribute) -> catalog_column
SIMPLE_TABLE_MAP: dict[tuple[str, str], str] = {
    ("Identity", "Manufacturer"): "manufacturer",
    ("Identity", "Product Line"): "product_line",
    ("Identity", "Device Type"): "device_type",
    ("Identity", "Lifecycle Status"): "lifecycle_status",
    ("Software", "SDK Support"): "jetpack_sdk",
    ("Compatibility", "Compute Platforms"): "compute_platform",
    ("Compatibility", "Compute Module Families"): "module_family",
    ("Compatibility", "Compute Modules"): "paired_module",
    ("Performance", "Max AI Performance (TOPS)"): "ai_tops_base",
    ("Performance", "Max AI Performance, Super mode (TOPS)"): "ai_tops_super",
    ("Performance", "AI Performance Basis"): "ai_tops_basis",
    ("Performance", "Max FP4 AI Performance (TFLOPS)"): "ai_fp4_tflops",
    ("Performance", "Max FP32 TFLOPS"): "fp32_tflops_base",
    ("Performance", "Max FP32 TFLOPS, Super mode"): "fp32_tflops_super",
    ("Compute", "GPU Architecture"): "gpu_architecture",
    ("Compute", "GPU CUDA Cores"): "cuda_cores",
    ("Compute", "Tensor Cores"): "tensor_cores",
    ("Compute", "NVDLA Engines"): "nvdla_engines",
    ("Compute", "CPU Cores"): "cpu_cores",
    ("Memory", "Memory"): "memory_gb",
    ("Memory", "Memory Type"): "memory_type",
    ("Memory", "Memory Bandwidth (GB/s)"): "memory_bw_gb_s_base",
    ("Memory", "Memory Bandwidth, Super mode (GB/s)"): "memory_bw_gb_s_super",
    ("Storage", "Onboard Storage"): "onboard_storage_gb",
    ("Power", "Max Power Consumption"): "max_power_consumption_w",
    ("Power", "PoE Standard"): "poe_standard",
    ("Power", "PoE Total Power Budget (W)"): "poe_budget_w",
    ("Thermal", "Cooling"): "cooling_type",
    ("Thermal", "Min Operating Temp (device)"): "op_temp_min_c",
    ("Thermal", "Max Operating Temp (device)"): "op_temp_max_c",
    ("Thermal", "Operating Temp Condition"): "op_temp_condition",
    ("Thermal", "Module Max TTP Temperature"): "module_max_ttp_c",
    ("Thermal", "Module Max Junction Temperature"): "module_max_tj_c",
    ("Mechanical", "Form Factor"): "form_factor",
    ("Mechanical", "Weight"): "weight_g",
    ("Mechanical", "IP Rating"): "ip_rating",
    ("Mechanical", "Mounting Type"): "mounting_type",
    ("Mechanical", "Shock Rating"): "shock_rating",
    ("Mechanical", "Vibration Rating"): "vibration_rating",
    ("Environmental", "Humidity Rating"): "humidity_rating",
    ("Compliance", "Certifications"): "certifications",
    ("Application", "Application Domains"): "application_domain",
    ("I/O", "Ethernet Ports"): "eth_port_count",
    ("I/O", "Max Ethernet Speed"): "max_eth_speed",
    ("I/O", "PoE"): "poe_supported",
    ("I/O", "PoE Port Count"): "poe_port_count",
    ("I/O", "SFP/QSFP Ports"): "sfp_qsfp_ports",
    ("I/O", "USB Ports"): "usb_port_count",
    ("I/O", "Serial Port Count"): "serial_port_count",
    ("I/O", "CAN Port Count"): "can_port_count",
    ("I/O", "Digital I/O Channels (Total)"): "dio_total_ch",
    ("I/O", "Digital Input Channels"): "dio_in_ch",
    ("I/O", "Digital Output Channels"): "dio_out_ch",
    ("I/O", "MIPI Camera Inputs"): "mipi_cam_inputs",
    ("I/O", "GMSL Camera Inputs"): "gmsl_cam_inputs",
    ("I/O", "M.2 Slot Count"): "m2_slot_count",
    ("I/O", "M.2 Slots (Key / Size)"): "m2_keys",
    ("I/O", "Mini-PCIe Slot Count"): "mpcie_slot_count",
    ("I/O", "PCIe Max Generation"): "pcie_max_gen",
    ("I/O", "SIM Slot"): "sim_slot",
    ("I/O", "HDMI"): "hdmi",
    ("I/O", "DisplayPort"): "displayport",
    ("I/O", "SD/TF Card"): "sd_tf_card",
    ("Connectivity", "WiFi/Bluetooth"): "wifi_bt",
    ("Connectivity", "Cellular"): "cellular",
}

# Boolean presence-only attributes intentionally routed to Unmapped_Attributes
REDUNDANT_IO_FLAGS = {
    "CAN Bus": "can_port_count",
    "M.2 Slot": "m2_slot_count",
    "mPCIe": "mpcie_slot_count",
    "Digital IO": "dio_total_ch",
    "Serial COM": "serial_port_count",
}

# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------
def clean_text(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def make_product_id(pdf_path: Path) -> str:
    stem = re.sub(r"_datasheet$", "", pdf_path.stem, flags=re.IGNORECASE)
    return re.sub(r"[^a-z0-9]+", "-", stem.lower()).strip("-")


def parse_number(raw: str, as_int: bool = False) -> int | float | None:
    m = re.search(r"[-+]?\d[\d,]*(?:\.\d+)?", raw)
    if not m:
        return None
    num = float(m.group(0).replace(",", ""))
    if as_int:
        return int(round(num))
    return int(num) if num.is_integer() else num


def parse_range(raw: str) -> tuple[int | float | None, int | float | None]:
    m = re.search(r"(\d+(?:\.\d+)?)\s*[–\-~]\s*(\d+(?:\.\d+)?)", raw)
    if not m:
        single = parse_number(raw)
        return (single, single) if single is not None else (None, None)
    lo_f, hi_f = float(m.group(1)), float(m.group(2))
    lo = int(lo_f) if lo_f.is_integer() else lo_f
    hi = int(hi_f) if hi_f.is_integer() else hi_f
    return lo, hi


def parse_dimensions(raw: str) -> tuple[int | float | None, int | float | None, int | float | None]:
    parts = re.findall(r"\d+(?:\.\d+)?", raw)
    if len(parts) != 3:
        return None, None, None
    vals = []
    for p in parts:
        f = float(p)
        vals.append(int(f) if f.is_integer() else f)
    return vals[0], vals[1], vals[2]


def split_prose_fragments(prose: str) -> list[str]:
    """Split prose on top-level ';', ',', or '. ' while keeping parentheses intact."""
    fragments: list[str] = []
    buf: list[str] = []
    depth = 0
    i = 0
    n = len(prose)
    while i < n:
        ch = prose[i]
        if ch == "(":
            depth += 1
            buf.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif depth == 0 and ch in (";", ","):
            frag = clean_text("".join(buf)).strip(" .;")
            if frag:
                fragments.append(frag)
            buf = []
        elif depth == 0 and ch == "." and i + 1 < n and prose[i + 1].isspace():
            frag = clean_text("".join(buf)).strip(" .;")
            if frag:
                fragments.append(frag)
            buf = []
        else:
            buf.append(ch)
        i += 1
    frag = clean_text("".join(buf)).strip(" .;")
    if frag:
        fragments.append(frag)
    return fragments


# Generic technical-signal patterns for prose_highlights (no vendor/product names).
GENERIC_HIGHLIGHT_SIGNALS: tuple[re.Pattern[str], ...] = (
    # Currency / price expressions
    re.compile(r"\$\s*\d+(?:,\d{3})*(?:\.\d{2})?"),
    # Part numbers
    re.compile(r"\bP/N\s+[A-Z0-9]+(?:-[A-Z0-9]+)+\b"),
    # Numeric values paired with common engineering units
    re.compile(
        r"\b\d+(?:\.\d+)?\s*(?:GFLOPS|TFLOPS|TOPS|GB/s|TB/s|Gb/s|Gbps|Mbps|GbE|VDC|VAC|MHz|GHz|mm|cm|°C|W|V|g|kg)\b",
        re.IGNORECASE,
    ),
    # Industry standards / regulatory identifiers
    re.compile(r"\b(?:802\.\d+[a-z]*|(?:MIL-STD|IEC|ISO|EN)\s*[- ]?\d+[A-Z0-9.-]*)\b", re.IGNORECASE),
    # Generic interface, bus, storage, and wireless names
    re.compile(
        r"\b(?:RS-?\d+(?:/\d+)*|HDMI|DisplayPort|USB|CAN|GPIO|RJ45|PoE|Ethernet|GbE|"
        r"QSFP\d*|SFP\d*|MIPI|CSI-?\d*|GMSL\d*|PCIe|NVMe|M\.2|SIM|Wi-?Fi|Bluetooth|LTE|5G)\b",
        re.IGNORECASE,
    ),
    # Generic precision, memory-reliability, and compatibility markers
    re.compile(r"\b(?:FP\d+|INT\d+|ECC|dGPU|pin-compatible)\b", re.IGNORECASE),
)

GENERIC_CPU_STOPWORDS = {
    "cpu",
    "gpu",
    "npu",
    "soc",
    "arm",
    "lane",
    "processor",
    "processors",
    "system",
    "module",
    "board",
    "core",
    "cores",
}


def extract_cpu_architecture_generic(prose: str, exclude_arch: str | None = None) -> str | None:
    """Extract CPU microarchitecture token(s) appearing next to core-count expressions."""
    excluded = set(GENERIC_CPU_STOPWORDS)
    if exclude_arch:
        excluded.add(exclude_arch.lower())
    # Multi-cluster CPU phrasing, e.g. "dual-<ArchA> + 4-core <ArchB>"
    m_multi = re.search(
        r"\b((?:dual|quad|octa|\d+-core)[-\s]+[A-Z][A-Za-z0-9-]+"
        r"(?:\s*\+\s*(?:dual|quad|octa|\d+-core)[-\s]+[A-Z][A-Za-z0-9-]+)+)\b",
        prose,
    )
    if m_multi:
        return m_multi.group(1)
    # Single-cluster phrasing, e.g. "8-core <Arch>" or "dual-core <Arch>".
    # Negative lookahead skips GPU descriptors such as "2560-core <GpuArch> GPU".
    for m_single in re.finditer(
        r"\b(?:\d+-core|dual-core|quad-core|octa-core|dual|quad)[-\s]+"
        r"([A-Z][A-Za-z0-9-]+)(?!\s+GPU\b)(?=[,.;)\s]|$)",
        prose,
    ):
        token = m_single.group(1)
        if token.lower() not in excluded:
            return token
    return None


def extract_device_type_generic(prose: str) -> tuple[str | None, str]:
    """Infer broad hardware category from generic phrasing in page-1 prose."""
    generic_types = (
        (r"\bcarrier\s+board\b", "Carrier Board"),
        (r"\bdeveloper\s+kit\b|\bdev\s+kit\b", "Developer Kit"),
        (r"\bboard\s+kit\b", "Board Kit"),
        (r"\bsystem-on-module\b|\bSoM\b", "System-on-Module"),
        (r"\bedge\s+AI\s+computer\b", "Edge AI Computer"),
        (r"\bedge\s+AI\s+system\b", "Edge AI System"),
    )
    for pat, label in generic_types:
        m = re.search(pat, prose, flags=re.IGNORECASE)
        if m:
            return label, m.group(0)
    return None, ""


def extract_prose_highlights_generic(prose: str) -> list[str]:
    """Collect prose fragments containing units, standards, prices, or generic interfaces."""
    highlights: list[str] = []
    seen: set[str] = set()
    for frag in split_prose_fragments(prose):
        if any(p.search(frag) for p in GENERIC_HIGHLIGHT_SIGNALS):
            norm = frag.lower()
            if norm not in seen:
                seen.add(norm)
                highlights.append(frag)
    return highlights


def extract_page_header_and_prose(page: pdfplumber.page.Page) -> tuple[str, str]:
    """Extract product title and summary prose above the Specifications table on page 1."""
    tables = page.find_tables()
    cutoff = tables[0].bbox[1] if tables else page.height
    cropped = page.crop((0, 0, page.width, cutoff))
    text = cropped.extract_text() or ""
    lines = [clean_text(ln) for ln in text.splitlines() if clean_text(ln)]
    # Remove trailing "Specifications" heading if captured inside crop
    filtered = [ln for ln in lines if ln.lower() != "specifications"]
    if not filtered:
        return "", ""
    title = filtered[0]
    prose = clean_text(" ".join(filtered[1:]))
    return title, prose


# ---------------------------------------------------------------------------
# Per-PDF extraction
# ---------------------------------------------------------------------------
def extract_datasheet(
    pdf_path: Path,
) -> tuple[dict[str, Any], list[dict[str, Any]], list[dict[str, Any]]]:
    product_id = make_product_id(pdf_path)
    pdf_name = pdf_path.name
    row: dict[str, Any] = {col: None for col in CATALOG_COLUMNS}
    audit_rows: list[dict[str, Any]] = []
    unmapped_rows: list[dict[str, Any]] = []

    def add_audit(
        col: str,
        norm_val: Any,
        raw_val: str,
        page: int,
        zone: str,
        note: str = "",
    ) -> None:
        audit_rows.append(
            {
                "product_id": product_id,
                "catalog_column": col,
                "normalized_value": norm_val,
                "raw_value": raw_val,
                "source_pdf": pdf_name,
                "source_page": page,
                "extraction_zone": zone,
                "confidence_note": note,
            }
        )

    def set_field(
        col: str,
        val: Any,
        raw_val: str,
        page: int,
        zone: str,
        note: str = "",
        overwrite: bool = False,
    ) -> None:
        if val is None or val == "":
            return
        if row.get(col) is not None and not overwrite:
            return
        row[col] = val
        add_audit(col, val, raw_val, page, zone, note)

    storage_parts: list[tuple[str, str, int, str]] = []
    prose_notes: list[str] = []
    quality_flags: list[str] = []

    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)
        row["product_id"] = product_id
        row["source_pdf"] = pdf_name
        row["source_pages"] = "1" if page_count == 1 else f"1–{page_count}"

        # 1. Title & summary prose on page 1
        title, prose = extract_page_header_and_prose(pdf.pages[0])
        if title:
            set_field("product_name", title, title, 1, "title")

        # 2. Structured table extraction across all pages
        raw_table_rows: list[tuple[int, str, str, str]] = []
        for page_idx, page in enumerate(pdf.pages, start=1):
            for tbl in page.extract_tables() or []:
                for tr in tbl:
                    if not tr or len(tr) < 3:
                        continue
                    spec_type = clean_text(tr[0])
                    attr = clean_text(tr[1])
                    val = clean_text(tr[2])
                    if not spec_type and not attr and not val:
                        continue
                    if spec_type.lower() == "spec type" and attr.lower() == "attribute":
                        continue
                    raw_table_rows.append((page_idx, spec_type, attr, val))

        # Track attrs present so Unmapped reason can distinguish redundant vs orphaned
        present_attrs = {(st, a) for _, st, a, _ in raw_table_rows}

        for page_idx, spec_type, attr, raw_val in raw_table_rows:
            zone = f"table ({spec_type} | {attr})"
            key = (spec_type, attr)

            # Multi-column / special parsers
            if key == ("Power", "Power Envelope"):
                lo, hi = parse_range(raw_val)
                set_field("power_env_min_w", lo, raw_val, page_idx, zone, "parsed min from range")
                set_field("power_env_max_w", hi, raw_val, page_idx, zone, "parsed max from range")
                continue

            if key == ("Power", "Power Envelope, Super mode"):
                lo, hi = parse_range(raw_val)
                set_field(
                    "power_env_super_min_w", lo, raw_val, page_idx, zone, "parsed min from Super mode range"
                )
                set_field(
                    "power_env_super_max_w", hi, raw_val, page_idx, zone, "parsed max from Super mode range"
                )
                continue

            if key == ("Power", "Power Input"):
                lo, hi = parse_range(raw_val)
                set_field("power_input_min_v", lo, raw_val, page_idx, zone, "parsed min voltage from range")
                set_field("power_input_max_v", hi, raw_val, page_idx, zone, "parsed max voltage from range")
                continue

            if key == ("Mechanical", "Dimensions"):
                d1, d2, d3 = parse_dimensions(raw_val)
                set_field("length_mm", d1, raw_val, page_idx, zone, "1st dimension (mm)")
                set_field("width_mm", d2, raw_val, page_idx, zone, "2nd dimension (mm)")
                set_field("height_mm", d3, raw_val, page_idx, zone, "3rd dimension (mm)")
                if d1 is None:
                    unmapped_rows.append(
                        {
                            "product_id": product_id,
                            "source_pdf": pdf_name,
                            "source_page": page_idx,
                            "spec_type": spec_type,
                            "attribute": attr,
                            "raw_value": raw_val,
                            "reason": "Could not parse 3 numeric dimensions",
                        }
                    )
                continue

            if key == ("Storage", '2.5" Drive Bays'):
                storage_parts.append((f'{raw_val}x 2.5" Drive Bays', raw_val, page_idx, zone))
                continue

            # Direct 1:1 mapped attributes
            if key in SIMPLE_TABLE_MAP:
                col = SIMPLE_TABLE_MAP[key]
                if col in NUMERIC_COLUMNS:
                    parsed = parse_number(raw_val, as_int=(col in INT_COLUMNS))
                    note = ""
                    if col == "ai_tops_base" and "dense" in str(
                        dict((a, v) for _, _, a, v in raw_table_rows).get("AI Performance Basis", "")
                    ).lower():
                        note = "dense INT8 basis (see ai_tops_basis)"
                    set_field(col, parsed, raw_val, page_idx, zone, note)
                else:
                    set_field(col, raw_val, raw_val, page_idx, zone)
                continue

            # Known redundant boolean I/O flags -> Unmapped_Attributes with clear reason
            if spec_type == "I/O" and attr in REDUNDANT_IO_FLAGS:
                counter_attr = {
                    "CAN Bus": "CAN Port Count",
                    "M.2 Slot": "M.2 Slot Count",
                    "mPCIe": "Mini-PCIe Slot Count",
                    "Digital IO": "Digital I/O Channels (Total)",
                    "Serial COM": "Serial Port Count",
                }[attr]
                if ("I/O", counter_attr) in present_attrs:
                    reason = f"Boolean presence flag redundant with '{counter_attr}' ({REDUNDANT_IO_FLAGS[attr]})"
                else:
                    reason = f"Boolean presence flag; '{counter_attr}' not stated in datasheet"
                unmapped_rows.append(
                    {
                        "product_id": product_id,
                        "source_pdf": pdf_name,
                        "source_page": page_idx,
                        "spec_type": spec_type,
                        "attribute": attr,
                        "raw_value": raw_val,
                        "reason": reason,
                    }
                )
                continue

            # Any other unmapped row (e.g. Ecosystem | Marketplace Listings, Partner Programs)
            unmapped_rows.append(
                {
                    "product_id": product_id,
                    "source_pdf": pdf_name,
                    "source_page": page_idx,
                    "spec_type": spec_type,
                    "attribute": attr,
                    "raw_value": raw_val,
                    "reason": "No dedicated catalog column (metadata/ecosystem attribute)",
                }
            )

        # 3. Generic deterministic prose-summary extraction (page 1 ONLY)
        if prose:
            # Part number (generic "P/N <token>" format; captures primary SKU mention)
            m_pn = re.search(r"\bP/N\s+([A-Z0-9]+(?:-[A-Z0-9]+)+)\b", prose)
            if m_pn:
                set_field(
                    "part_number",
                    m_pn.group(1),
                    m_pn.group(0),
                    1,
                    "prose_summary",
                    "extracted from page-1 summary text",
                )
            # Secondary SKU disambiguation phrase (generalizes to any vendor SKU note)
            m_sep = re.search(r"separate SKU from\s+([^;]+?)(?:\s+but\s+|\s*;|$)", prose, flags=re.IGNORECASE)
            if m_sep:
                sep_clean = m_sep.group(1).strip()
                quality_flags.append(f"Distinct SKU from {sep_clean}")

            # CPU microarchitecture from generic pattern adjacent to core-count terms
            cpu_arch = extract_cpu_architecture_generic(prose, exclude_arch=row.get("gpu_architecture"))
            if cpu_arch:
                set_field(
                    "cpu_architecture",
                    cpu_arch,
                    cpu_arch,
                    1,
                    "prose_summary",
                    "generic core-count neighbor pattern in page-1 prose",
                )

            # ECC memory (generic DRAM reliability qualifier)
            m_ecc = re.search(r"\bwith ECC\b", prose, flags=re.IGNORECASE)
            if m_ecc:
                set_field(
                    "memory_ecc",
                    "Yes",
                    m_ecc.group(0),
                    1,
                    "prose_summary",
                    "ECC stated only in page-1 prose",
                )

            # AI TOPS basis (generic precision + optional sparse/dense qualifier)
            if row["ai_tops_basis"] is None and row["ai_tops_base"] is not None:
                m_int8_paren = re.search(r"\bINT\d+\s+TOPS\s*\(([^)]+)\)", prose, flags=re.IGNORECASE)
                m_int8_plain = re.search(r"\bINT\d+\s+TOPS\b", prose, flags=re.IGNORECASE)
                if m_int8_paren:
                    paren_txt = m_int8_paren.group(1).strip()
                    prec_prefix = re.match(r"(INT\d+)", m_int8_paren.group(0), flags=re.IGNORECASE).group(1).upper()
                    if paren_txt.lower() == "super mode":
                        basis_text = f"{prec_prefix} TOPS (Super mode noted; sparsity not stated)"
                    else:
                        basis_text = f"{prec_prefix} TOPS ({paren_txt})"
                    set_field(
                        "ai_tops_basis",
                        basis_text,
                        m_int8_paren.group(0),
                        1,
                        "prose_summary",
                        "sparsity/mode basis stated only in page-1 prose",
                    )
                elif m_int8_plain:
                    prec_prefix = re.match(r"(INT\d+)", m_int8_plain.group(0), flags=re.IGNORECASE).group(1).upper()
                    set_field(
                        "ai_tops_basis",
                        f"{prec_prefix} TOPS (sparsity not stated)",
                        m_int8_plain.group(0),
                        1,
                        "prose_summary",
                        "precision stated in prose without sparse/dense qualifier",
                    )

            # FP4 sparsity basis (generic parenthetical qualifier after FP4 TFLOPS)
            if row["ai_fp4_tflops"] is not None:
                m_fp4_basis = re.search(r"FP4\s+TFLOPS\s*\(([^)]+)\)", prose, flags=re.IGNORECASE)
                if m_fp4_basis:
                    set_field(
                        "ai_fp4_basis",
                        f"FP4 ({m_fp4_basis.group(1).strip()})",
                        m_fp4_basis.group(0),
                        1,
                        "prose_summary",
                        "FP4 sparsity basis stated only in page-1 prose",
                    )

            # Max wattage from prose when absent from table.
            # Keeps optional trailing qualifier (e.g. "without dGPU") so caveats stay visible.
            if row["power_env_max_w"] is None and row["max_power_consumption_w"] is None:
                m_pwr = re.search(
                    r"up to\s+(\d+(?:\.\d+)?)\s*W(?:\s+without\s+[A-Za-z0-9]+)?",
                    prose,
                    flags=re.IGNORECASE,
                )
                if m_pwr:
                    w_num = parse_number(m_pwr.group(1))
                    set_field(
                        "power_env_max_w",
                        w_num,
                        m_pwr.group(0),
                        1,
                        "prose_summary",
                        "prose-only wattage (review qualifier if present)",
                    )
                    quality_flags.append(f"Max power '{m_pwr.group(0)}' extracted from prose only")

            # Lifecycle duration from prose (generic "<N>-year lifecycle" pattern)
            if row["lifecycle_status"] is None:
                m_lc = re.search(r"\b(\d+-year\s+lifecycle(?:\s*\([^)]+\))?)", prose, flags=re.IGNORECASE)
                if m_lc:
                    set_field(
                        "lifecycle_status",
                        m_lc.group(1),
                        m_lc.group(1),
                        1,
                        "prose_summary",
                        "lifecycle stated only in page-1 prose",
                    )

            # Standard PCB/board form factors when omitted from table
            if row["form_factor"] is None:
                m_ff = re.search(
                    r"\b(E-?ATX|Micro-?ATX|Mini-?ITX|Pico-?ITX|Nano-?ITX|ATX|PC/104)\b",
                    prose,
                    flags=re.IGNORECASE,
                )
                if m_ff:
                    set_field(
                        "form_factor",
                        m_ff.group(1),
                        m_ff.group(1),
                        1,
                        "prose_summary",
                        "board form factor stated only in page-1 prose",
                    )

            # Generic device type category from prose when Device Type table row is absent
            if row["device_type"] is None:
                dt_label, dt_raw = extract_device_type_generic(prose)
                if dt_label:
                    set_field(
                        "device_type",
                        dt_label,
                        dt_raw,
                        1,
                        "prose_summary",
                        "no Device Type table row; matched generic category phrase in prose",
                    )

            # Storage protocol NVMe from prose
            m_nvme = re.search(r"\bNVMe\b", prose, flags=re.IGNORECASE)
            if m_nvme:
                storage_parts.append(("NVMe", m_nvme.group(0), 1, "prose_summary"))

            # Highest Ethernet speed from prose (case-sensitive 'Gb/s' avoids 'GB/s' memory bandwidth)
            if row["max_eth_speed"] is None:
                eth_speeds = [
                    (float(m.group(1)), m.group(0))
                    for m in re.finditer(r"\b(\d+(?:\.\d+)?)\s*(?:Gb/s|[Gg][Bb][Ee])\b", prose)
                ]
                if eth_speeds:
                    best_num, best_raw = max(eth_speeds, key=lambda item: item[0])
                    spd_label = f"{int(best_num) if best_num.is_integer() else best_num}GbE"
                    set_field(
                        "max_eth_speed",
                        spd_label,
                        best_raw,
                        1,
                        "prose_summary",
                        "highest Ethernet speed detected in page-1 prose",
                    )

            # Ethernet port count from prose when absent from table and no optical cage row exists.
            # Case-sensitive 'Gb/s' prevents matching 'GB/s' memory bandwidth values.
            if row["eth_port_count"] is None and row["sfp_qsfp_ports"] is None:
                m_cnt_eth = re.search(
                    r"\b([Dd]ual|[Qq]uad|(\d+)[xX])\s+(\d+(?:\.\d+)?)\s*(?:Gb/s|[Gg][Bb][Ee])\b",
                    prose,
                )
                if m_cnt_eth:
                    mult_word = m_cnt_eth.group(1).lower()
                    if mult_word == "dual":
                        cnt = 2
                    elif mult_word == "quad":
                        cnt = 4
                    else:
                        cnt = int(m_cnt_eth.group(2))
                    set_field(
                        "eth_port_count",
                        cnt,
                        m_cnt_eth.group(0),
                        1,
                        "prose_summary",
                        "port count parsed from generic multiplier + Ethernet speed in prose",
                    )

            # Wi-Fi standard from prose
            if row["wifi_bt"] is None:
                m_wifi = re.search(r"\b(Wi-?Fi\s*\d*[A-Z]*)\b", prose, flags=re.IGNORECASE)
                if m_wifi:
                    set_field(
                        "wifi_bt",
                        m_wifi.group(1),
                        m_wifi.group(1),
                        1,
                        "prose_summary",
                        "Wi-Fi standard stated only in page-1 prose",
                    )

            # PCIe generation from prose
            if row["pcie_max_gen"] is None:
                m_pcie = re.search(r"\bPCIe\s+Gen\s*(\d+)\b", prose, flags=re.IGNORECASE)
                if m_pcie:
                    set_field(
                        "pcie_max_gen",
                        int(m_pcie.group(1)),
                        m_pcie.group(0),
                        1,
                        "prose_summary",
                        "PCIe generation stated only in page-1 prose",
                    )

            # Generic prose highlights: fragments with units, standards, prices, or interfaces
            prose_notes.extend(extract_prose_highlights_generic(prose))

        # Combine storage notes cleanly with per-source audit rows
        if storage_parts:
            combined_storage = "; ".join(p[0] for p in storage_parts)
            row["storage_notes"] = combined_storage
            for label, raw_p, pg_p, zone_p in storage_parts:
                add_audit("storage_notes", label, raw_p, pg_p, zone_p, "component of storage_notes")

        # 4. Inferred manufacturer fallback when the table omits a Manufacturer row.
        # Generalizes to any vendor whose filename prefix matches the leading word of
        # its Compute Platforms value (e.g. "<VENDOR>_..." + "<VENDOR> <Platform>").
        if row["manufacturer"] is None and "_" in pdf_name:
            prefix = pdf_name.split("_", 1)[0]
            platform = str(row.get("compute_platform") or "")
            if prefix and platform.lower().startswith(prefix.lower()):
                set_field(
                    "manufacturer",
                    prefix,
                    pdf_name,
                    1,
                    "inferred_from_filename",
                    f"no Manufacturer row in table; inferred from '{prefix}_' filename prefix matching Compute Platforms",
                )
                quality_flags.append(
                    f"Manufacturer '{prefix}' inferred from filename (no Manufacturer row in table)"
                )

        # 5. Derived calculated metric: tops_per_watt (NOT extracted!)
        if row["ai_tops_base"] is not None:
            denom = None
            denom_col = None
            extra = ""
            if row["power_env_max_w"] is not None:
                denom = row["power_env_max_w"]
                denom_col = "power_env_max_w"
                if "without dgpu" in prose.lower():
                    extra = "; caveat: wattage prose says 'without dGPU'"
            elif row["max_power_consumption_w"] is not None:
                denom = row["max_power_consumption_w"]
                denom_col = "max_power_consumption_w"
                if row["poe_budget_w"] is not None:
                    extra = f"; caveat: system max power includes PoE budget ({row['poe_budget_w']} W)"
            if denom and denom > 0:
                tpw = round(float(row["ai_tops_base"]) / float(denom), 2)
                basis_note = f" ({row['ai_tops_basis']})" if row["ai_tops_basis"] else ""
                row["tops_per_watt"] = tpw
                add_audit(
                    "tops_per_watt",
                    tpw,
                    f"{row['ai_tops_base']} / {denom}",
                    1,
                    "calculated",
                    f"CALCULATED (not extracted): ai_tops_base{basis_note} / {denom_col}{extra}",
                )

        # 6. Rule-based anomaly & data-quality flags
        if row["ai_tops_basis"] and "dense" in row["ai_tops_basis"].lower():
            quality_flags.append(
                "AI TOPS explicitly INT8 dense (not directly comparable to sparse peak TOPS)"
            )
        if row["ai_tops_base"] is not None and row["ai_tops_basis"] is None:
            quality_flags.append("AI TOPS sparsity/precision basis not stated in datasheet")
        if row["ai_fp4_tflops"] is not None and row["ai_tops_base"] is None:
            quality_flags.append("Only FP4 TFLOPS reported (no INT8 TOPS row in datasheet)")
        if row["device_type"] is None:
            quality_flags.append("Device type not explicitly stated in datasheet")
        # PoE prose vs table ambiguity (generic check across any datasheet with optional PoE)
        if re.search(r"PoE\s+opt", prose, flags=re.IGNORECASE) and row["poe_supported"] == "Yes":
            poe_flag = (
                f"PoE ambiguity: prose mentions 'PoE opt' while table lists "
                f"PoE={row['poe_supported']}, PoE Port Count={row['poe_port_count']}"
            )
            quality_flags.append(poe_flag)
            # Attach warning note directly to the existing PoE audit rows too
            for ar in audit_rows:
                if ar["catalog_column"] in ("poe_supported", "poe_port_count"):
                    ar["confidence_note"] = (
                        (ar["confidence_note"] + "; " if ar["confidence_note"] else "")
                        + "PoE ambiguity: prose states '(PoE opt)'"
                    )
        # Dev kit form factor refers to module, not chassis
        if (
            row["device_type"] == "Developer Kit"
            and row["form_factor"]
            and row["length_mm"] is None
        ):
            quality_flags.append(
                f"Form factor '{row['form_factor']}' is the module footprint, not dev kit chassis dimensions"
            )
        # System-level completeness check for non-module/kit devices (no vendor name check)
        if row["device_type"] not in ("System-on-Module", "Developer Kit", "Board Kit"):
            missing_core = [
                lbl
                for col, lbl in [
                    ("memory_gb", "RAM"),
                    ("ai_tops_base", "TOPS"),
                    ("max_power_consumption_w", "wattage"),
                    ("lifecycle_status", "lifecycle status"),
                ]
                if row[col] is None
            ]
            if missing_core:
                quality_flags.append(f"Missing in datasheet: {', '.join(missing_core)}")

        # Commit prose_highlights and data_quality_flags with audit rows
        if prose_notes:
            hl_str = "; ".join(prose_notes)
            row["prose_highlights"] = hl_str
            add_audit(
                "prose_highlights",
                hl_str,
                "page-1 summary prose",
                1,
                "prose_summary",
                "aggregated notable prose-only specs",
            )

        if quality_flags:
            qf_str = "; ".join(quality_flags)
            row["data_quality_flags"] = qf_str
            add_audit(
                "data_quality_flags",
                qf_str,
                "rule-based quality checks",
                1,
                "calculated",
                "pipeline-generated anomaly/completeness flags (not extracted spec)",
            )

    return row, audit_rows, unmapped_rows


# ---------------------------------------------------------------------------
# Cross-sheet consistency checks (non-mutating: flags only!)
# ---------------------------------------------------------------------------
def add_cross_sheet_flags(
    records: list[dict[str, Any]],
    all_audit: list[dict[str, Any]],
) -> None:
    """Flag systems referencing paired modules not present among ingested SoM PDFs."""
    som_names = {
        r["product_name"].lower()
        for r in records
        if r.get("device_type") == "System-on-Module" and r.get("product_name")
    }
    for r in records:
        paired = r.get("paired_module")
        if paired and paired.lower() not in som_names:
            note = f"Paired module '{paired}' has no matching module PDF in ./datasheets"
            if r.get("data_quality_flags"):
                r["data_quality_flags"] = f"{r['data_quality_flags']}; {note}"
                # Update corresponding audit row value so it stays in exact sync
                for ar in all_audit:
                    if ar["product_id"] == r["product_id"] and ar["catalog_column"] == "data_quality_flags":
                        ar["normalized_value"] = r["data_quality_flags"]
                        break
            else:
                r["data_quality_flags"] = note
                all_audit.append(
                    {
                        "product_id": r["product_id"],
                        "catalog_column": "data_quality_flags",
                        "normalized_value": note,
                        "raw_value": paired,
                        "source_pdf": r["source_pdf"],
                        "source_page": 1,
                        "extraction_zone": "calculated",
                        "confidence_note": "cross-catalog reference check",
                    }
                )


# ---------------------------------------------------------------------------
# Excel writer with clean formatting
# ---------------------------------------------------------------------------
def style_sheet_table(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    header_fill_hex: str = "1F3864",
    freeze: str = "A2",
    special_header_fills: dict[str, str] | None = None,
) -> None:
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    default_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    zebra_fill = PatternFill(start_color="F5F7FA", end_color="F5F7FA", fill_type="solid")

    max_row = ws.max_row
    max_col = ws.max_column

    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        hdr = str(cell.value or "")
        fill = default_fill
        if special_header_fills and hdr in special_header_fills:
            hx = special_header_fills[hdr]
            fill = PatternFill(start_color=hx, end_color=hx, fill_type="solid")
        cell.fill = fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 28

    for r_idx in range(2, max_row + 1):
        is_zebra = (r_idx % 2) == 1
        for c_idx in range(1, max_col + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=(isinstance(cell.value, str) and len(cell.value) > 40))
            if is_zebra:
                cell.fill = zebra_fill

    # Auto-width capped sensibly
    for col_idx in range(1, max_col + 1):
        hdr = str(ws.cell(row=1, column=col_idx).value or "")
        max_len = len(hdr)
        for r_idx in range(2, min(max_row + 1, 200)):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)), 48))
        ws.column_dimensions[get_column_letter(col_idx)].width = max(12, min(max_len + 3, 50))

    ws.freeze_panes = freeze
    if max_row >= 1 and max_col >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"


def write_workbook(
    records: list[dict[str, Any]],
    audit_rows: list[dict[str, Any]],
    unmapped_rows: list[dict[str, Any]],
    output_path: Path,
) -> None:
    wb = openpyxl.Workbook()

    # --- Sheet 1: Catalog ---
    ws_cat = wb.active
    ws_cat.title = "Catalog"
    ws_cat.append(CATALOG_COLUMNS)
    for rec in records:
        ws_cat.append([rec.get(c) for c in CATALOG_COLUMNS])

    # Highlight calculated & meta columns subtly in header
    special_headers = {
        "tops_per_watt": "7F6000",  # muted amber = calculated
        "data_quality_flags": "7F6000",
        "product_id": "2E4053",
        "source_pdf": "2E4053",
        "source_pages": "2E4053",
    }
    style_sheet_table(ws_cat, header_fill_hex="1F3864", freeze="C2", special_header_fills=special_headers)

    # Number formatting for readability (values remain true ints/floats)
    for col_idx, col_name in enumerate(CATALOG_COLUMNS, start=1):
        if col_name == "tops_per_watt":
            fmt = "0.00"
        elif col_name in INT_COLUMNS:
            fmt = "#,##0"
        elif col_name in ("fp32_tflops_base", "fp32_tflops_super"):
            fmt = "0.###"
        elif col_name in NUMERIC_COLUMNS:
            fmt = "#,##0.##"
        else:
            continue
        for r_idx in range(2, ws_cat.max_row + 1):
            cell = ws_cat.cell(row=r_idx, column=col_idx)
            if isinstance(cell.value, (int, float)):
                cell.number_format = fmt

    # --- Sheet 2: Sources_Audit ---
    ws_aud = wb.create_sheet("Sources_Audit")
    audit_cols = [
        "product_id",
        "catalog_column",
        "normalized_value",
        "raw_value",
        "source_pdf",
        "source_page",
        "extraction_zone",
        "confidence_note",
    ]
    ws_aud.append(audit_cols)
    for ar in audit_rows:
        ws_aud.append([ar.get(c) for c in audit_cols])
    style_sheet_table(ws_aud, header_fill_hex="2C5F2D", freeze="A2")

    # --- Sheet 3: Unmapped_Attributes ---
    ws_unm = wb.create_sheet("Unmapped_Attributes")
    unm_cols = [
        "product_id",
        "source_pdf",
        "source_page",
        "spec_type",
        "attribute",
        "raw_value",
        "reason",
    ]
    ws_unm.append(unm_cols)
    for ur in unmapped_rows:
        ws_unm.append([ur.get(c) for c in unm_cols])
    style_sheet_table(ws_unm, header_fill_hex="6B3A2E", freeze="A2")

    # --- Sheet 4: Readme ---
    ws_rm = wb.create_sheet("Readme")
    readme_lines = [
        ("Jetson / IGX Datasheet Catalog", ""),
        ("Generated", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Pipeline", "ingest.py — deterministic Python (pdfplumber + regex/rules, NO LLM/AI calls)"),
        ("Source Folder", "./datasheets"),
        ("Products Ingested", len(records)),
        ("Total Catalog Columns", len(CATALOG_COLUMNS)),
        ("Sources_Audit Rows", len(audit_rows)),
        ("Unmapped_Attributes Rows", len(unmapped_rows)),
        ("", ""),
        ("Sheets Overview", ""),
        ("Catalog", "One row per product, normalized numeric columns stored as numbers, AutoFilter enabled, header + product_id/product_name frozen."),
        ("Sources_Audit", "Cell-level provenance: every non-blank non-meta Catalog cell has at least one row with raw_value, source_pdf, source_page, extraction_zone, and confidence_note."),
        ("Unmapped_Attributes", "Raw PDF table rows not mapped to a dedicated column (ecosystem metadata and redundant boolean I/O presence flags)."),
        ("Readme", "Pipeline documentation and Catalog column dictionary."),
        ("", ""),
        ("Header Color Key (Catalog)", ""),
        ("Dark Blue (#1F3864)", "Extracted datasheet spec columns"),
        ("Amber (#7F6000)", "Calculated / pipeline-generated columns (tops_per_watt, data_quality_flags) — NOT directly extracted"),
        ("Slate (#2E4053)", "Structural provenance/meta keys (product_id, source_pdf, source_pages)"),
        ("", ""),
        ("Key Extraction Rules & Anomalies Handled", ""),
        ("Blank values", "Blank means NOT stated in the datasheet. Module specs are never copied into partner systems."),
        ("Manufacturer (NVIDIA)", "NVIDIA PDFs omit a Manufacturer row; 'NVIDIA' is flagged with extraction_zone='inferred_from_filename'."),
        ("Dense vs Sparse TOPS", "ai_tops_basis captures sparsity/precision (e.g. Neousys NRU-120S is INT8 dense, not directly comparable to sparse TOPS)."),
        ("FP4 vs INT8 TOPS", "Blackwell FP4 TFLOPS stored separately in ai_fp4_tflops / ai_fp4_basis; never merged into ai_tops_base."),
        ("Super Mode", "Separate columns for Super-mode TOPS, FP32 TFLOPS, memory bandwidth, and power envelope."),
        ("Thermal Semantics", "Ambient device operating temps (op_temp_min_c/max_c) are kept separate from module TTP and junction (Tj) limits."),
        ("Calculated tops_per_watt", "Computed as ai_tops_base / max_w (power_env_max_w or max_power_consumption_w); blank when TOPS or wattage is missing. Flagged as extraction_zone='calculated' with caveats (e.g. PoE budget or 'without dGPU')."),
        ("PoE Ambiguity", "Seeed reComputer Industrial J2012 prose says '(PoE opt)' while table lists PoE=Yes / 1 port; flagged in both data_quality_flags and Sources_Audit."),
        ("Prose-Only Facts", "Part numbers, ECC, CPU microarchitectures, 10-year lifecycle, 125 W w/o dGPU, ConnectX-7, BMC, price, etc. extracted via regex with extraction_zone='prose_summary'."),
        ("", ""),
        ("Catalog Column Dictionary", ""),
        ("column_name", "group | type | unit | description"),
    ]
    for k, v in readme_lines:
        ws_rm.append([k, v])
    for col_name, grp, dtype, unit, desc in SCHEMA:
        ws_rm.append([col_name, f"{grp} | {dtype} | {unit} | {desc}"])

    ws_rm.column_dimensions["A"].width = 30
    ws_rm.column_dimensions["B"].width = 96
    ws_rm["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F3864")
    for r_idx in (10, 16, 21, 32):
        ws_rm.cell(row=r_idx, column=1).font = Font(name="Calibri", size=11, bold=True, color="1F3864")
    for r_idx in range(1, ws_rm.max_row + 1):
        ws_rm.cell(row=r_idx, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rm.cell(row=33, column=1).font = Font(name="Calibri", size=10, bold=True)
    ws_rm.cell(row=33, column=2).font = Font(name="Calibri", size=10, bold=True)

    wb.save(output_path)


# ---------------------------------------------------------------------------
# Coverage report
# ---------------------------------------------------------------------------
def print_coverage_report(
    records: list[dict[str, Any]],
    unmapped_rows: list[dict[str, Any]],
) -> None:
    tracked_cols = [c for c in CATALOG_COLUMNS if c not in META_COLUMNS]
    total = len(tracked_cols)
    print("\n=== COVERAGE REPORT ===")
    print(f"Products processed: {len(records)} | Non-meta catalog fields: {total}")
    print(f"{'product_id':<46} {'filled':>6} / {total:<3} {'pct':>6}")
    print("-" * 66)
    for rec in records:
        filled = sum(1 for c in tracked_cols if rec.get(c) is not None and rec.get(c) != "")
        pct = 100.0 * filled / total
        print(f"{rec['product_id']:<46} {filled:>6} / {total:<3} {pct:>5.1f}%")

    print(f"\n=== UNMAPPED ATTRIBUTES ({len(unmapped_rows)} rows) ===")
    if not unmapped_rows:
        print("None.")
    else:
        for ur in unmapped_rows:
            print(
                f"  [{ur['source_pdf']} p.{ur['source_page']}] "
                f"{ur['spec_type']} | {ur['attribute']} = {ur['raw_value']!r}  -- {ur['reason']}"
            )


# ---------------------------------------------------------------------------
# Main entrypoint
# ---------------------------------------------------------------------------
def main() -> int:
    if not DATASHEETS_DIR.exists():
        print(f"Error: datasheets directory not found: {DATASHEETS_DIR}", file=sys.stderr)
        return 1

    pdf_files = sorted(DATASHEETS_DIR.glob("*.pdf"), key=lambda p: p.name.lower())
    if not pdf_files:
        print(f"Error: no PDF files found in {DATASHEETS_DIR}", file=sys.stderr)
        return 1

    records: list[dict[str, Any]] = []
    all_audit: list[dict[str, Any]] = []
    all_unmapped: list[dict[str, Any]] = []

    for pdf_path in pdf_files:
        rec, aud, unm = extract_datasheet(pdf_path)
        records.append(rec)
        all_audit.extend(aud)
        all_unmapped.extend(unm)

    add_cross_sheet_flags(records, all_audit)
    write_workbook(records, all_audit, all_unmapped, OUTPUT_XLSX)

    print(f"Wrote {OUTPUT_XLSX} ({len(records)} products, {len(all_audit)} audit rows, {len(all_unmapped)} unmapped rows).")
    print_coverage_report(records, all_unmapped)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
