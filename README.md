# jetson-catalog-agent

Datasheets in, agent-ready Excel catalog out — deterministic Python extraction with **no LLM in the pipeline**.

## How to Run

### Windows (PowerShell)

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
# Place datasheet PDFs in ./datasheets
python ingest.py
python validate.py
```

### macOS / Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
# Place datasheet PDFs in ./datasheets
python ingest.py
python validate.py
```

`python ingest.py` parses every `*.pdf` in `./datasheets`, writes `catalog.xlsx`, and prints a per-product coverage report plus all unmapped table rows. `python validate.py` runs integrity checks on `catalog.xlsx` and exits `0` when all pass.

---

## End-to-End Workflow

```mermaid
flowchart LR
    A["./datasheets/*.pdf (20 PDFs)"] --> B["pdfplumber: Page 1 title & prose crop"]
    A --> C["pdfplumber: Table extraction (all pages)"]
    B --> D["Generic regex extractors (prose_summary)"]
    C --> E["Curated schema mapper & unit/range parsers"]
    C --> F["Unmapped_Attributes logger"]
    D --> G["Normalized Catalog row (86 cols)"]
    E --> G
    G --> H["Calculated tops_per_watt & anomaly flags"]
    H --> I["Cross-sheet paired-module check"]
    I --> J["catalog.xlsx (4 sheets)"]
    F --> J
    J --> K["validate.py integrity checks"]
```

---

## Catalog Format (`catalog.xlsx`)

### Sheets

| Sheet | Contents |
|---|---|
| `Catalog` | One row per product (**20 rows × 86 columns**: 83 non-meta fields + 3 meta keys). Numeric columns stored as true `int`/`float` (never text), AutoFilter enabled, header + `product_id`/`product_name` frozen (`C2`). |
| `Sources_Audit` | Cell-level provenance (**593 rows**): `product_id`, `catalog_column`, `normalized_value`, `raw_value`, `source_pdf`, `source_page`, `extraction_zone`, `confidence_note`. Every non-blank non-meta cell in `Catalog` has at least one row here. |
| `Unmapped_Attributes` | Preserves raw table rows not mapped to a dedicated column (**30 rows**: ecosystem metadata and redundant boolean I/O presence flags) with a `reason` column so nothing is silently dropped. |
| `Readme` | In-workbook metadata, header color key (dark blue = extracted, amber = calculated/flags, slate = meta), anomaly rules, and full 86-column dictionary. |

### Key Column Groups & Why They Exist

| Group | Key Columns | Filtering & Comparison Use Case |
|---|---|---|
| **Identity & Classification** | `product_id`, `product_name`, `manufacturer`, `product_line`, `device_type`, `compute_platform`, `module_family`, `paired_module`, `part_number`, `lifecycle_status`, `jetpack_sdk` | Separates modules, dev kits, board kits, and partner edge systems; isolates NVIDIA vs. partner hardware; distinguishes pin-compatible SKUs (`IGX T5000` vs. `Jetson T5000`); filters out `EOL` products for procurement. |
| **AI Performance & Compute** | `ai_tops_base`, `ai_tops_super`, `ai_tops_basis`, `ai_fp4_tflops`, `ai_fp4_basis`, `fp32_tflops_base`, `fp32_tflops_super`, `gpu_architecture`, `cuda_cores`, `tensor_cores`, `nvdla_engines`, `cpu_cores`, `cpu_architecture` | Enables fair cross-generation comparison (Maxwell → Blackwell). Keeps **Super mode**, **FP4 TFLOPS**, and **dense vs. sparse INT8 TOPS** in separate columns so headline peak numbers are never conflated. |
| **Calculated Efficiency** | `tops_per_watt` | Convenience metric (`ai_tops_base / max_w`) for quick sorting. Shaded amber in the header and audited with `extraction_zone = "calculated"` plus denominator caveats (e.g., PoE budget or `"without dGPU"`). |
| **Memory & Storage** | `memory_gb`, `memory_type`, `memory_ecc`, `memory_bw_gb_s_base`, `memory_bw_gb_s_super`, `onboard_storage_gb`, `storage_notes` | Filters model RAM requirements (4–128 GB), ECC support, Super-mode bandwidth increases (`68` → `102 GB/s`), and NVMe / 2.5" drive bay availability. |
| **Power & Thermal** | `power_env_min_w`/`max_w`, `power_env_super_min_w`/`max_w`, `power_input_min_v`/`max_v`, `max_power_consumption_w`, `poe_supported`/`standard`/`budget_w`/`port_count`, `cooling_type`, `op_temp_min_c`/`max_c`, `op_temp_condition`, `module_max_ttp_c`, `module_max_tj_c` | Separates module power envelopes (W) from industrial DC input voltage (V), PoE budgets, and system max wattage. Keeps **ambient device operating temp** separate from module **TTP** and **junction (Tj)** thermal limits. |
| **Mechanical, Ruggedness & Compliance** | `form_factor`, `length_mm`, `width_mm`, `height_mm`, `weight_g`, `ip_rating`, `mounting_type`, `shock_rating`, `vibration_rating`, `humidity_rating`, `certifications`, `application_domain` | Supports enclosure-fit, weight, ingress protection (`IP67`/`IP40`), DIN-rail/wall-mount, shock/vibration (`MIL-STD-810G`, `IEC 60068`), and vertical certification (`EN50155`) filters. |
| **Interfaces & Connectivity** | `eth_port_count`, `max_eth_speed`, `sfp_qsfp_ports`, `usb_port_count`, `serial_port_count`, `can_port_count`, `dio_total_ch`/`in_ch`/`out_ch`, `mipi_cam_inputs`, `gmsl_cam_inputs`, `m2_slot_count`/`keys`, `mpcie_slot_count`, `pcie_max_gen`, `sim_slot`, `hdmi`, `displayport`, `sd_tf_card`, `wifi_bt`, `cellular` | Matches robotics and edge-AI builds to camera buses (MIPI CSI vs. GMSL2), Ethernet speeds (1GbE–100GbE), expansion slots, industrial I/O, and wireless connectivity. |
| **Notes & Provenance** | `prose_highlights`, `data_quality_flags`, `source_pdf`, `source_pages` | Captures technical prose fragments (units, standards, prices, interfaces), flags anomalies (PoE ambiguity, missing baseline specs, unlinked paired module), and links directly to the source PDF/pages. |

### Design Choices & Integrity Rules

- **Curated core schema + `Unmapped_Attributes`:** Rather than dynamically minting a new column for every unseen label (which fractures filtering and breaks downstream agents), `Catalog` uses a fixed, intentional schema for stable comparison. Any table row outside that schema — ecosystem metadata or redundant boolean I/O flags — is captured in `Unmapped_Attributes` with its raw value, PDF, page, and reason.
- **Blank = not stated:** Specs missing from a PDF remain blank. Module specs are never copied into partner systems or inferred from similar SKUs.
- **Explicit inference & calculation:** When a PDF omits a `Manufacturer` row, `ingest.py` checks whether the filename prefix before `_` matches the start of `Compute Platforms` and records `extraction_zone = "inferred_from_filename"`. Derived values (`tops_per_watt`, `data_quality_flags`) are marked `extraction_zone = "calculated"`.
- **No conflated performance modes:** Super mode, FP4 TFLOPS, and dense-vs-sparse INT8 TOPS occupy separate columns.
- **Generic prose extraction:** Prose parsing uses domain-generic patterns (core-count neighbor tokens, units, standards, prices, generic interfaces) rather than hardcoded product names, filenames, or expected values.

---

## Coverage Summary (Current Refactored Run)

Run: `python ingest.py` → `python validate.py`  
Result: **20 products · 86 columns (83 non-meta) · 593 `Sources_Audit` rows · 30 `Unmapped_Attributes` rows · VALIDATION PASSED**.

**Audit breakdown by `extraction_zone` (593 total):**
- `table`: **471**
- `prose_summary`: **54**
- `calculated`: **33** (`tops_per_watt` and `data_quality_flags`)
- `title`: **20**
- `inferred_from_filename`: **15**

| Cohort | Products | Fields Filled / 83 | Coverage |
|---|---:|---:|---:|
| **Partner Systems** | 5 | 34–52 / 83 | **41.0% – 62.7%** |
| **NVIDIA Modules / Kits** | 15 | 20–29 / 83 | **24.1% – 34.9%** |

**Per-product breakdown:**
- **Partner systems (5):** `neousys-nru-120s` **52/83 (62.7%)**, `seeed-studio-recomputer-industrial-j2012` **52/83 (62.7%)**, `aetina-aib-mn33-s1` **50/83 (60.2%)**, `vecow-eac-2100` **45/83 (54.2%)**, `ai-blox-blox-mx1010-1` **34/83 (41.0%)**.
- **NVIDIA modules / kits (15):** `nvidia-jetson-orin-nx-16gb` **29/83 (34.9%)**, `nvidia-jetson-orin-nano-8gb` **28/83 (33.7%)**, `nvidia-jetson-orin-nano-super-developer-kit` **28/83 (33.7%)**, `nvidia-jetson-agx-orin-32gb` **27/83 (32.5%)**, `nvidia-igx-thor-developer-kit-mini` **24/83 (28.9%)**, `nvidia-jetson-agx-orin-64gb` **24/83 (28.9%)**, `nvidia-jetson-agx-xavier-32gb` **24/83 (28.9%)**, `nvidia-jetson-xavier-nx-16gb` **24/83 (28.9%)**, `nvidia-jetson-agx-orin-industrial` **23/83 (27.7%)**, `nvidia-jetson-agx-thor-t5000` **23/83 (27.7%)**, `nvidia-igx-t5000` **22/83 (26.5%)**, `nvidia-jetson-tx2` **22/83 (26.5%)**, `nvidia-igx-orin-700` **21/83 (25.3%)**, `nvidia-jetson-t4000` **21/83 (25.3%)**, `nvidia-jetson-nano` **20/83 (24.1%)**.

**Why partner systems have nearly double the coverage:**  
The 83-column schema spans both **silicon specs** (NVIDIA datasheets: CUDA/Tensor/NVDLA cores, memory type/bandwidth, TTP/Tj limits) and **system-integration specs** (partner datasheets: 20+ I/O ports, PoE, storage, chassis dimensions, weight, IP/shock/vibration, humidity, mounting, certifications, JetPack SDK, Wi-Fi/cellular). Partner PDFs span 2 pages (34–52 table rows), while NVIDIA PDFs span 1 page (10–19 table rows). Lower fill % reflects genuine sparsity in the source PDFs, not missed extraction.

**Unmapped attributes (30 rows, all from the 5 partner PDFs):**
- **9 `Ecosystem` rows** (`Marketplace Listings`, `Partner Programs`) — no dedicated column in the catalog schema.
- **21 boolean `I/O` presence flags** (`CAN Bus`, `M.2 Slot`, `mPCIe`, `Digital IO`, `Serial COM`) — redundant with count columns (except `AI Blox MX1010-1`'s `M.2 Slot: Yes`, which omits a count column).

---

## Limitations, Fragility & Where an LLM Would Help

### Where Extraction Fell Short
- **Isolated prose clauses dropped by generic highlight rules:** After removing product-specific keyword lists, 6 standalone clauses lacking a unit, standard, price, or generic interface token are no longer captured in `prose_highlights`:
  - `functional safety` (`IGX Orin 700`)
  - `safety MCU` (`IGX Thor Developer Kit Mini`)
  - `extended temp` (`Jetson AGX Orin Industrial`)
  - `dual NVDEC/NVENC` and `MIG-capable` (`Jetson AGX Thor T5000`)
  - `reference carrier compatible with all Orin NX/Orin Nano modules` (`Jetson Orin Nano Super Developer Kit`)
- **Unlabeled 3D dimension axes:** `length_mm`, `width_mm`, `height_mm` take the 1st, 2nd, and 3rd values from `A × B × C mm`. Datasheets do not declare axis order (e.g., `AI Blox MX1010-1` lists `115 × 41 × 227.2 mm`, where `41 mm` is likely height/thickness, not width).
- **Generic `device_type` phrasing loses nuance:** Removing compound phrase rules simplified `Aetina AIB-MN33-S1` to `Carrier Board` (instead of `Carrier Board + Module Platform`) and `Seeed J2012` to `Edge AI Computer` (instead of `Industrial`).
- **Complex text fields remain unparsed:** `certifications`, `shock_rating`, `vibration_rating`, `m2_keys`, and `prose_highlights` stay free text rather than normalized tag lists.
- **Ambiguities flagged, not resolved:** Conflicts like `Seeed J2012`'s `"PoE opt"` vs. `PoE Port Count: 1` are surfaced for human review rather than adjudicated.

### What Breaks If Datasheet Layouts Change
All 20 PDFs share a single clean template (`Title → summary prose → Specifications → 3-column bordered table`). On real-world multi-vendor PDFs, rule-based parsing will degrade or break on:
- **Multi-column layouts** or borderless/whitespace-aligned tables (`pdfplumber.extract_tables()` may miss cells or merge rows).
- **Renamed attributes or missing `Spec type` column** (e.g., `"RAM"`/`"DRAM"` instead of `"Memory"`, `"TDP"` instead of `"Power Envelope"`, `"Input Voltage"` instead of `"Power Input"`).
- **Multi-SKU comparison matrices**, nested sub-tables, footnotes, and superscripts.
- **Scanned / image-only PDFs** lacking an embedded text layer (require OCR first).
- **Specs embedded only in hardware diagrams or callout icons** (e.g., labeled front/rear I/O photos).

### Where an LLM Would Have Helped
- **Semantic attribute mapping** from unseen vendor synonyms into the canonical schema registry.
- **Context-aware prose extraction** (separating primary P/N vs. compatible P/N, resolving pronouns like `"pin-compatible with it"`, capturing nuanced qualifiers such as `"functional safety"` or `"extended temp"` without keyword lists, and distinguishing dGPU-inclusive TOPS from no-dGPU wattage).
- **Structured normalization** of messy compliance/ruggedness strings (`MIL-STD-810G, Method 516.7, Procedure I`) into queryable tags.
- **Conflict explanation & triage** — summarizing *why* prose and table conflict before routing to a human reviewer.

---

## Self-Review

Reviewing the refactored `catalog.xlsx`, here is what stood out and what I would change in v2:

1. **`IGX Orin 700` `tops_per_watt = 13.64`:** Computing `1,705 TOPS / 125 W` faithfully uses the datasheet values and attaches a `"without dGPU"` caveat in `Sources_Audit`, *but* it can mislead users sorting by `tops_per_watt` if the peak TOPS figure assumes a dGPU. **Change:** suppress `tops_per_watt` (leave blank) when wattage carries a `"without dGPU"` qualifier, or add a `tops_per_watt_caveat` column.
2. **Axis-neutral dimensions:** Mapping unannotated `A × B × C` values to `length_mm`/`width_mm`/`height_mm` implies axis labels the PDF didn't provide. **Change:** store `dimensions_raw_mm` alongside `dim_1_mm`/`dim_2_mm`/`dim_3_mm` (or sorted min/mid/max) unless axes are explicitly labeled.
3. **Noisy `prose_highlights` overlap:** Generic unit matching now captures prose fragments that duplicate table values (e.g., `up to 200 INT8 TOPS (sparse); 15–40W` on `AGX Orin 32GB`) and one clause with a dangling pronoun (`"pin-compatible with it"`). **Change:** deduplicate fragments already represented in numeric table cells, and add generic signal terms (`safety`, `extended/wide temp`, `compatible with`) if those clauses matter.
4. **Wide single sheet (86 columns):** Optimal for AutoFilter and agent querying, dense for human side-by-side browsing. **Change:** add a compact `Summary_View` sheet (~20 core columns) linking directly to `Catalog`.
5. **Minor internal wording cleanup in `ingest.py`:** While prose extraction is now generic with zero product names in code logic, the `Readme` sheet builder and `SCHEMA` descriptions inside `ingest.py` still cite example product names in documentation strings. **Change:** move documentation text out into an external schema YAML file when scaling beyond this dataset.
6. **Expanded `validate.py` sanity checks:** Add numeric bounds checks (`op_temp_min_c < op_temp_max_c`, `memory_gb > 0`, `power_env_min_w <= power_env_max_w`) and round-trip equality checks for single-source `Sources_Audit` values.

---

## Automation Plan for Many Companies

Scaling from 20 uniform PDFs to hundreds of heterogeneous vendor datasheets:

1. **Template & Layout Detection**
   - Fingerprint incoming PDFs before parsing (page count, table geometry, text-layer ratio to detect scanned docs needing OCR, repeating header signatures).
   - Route known vendor templates to fast deterministic parsers; route novel layouts to a layout-aware OCR/table fallback (plus optional schema-constrained LLM extraction with strict JSON validation).
2. **Central Schema Registry**
   - Store canonical columns, types, units, conversion rules (`GFLOPS → TFLOPS`, `kg → g`), semantic tags (ambient vs. TTP vs. Tj), and vendor attribute aliases in a versioned YAML/JSON registry.
   - Manage schema evolution via PRs with regression tests so downstream Excel consumers never break.
3. **Confidence Scoring**
   - Assign a `0.0–1.0` score per extracted cell based on source zone (exact table cell > generic prose regex > OCR/LLM/inferred), unit-parse certainty, and cross-field agreement (e.g., PoE prose/table mismatch lowers confidence).
4. **Human Review Queue**
   - Route low-confidence values, recurring `Unmapped_Attributes`, failed range/sanity checks, and prose/table conflicts to a lightweight review queue.
   - Store reviewer overrides in a separate corrections table (never mutating raw extractions) so re-ingestion stays deterministic and reproducible.
5. **Scheduled Re-Ingestion**
   - Poll vendor datasheet sources on a schedule (weekly/monthly), hash each PDF (`SHA-256`), skip unchanged files, archive previous revisions, and re-ingest only new or updated PDFs.
6. **Diff Reports**
   - Emit an automated Markdown/CSV/notification diff comparing each catalog release against the previous snapshot: added/removed SKUs, changed specs (`Active → EOL`, JetPack updates, revised power envelopes), new unmapped attributes, and coverage deltas.
