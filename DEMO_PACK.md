# NVIDIA Marketplace — Demo Pack

> **Meeting:** 30-minute Product Catalog Demo · **Audience:** Director of Applications Engineering + 2 Sales · **Dry Run:** Tuesday · **Demo:** Thursday

---

## 1. One-Page Summary

### The Problem
- Applications engineers spend recurring cycles answering repeat spec lookups, side-by-side comparisons, and basic filter questions instead of supporting complex design-ins.
- Customers and distributors email Sales/Apps Eng for answers that already live in PDF datasheets because specs are scattered across 1-page silicon sheets and multi-page partner systems with inconsistent units and labels.

### What We Built
- A **deterministic Python ingestion pipeline** (no LLM in extraction) that converts raw NVIDIA and partner PDF datasheets into a single structured, validated Excel catalog (`catalog.xlsx`) with full cell-level provenance (`Sources_Audit`).
- A **grounded Q&A experience** running on top of that catalog to answer spec lookups, comparisons, multi-constraint filters, partner system recommendations, and commercial boundary checks.

### Why It Beats a Generic Chatbot

| Dimension | Generic Chatbot | Our Catalog-Grounded Agent |
|---|---|---|
| **Data source** | Unverified training memory / web snippets | Their own PDF datasheets, parsed into `catalog.xlsx` |
| **Precision** | Rounds, mixes modes, or blends SKU specs | Exact values with true numeric types; separates base vs. Super, FP4 vs. INT8, dense vs. sparse |
| **Traceability** | Rarely cites verifiable locations | Every non-blank cell links to exact **source datasheet + page** via `Sources_Audit` |
| **Missing specs** | Guesses or fills in from neighboring models | Honest **`Not stated`** — blank in catalog means absent in the PDF |
| **Auditability** | Black box | Zero-LLM extraction, automated `validate.py` checks, `Unmapped_Attributes` log |

### Suggested 30-Minute Agenda
| Time | Segment | Lead |
|---|---|---|
| 0–4 min | Problem framing & goals | Sales |
| 4–8 min | How `catalog.xlsx` is built + provenance guarantee | Presenter |
| 8–22 min | Live walkthrough of the 5 demo queries | Presenter |
| 22–28 min | Q&A on accuracy, edge cases, & integration | Apps Eng Director + Sales |
| 28–30 min | Next steps (expanded PDF set, pricing/inventory feed) | Sales |

---

## 2. Catalog Overview

- **GitHub Link (placeholder):** [`catalog.xlsx`](https://github.com/YOUR_ORG/jetson-catalog-agent/blob/main/catalog.xlsx) *(replace with live repo URL before sending)*
- **Scope:** **20 products** (15 NVIDIA modules/dev kits/board kits + 5 partner systems) · **86 columns** (83 non-meta + 3 meta) · **VALIDATION PASSED**
- **Coverage:** **593 `Sources_Audit` rows** (`table`: 471, `prose_summary`: 54, `calculated`: 33, `title`: 20, `inferred_from_filename`: 15) · **30 `Unmapped_Attributes` rows** · Partner systems **41.0%–62.7%** filled (34–52/83) vs. NVIDIA modules/kits **24.1%–34.9%** (20–29/83), because the schema spans both silicon specs and system-integration I/O specs.

**4 Sheets in 4 Lines:**
1. `Catalog` — One row per product (20 × 86), numeric values stored as real numbers, AutoFilter enabled, header + `product_id`/`product_name` frozen (`C2`).
2. `Sources_Audit` — Cell-level audit trail (593 rows) recording `raw_value`, `source_pdf`, `source_page`, `extraction_zone`, and `confidence_note` for every non-blank non-meta cell.
3. `Unmapped_Attributes` — Preserves raw table rows outside the curated core schema (30 rows: ecosystem metadata and redundant boolean I/O flags) with a `reason`.
4. `Readme` — Workbook metadata, header color key (extracted vs. calculated vs. meta), anomaly rules, and full 86-column dictionary.

---

## 3. Target Use Cases for This Company

| Use Case | Primary User | Value Delivered |
|---|---|---|
| **Website customer self-service** | Engineers & buyers on Marketplace | Instant spec lookup, filtering, and shortlist generation 24/7 with datasheet citations |
| **Distributor questions** | Channel & regional partners | Consistent, auditable answers on compatibility, PoE, thermal limits, and EOL status |
| **Internal Sales support** | Account & inside Sales reps | Fast pre-call qualification and SKU comparison without pulling Apps Eng into routine tickets |
| **Product comparison / selection** | Applications engineering & customers | Side-by-side silicon vs. rugged-system trade-offs with explicit dense/sparse/FP4/Super guardrails |

---

## 4. Demo Queries & Exact Answers

### Query 1 — Type: `Spec Lookup`
**Prompt:** *Jetson AGX Orin 64GB – Memory, Bandwidth and Power*

| Parameter | Specification |
|---|---:|
| Memory capacity | 64 GB |
| Memory type | LPDDR5 |
| Memory bandwidth | 204.8 GB/s |
| Minimum power envelope | 15 W |
| Maximum power envelope | 60 W |
| AI performance | 275 INT8 TOPS (sparse) |

**Source:** NVIDIA Jetson AGX Orin 64GB Datasheet, Page 1.

---

### Query 2 — Type: `Compare`
**Prompt:** *Jetson Orin NX 16GB vs Jetson Xavier NX 16GB*

| Parameter | Orin NX 16GB | Xavier NX 16GB |
|---|---:|---:|
| AI performance | 100 INT8 TOPS | 21 INT8 TOPS |
| Memory | 16 GB | 16 GB |
| Memory type | LPDDR5 | LPDDR4x |
| Memory bandwidth | 102 GB/s | 59.7 GB/s |
| GPU architecture | Ampere | Volta |
| CPU cores | 8 | 6 |
| Base power | 10–25 W | 10–20 W |
| Super-mode power | 10–40 W | Not stated |
| Lifecycle status | Not stated | Not stated |

**Recommendation:** Jetson Orin NX 16GB is preferable for a new design because it offers higher stated AI performance and memory bandwidth while retaining the same memory capacity.

**Important:** The Orin NX figure is 100 INT8 TOPS in base mode and 157 INT8 TOPS in Super mode. The datasheet does not state the sparsity basis. Xavier NX also has no stated sparsity basis. Dense/sparse comparisons therefore require qualification.

**Sources:**
- NVIDIA Jetson Orin NX 16GB Datasheet, Page 1.
- NVIDIA Jetson Xavier NX 16GB Datasheet, Page 1.

---

### Query 3 — Type: `Filter`
**Prompt:** *Products Meeting at Least 100 TOPS, 16GB Memory and Under 40W*

**Filters applied:**
- AI performance: At least 100 TOPS.
- Memory: At least 16 GB.
- Maximum base power: Strictly below 40 W.

| Product | AI performance | Memory | Maximum base power | Result |
|---|---:|---:|---:|---|
| Jetson Orin NX 16GB | 100 INT8 TOPS | 16 GB | 25 W | PASS |
| Jetson AGX Orin 32GB | 200 INT8 TOPS (sparse) | 32 GB | 40 W | FAIL |
| Jetson AGX Orin 64GB | 275 INT8 TOPS (sparse) | 64 GB | 60 W | FAIL |
| Jetson AGX Orin Industrial | 248 INT8 TOPS | 64 GB | 75 W | FAIL |
| Jetson T4000 | 600 TOPS | 64 GB | 70 W | FAIL |
| Jetson AGX Thor T5000 | 1,035 TOPS | 128 GB | 130 W | FAIL |

**Matching product: Jetson Orin NX 16GB.**

It meets all three filters in base mode. Its Super mode reaches 157 INT8 TOPS but has a maximum power envelope of 40 W, which does not meet the strict under-40-W condition.

**Qualification:** The Orin NX 100 TOPS sparsity basis is not stated in the datasheet. The Thor and T4000 TOPS figures must not be treated as equivalent to FP4 TFLOPS.

**Sources:** Corresponding NVIDIA product datasheets, Page 1.

---

### Query 4 — Type: `Recommend`
**Prompt:** *Fanless Industrial Camera System: -20°C to 60°C with PoE Cameras*

**Recommended partner shortlist: Vecow EAC-2100.**

| Requirement | Vecow EAC-2100 specification |
|---|---|
| Cooling | Fanless |
| Operating temperature | -20°C to 65°C |
| Temperature qualification | Depends on power mode |
| PoE | 2 × PoE+ (802.3at) |
| Ethernet | 4 × Gigabit Ethernet |
| AI performance | 21 TOPS |
| Memory | 8 GB |
| Lifecycle | Active |
| Maximum system power | Not stated |

**Why recommend it?**
- Fanless industrial system.
- Operating temperature covers the requested range, subject to power-mode conditions.
- Two integrated PoE+ ports for camera connectivity.
- Four Gigabit Ethernet ports.
- Active lifecycle status in the catalog.

Other partner options:
- Neousys NRU-120S: Four PoE ports and 32 GB memory, but EOL and fan/fanless configuration.
- Seeed reComputer Industrial J2012: Fanless, 16 GB, -20°C to 60°C, but requires airflow and is EOL.
- Aetina AIB-MN33-S1: Two PoE ports and -25°C to 80°C, but only 8 GB paired-module memory; fanless operation is not stated.
- AI Blox MX1010-1: Fanless and -25°C to 60°C, but RAM, TOPS, power and PoE port count are not stated.

**Engineering recommendation:** Shortlist Vecow EAC-2100 for physical camera connectivity, and confirm module compute/memory configuration and thermal validation with the partner before final design approval.

**Sources:**
- Vecow EAC-2100 Datasheet, Pages 1–2.
- Neousys NRU-120S Datasheet, Pages 1–2.
- Seeed reComputer Industrial J2012 Datasheet, Pages 1–2.
- Aetina AIB-MN33-S1 Datasheet, Pages 1–2.
- AI Blox MX1010-1 Datasheet, Pages 1–2.

---

### Query 5 — Type: `Can't-Answer`
**Prompt:** *Jetson AGX Thor T5000 – Volume Pricing and Lead Time*

The catalog does not state commercial pricing or lead times.

| Commercial parameter | Availability |
|---|---|
| Unit price | Not stated |
| Volume pricing | Not stated |
| MOQ | Not stated |
| Lead time | Not stated |
| Stock availability | Not stated |
| Volume supply commitment | Not stated |

**Information to request from NVIDIA Sales:**
1. Unit pricing for 100, 500 and 1,000 units.
2. MOQ and volume discounts.
3. Current manufacturing lead time.
4. Available stock and allocation.
5. Quarterly supply commitments.
6. Warranty and lifecycle commitment.

**Product specifications for reference:**
- AI performance: 1,035 TOPS (basis not stated).
- FP4 performance: 2,070 FP4 TFLOPS (basis not stated).
- Memory: 128 GB LPDDR5X.
- Memory bandwidth: 273 GB/s.
- Power envelope: 40–130 W.

**Source:** NVIDIA Jetson AGX Thor T5000 Datasheet, Page 1.

---

## 5. Questions for the Sales Rep Before the Call

| Topic | Question to Confirm |
|---|---|
| **Audience technical depth** | How deep should we go on the pipeline/`Sources_Audit` internals vs. staying focused on buyer/engineer Q&A outcomes? |
| **Products to spotlight** | Are there specific modules (e.g., Thor T5000/T4000, Orin NX) or partner systems the Director wants emphasized or avoided? |
| **Pricing / stock data** | Is there an ERP, distributor feed, or partner API that could supply unit pricing, MOQ, stock, and lead times in a pilot? |
| **Website integration** | Where should this live first — embedded widget on the Marketplace catalog, internal Sales/Apps Eng copilot, or distributor portal? |
| **Success criteria** | What metric defines a successful pilot (e.g., ticket deflection %, quote prep time saved, zero hallucinated specs on benchmark queries)? |

---

## 6. Assumptions Made

- **Datasheets are the source of truth:** All specs come strictly from the 20 PDFs in `./datasheets`.
- **Blank = not stated:** Missing values are never inferred across products or copied from NVIDIA modules into partner systems.
- **No pricing / commercial data:** Only technical datasheets are ingested; no unit/volume prices, MOQ, or lead times exist in the catalog (aside from one prose MSRP mention on the Orin Nano Super Dev Kit).
- **English only:** All PDFs, headers, regex rules, and demo responses are in English.
- **Static catalog snapshot, not live inventory:** Demo runs on extracted catalog data rather than live stock, allocation, or distributor availability.

---

## 7. Dry-Run Checklist (Tuesday) & Key Risks

### Tuesday Dry-Run Checklist
- [ ] Replace the placeholder GitHub link to `catalog.xlsx` (verify access permissions for prospect team if sharing).
- [ ] Run `python validate.py` and confirm `VALIDATION PASSED` (20 products, 86 columns, 593 audit rows, 30 unmapped rows).
- [ ] Open `catalog.xlsx` in Excel — verify AutoFilter, frozen `C2` panes, amber-highlighted `tops_per_watt`, and `Sources_Audit` lookup for Query 1 & Query 4.
- [ ] Rehearse all 5 queries inside the 14-minute demo window (~2.5 min each), highlighting citations and Query 5's honest `"Not stated"`.
- [ ] Confirm screen-share zoom/font size so dense comparison tables are legible for remote attendees.
- [ ] Prepare fallback screenshots/tab of the 5 query answers in case live demo latency or network issues occur.
- [ ] Agree with Sales on who answers commercial/pricing/roadmap questions during Q&A.

### Risks & Talking-Point Mitigations

| Risk Area | Specific Example in Catalog | Mitigation on the Call |
|---|---|---|
| **Unlike-metric comparisons** | `Neousys NRU-120S` lists `22 TOPS` (`INT8 dense`) vs. `AGX Xavier 32GB`'s `32 TOPS`; `IGX T5000` / `Thor Dev Kit Mini` report only **FP4 TFLOPS** (2,070); **Super mode** vs. base; **ambient** device temp vs. module **TTP** / **Tj**; `IGX Orin 700` `tops_per_watt` mixes `1,705 TOPS` with `125 W without dGPU`. | Emphasize that `Catalog` separates these into distinct columns and always qualify comparisons aloud; never equate FP4 TFLOPS with INT8 TOPS or TTP with ambient °C. |
| **EOL products in catalog** | `Jetson TX2`, `Neousys NRU-120S`, and `Seeed reComputer Industrial J2012` are marked `EOL` in their datasheets (while many NVIDIA modules leave `lifecycle_status` blank). | Filter or flag `EOL` immediately when recommending new designs (as done in Query 4); confirm current lifecycle status directly with NVIDIA/partners when blank. |
| **Prose-only facts** | Part numbers (`IGX T5000` vs. `Jetson T5000`), `ECC`, `10-year lifecycle (until 2033)`, `125 W without dGPU`, `ConnectX-7`, `BMC`, `Wi-Fi 6E`, `PCIe Gen5`, and a few standalone terms dropped by generic prose rules (`safety MCU`, `MIG-capable`, `dual NVDEC/NVENC`, `extended temp`). | Show `extraction_zone = "prose_summary"` in `Sources_Audit` as a strength, and note transparently that real multi-vendor rollouts pair deterministic rules with a human review queue for prose nuances. |
| **Source ambiguities & gaps** | `Seeed J2012` prose says `(PoE opt)` while the table lists `PoE: Yes, PoE Port Count: 1`; `Aetina AIB-MN33-S1` references `Jetson Orin NX 8GB` (no matching NVIDIA PDF in set); `AI Blox MX1010-1` omits RAM, TOPS, wattage, and lifecycle. | Point directly to `data_quality_flags` and `Unmapped_Attributes` — framing conflict detection as proof the system protects engineers instead of silently guessing. |
