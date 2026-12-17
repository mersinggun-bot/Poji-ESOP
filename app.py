import streamlit as st
import zipfile
import io
import os
import re
import glob
import json
import time
import html
import textwrap
import pandas as pd
import xml.etree.ElementTree as ET
from xml.dom import minidom
from PIL import Image, ImageDraw, ImageFont
from google import genai
from google.genai import types

st.set_page_config(page_title="XVL to AWM E-SOP Generator", layout="wide")

if "reset_counter" not in st.session_state:
    st.session_state["reset_counter"] = 0

rc = st.session_state["reset_counter"]

title_col, reset_col = st.columns([5, 1])
with title_col:
    st.title("XVL to AWM E-SOP Package Generator")
    st.caption("Generate a complete Lattice3D AWM E-SOP .zip package (Main Assembly or Packing / Backbone) from XVL files, GitHub Reference Library, Reference ZIPs, or Excel/CSV time-studies.")
with reset_col:
    st.write("")
    if st.button("Reset All", type="secondary", use_container_width=True):
        for k in list(st.session_state.keys()):
            if k != "reset_counter":
                del st.session_state[k]
        st.session_state["reset_counter"] = rc + 1
        st.rerun()

AWM_COLUMNS = [
    "Seq No",
    "Step ID (dspno)",
    "Process / Action",
    "Step Time (s)",
    "Part No",
    "Part Name",
    "Part Qty",
    "Jig Code (item 3)",
    "Tool / Jig Name (item 4)",
    "Secondary Tool (item 6)",
    "Torque / Spec (item 7)",
    "CTQ / Note (item 8)",
    "Image Files"
]

PACKING_KEYWORDS = ["pack", "packing", "backbone", "carton", "box", "polybag", "cushion", "accessory", "accessories", "label", "serial", "wrapping"]

def is_packing_source(name, sections=None):
    low = name.lower()
    if any(k in low for k in PACKING_KEYWORDS):
        return True
    if sections:
        sec_text = " ".join(sections).lower()
        pack_hits = sum(1 for k in PACKING_KEYWORDS if k in sec_text)
        if pack_hits >= 2:
            return True
    return False

def derive_model_code_from_filename(filename, esop_type="Main Assembly E-SOP"):
    if not filename:
        return ""
    stem = os.path.splitext(filename)[0]
    parts = [p for p in re.split(r"[_\-\s]+", stem) if p]
    if not parts:
        return stem
    prefix = parts[0].upper()
    suffix = "PACKING" if "Packing" in esop_type else "ASSY"
    return f"{prefix}-{suffix}"

def estimate_default_step_time(action_text, part_qty=""):
    act = action_text.lower()
    qty = 1
    try:
        q_digits = re.findall(r"\d+", str(part_qty))
        if q_digits:
            qty = max(1, int(q_digits[0]))
    except Exception:
        qty = 1

    if "screw" in act or "fasten" in act:
        return f"{round(4.03 * qty, 2):.2f}"
    if "double side tape" in act or "paste" in act or "tape" in act or "seal" in act:
        return f"{round(5.18 * max(1, qty // 2), 2):.2f}"
    if "carton" in act or "box" in act or "cushion" in act or "polybag" in act or "pack" in act:
        return f"{round(6.50 * max(1, qty // 2), 2):.2f}"
    if "label" in act or "scan" in act or "barcode" in act:
        return "4.20"
    if "router cut" in act or "break" in act:
        return "8.06"
    if "press" in act:
        return "11.53"
    if "jig" in act and ("turn" in act or "upside" in act):
        return "6.92"
    if "dry surf" in act or "apply" in act:
        return "3.46"
    if "attach" in act or "take a part" in act or "put" in act:
        return f"{round(3.17 * max(1, qty // 2), 2):.2f}"
    return "5.00"

def enforce_step_times(df):
    for idx, row in df.iterrows():
        dspno = str(row["Step ID (dspno)"]).strip()
        action = str(row["Process / Action"]).strip()
        is_section = (dspno == "" or dspno.lower() == "none" or action.startswith("*****"))
        if is_section:
            df.at[idx, "Step Time (s)"] = ""
        else:
            t_val = str(row["Step Time (s)"]).strip()
            if not t_val or t_val.lower() in ["none", "nan", "-", "0", "0.0", "0.00"]:
                df.at[idx, "Step Time (s)"] = estimate_default_step_time(action, row.get("Part Qty", ""))
    return df

def normalize_image_filenames(df):
    for idx, row in df.iterrows():
        dspno = str(row["Step ID (dspno)"]).strip()
        action = str(row["Process / Action"]).strip()
        is_section = (dspno == "" or dspno.lower() == "none" or action.startswith("*****"))
        img_raw = str(row["Image Files"]).strip()
        if is_section:
            if img_raw.lower() in ["", "none", "nan", "-"]:
                df.at[idx, "Image Files"] = "picture.jpg" if idx == 0 else ""
        else:
            clean_dsp = dspno if dspno else f"S{idx+1:04d}"
            df.at[idx, "Step ID (dspno)"] = clean_dsp
            if not img_raw or img_raw.lower() in ["none", "nan", "-"] or img_raw.lower().endswith(".png"):
                df.at[idx, "Image Files"] = f"{clean_dsp}.jpg"
    return df

def safe_parse_json_array(raw_text):
    text = (raw_text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)

    start_idx = text.find("[")
    end_idx = text.rfind("]")
    if start_idx != -1 and end_idx != -1 and end_idx > start_idx:
        text = text[start_idx:end_idx + 1]

    text = re.sub(r",\s*([\]}])", r"\1", text)

    try:
        data = json.loads(text)
        if isinstance(data, dict):
            for v in data.values():
                if isinstance(v, list):
                    return v
        return data
    except Exception:
        objs = []
        for match in re.finditer(r"\{[^{}]*\}", text, re.DOTALL):
            chunk = re.sub(r",\s*\}", "}", match.group(0))
            try:
                objs.append(json.loads(chunk))
            except Exception:
                continue
        if objs:
            return objs
        raise

def create_blank_excel_template():
    sample_rows = [
        {
            "Seq No": 1,
            "Step ID (dspno)": "",
            "Process / Action": "***** PCB BREAKING *****",
            "Step Time (s)": "",
            "Part No": "",
            "Part Name": "",
            "Part Qty": "",
            "Jig Code (item 3)": "",
            "Tool / Jig Name (item 4)": "",
            "Secondary Tool (item 6)": "",
            "Torque / Spec (item 7)": "",
            "CTQ / Note (item 8)": "",
            "Image Files": "picture.jpg"
        },
        {
            "Seq No": 2,
            "Step ID (dspno)": "S0001",
            "Process / Action": "Router Cut MAIN Ass'y",
            "Step Time (s)": "12.50",
            "Part No": "DWX5372- DP -/PJ",
            "Part Name": "MAIN ASSY",
            "Part Qty": "1",
            "Jig Code (item 3)": "",
            "Tool / Jig Name (item 4)": "",
            "Secondary Tool (item 6)": "",
            "Torque / Spec (item 7)": "",
            "CTQ / Note (item 8)": "Check PCB edge for burrs",
            "Image Files": "S0001.jpg"
        }
    ]
    df_tmpl = pd.DataFrame(sample_rows)[AWM_COLUMNS]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_tmpl.to_excel(writer, index=False, sheet_name="AWM_ESOP_Data")
    return buf.getvalue()

def parse_single_awm_xml_bytes(xml_bytes, source_label):
    root = ET.fromstring(xml_bytes)
    sections = []
    timed_samples = []
    untimed_samples = []
    jig_dict = {}

    for step in root.findall(".//step"):
        si = step.find("stepinfo")
        if si is None:
            continue
        dspno = (si.findtext("dspno") or "").strip()
        name = (si.findtext("name") or "").strip()
        steptime = (si.findtext("steptime") or "").strip()
        items = [(it.text or "").strip() for it in si.findall("item")]
        while len(items) < 10:
            items.append("")

        part_no, part_name, part_qty = "", "", ""
        up = step.find(".//usepart")
        if up is not None:
            elems = [(el.text or "").strip() for el in up.findall("element")]
            if len(elems) >= 1:
                part_no = elems[0]
            if len(elems) >= 2:
                part_name = elems[1]
            if len(elems) >= 3:
                part_qty = elems[2]

        if items[2] and items[3]:
            jig_dict[items[2]] = items[3]

        if not dspno or name.startswith("*****"):
            if name and name not in sections:
                sections.append(name)
        else:
            entry = {
                "source": source_label,
                "dspno": dspno,
                "action": name,
                "steptime": steptime,
                "part_no": part_no,
                "part_name": part_name,
                "part_qty": part_qty,
                "jig_code": items[2],
                "tool": items[3],
                "sec_tool": items[5],
                "torque": items[6],
                "ctq": items[7]
            }
            if steptime:
                timed_samples.append(entry)
            else:
                untimed_samples.append(entry)

    category = "packing" if is_packing_source(source_label, sections) else "assy"
    return {
        "source": source_label,
        "category": category,
        "total_steps": len(root.findall(".//step")),
        "sections": sections,
        "timed_samples": timed_samples,
        "untimed_samples": untimed_samples,
        "jigs": jig_dict
    }

def load_all_reference_knowledge(uploaded_zips, esop_type="Main Assembly E-SOP"):
    desired_cat = "packing" if "Packing" in esop_type else "assy"
    all_parsed = []

    lib_paths = sorted(glob.glob(os.path.join("reference_library", "*.xml")))
    for path in lib_paths:
        try:
            with open(path, "rb") as f:
                all_parsed.append(parse_single_awm_xml_bytes(f.read(), f"Library/{os.path.basename(path)}"))
        except Exception:
            continue

    if uploaded_zips:
        for zf in uploaded_zips:
            try:
                zf.seek(0)
                with zipfile.ZipFile(zf, "r") as zin:
                    target_xml = None
                    for name in zin.namelist():
                        if name.lower().endswith("awm_data.xml"):
                            target_xml = name
                            break
                    if target_xml:
                        all_parsed.append(parse_single_awm_xml_bytes(zin.read(target_xml), f"Uploaded/{zf.name}"))
            except Exception:
                continue

    if not all_parsed:
        return None

    matched = [p for p in all_parsed if p["category"] == desired_cat]
    active_list = matched if matched else all_parsed
    fallback_used = (len(matched) == 0)

    sources = []
    all_sections = []
    all_timed = []
    all_untimed = []
    all_jigs = {}
    total_steps_count = 0

    for parsed in active_list:
        sources.append(parsed["source"])
        total_steps_count += parsed["total_steps"]
        for s in parsed["sections"]:
            if s not in all_sections:
                all_sections.append(s)
        all_timed.extend(parsed["timed_samples"])
        all_untimed.extend(parsed["untimed_samples"])
        all_jigs.update(parsed["jigs"])

    sampled_steps = []
    if all_timed:
        step_stride = max(1, len(all_timed) // 45)
        sampled_steps.extend(all_timed[::step_stride][:45])
    if len(sampled_steps) < 45 and all_untimed:
        needed = 45 - len(sampled_steps)
        sampled_steps.extend(all_untimed[:needed])

    return {
        "sources": sources,
        "all_count": len(all_parsed),
        "desired_cat": desired_cat,
        "fallback_used": fallback_used,
        "total_steps": total_steps_count,
        "sections": all_sections[:40],
        "jigs": dict(list(all_jigs.items())[:30]),
        "sample_steps": sampled_steps
    }

def find_permanent_player_template_zip():
    candidates = sorted(glob.glob(os.path.join("player_template", "*.zip")))
    if candidates:
        return candidates[0]
    if os.path.exists("player_template.zip"):
        return "player_template.zip"
    return None

def detect_zip_root_prefix(namelist):
    for name in namelist:
        norm = name.replace("\\", "/")
        if norm.endswith("AWM_TOP.html"):
            idx = norm.find("AWM_TOP.html")
            return norm[:idx]
        if "/template/" in norm:
            idx = norm.find("template/")
            return norm[:idx]
    return ""

with st.sidebar:
    st.header("Configuration")
    secret_key = ""
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        secret_key = ""
    api_key = st.text_input("Gemini API Key", value=secret_key, type="password")
    gemini_model = st.selectbox(
        "Gemini Model",
        ["gemini-3.5-flash-lite", "gemini-2.5-flash-lite", "gemini-3-flash-preview"],
        index=0,
        key=f"gemini_model_{rc}"
    )
    target_step_depth = st.selectbox(
        "E-SOP Step Granularity",
        [
            "Full Factory Detail (45 - 80+ micro-steps across all sub-assemblies)",
            "Standard Line Detail (25 - 45 steps)",
            "Compact Overview (12 - 20 steps)"
        ],
        index=0,
        key=f"target_step_depth_{rc}"
    )
    language_mode = st.selectbox(
        "Instruction Language",
        ["English", "Bilingual (English + Bahasa Melayu)", "Bilingual (English + Japanese)"],
        index=0,
        key=f"language_mode_{rc}"
    )
    learn_ref_style = st.checkbox(
        "Learn phrasing, sections, times & jigs from Reference Library + ZIPs",
        value=True,
        key=f"learn_ref_style_{rc}"
    )
    auto_generate_cards = st.checkbox(
        "Auto-generate 2D Step Cards (S0001.jpg, etc.) when no photos are uploaded",
        value=True,
        key=f"auto_generate_cards_{rc}"
    )
    st.divider()
    st.subheader("Permanent Library Status")
    perm_player = find_permanent_player_template_zip()
    if perm_player:
        st.success(f"Lattice3D Player Shell Active: `{perm_player}`")
    else:
        st.caption("No permanent `player_template.zip` in GitHub yet.")

    saved_xmls = sorted(glob.glob(os.path.join("reference_library", "*.xml")))
    if saved_xmls:
        st.success(f"{len(saved_xmls)} permanent XML file(s) in `reference_library/`:")
        for p in saved_xmls:
            fname = os.path.basename(p)
            tag = "[Packing]" if is_packing_source(fname) else "[Assy]"
            st.caption(f"• {tag} {fname}")
    else:
        st.caption("No files in `reference_library/` yet.")

    st.divider()
    st.subheader("Spreadsheet Template")
    st.download_button(
        label="Download Blank Excel Template (.xlsx)",
        data=create_blank_excel_template(),
        file_name="AWM_ESOP_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    st.divider()
    if st.button("Reset All Fields & Data", use_container_width=True, key=f"sidebar_reset_{rc}"):
        for k in list(st.session_state.keys()):
            if k != "reset_counter":
                del st.session_state[k]
        st.session_state["reset_counter"] = rc + 1
        st.rerun()

st.subheader("1. Select E-SOP Type & Upload XVL / Reference Packages")
esop_type = st.radio(
    "Target E-SOP Package Type",
    ["Main Assembly E-SOP", "Packing / Backbone E-SOP"],
    horizontal=True,
    key=f"esop_type_{rc}"
)

col1, col2 = st.columns(2)
with col1:
    xvl_file = st.file_uploader(
        "Upload Lattice3D XVL File (.xv2, .xv3, .xvl)",
        type=["xv2", "xv3", "xvl"],
        key=f"xvl_file_{rc}"
    )
with col2:
    ref_zip_files = st.file_uploader(
        "Upload Reference AWM E-SOP ZIP(s) (Optional if player_template.zip is saved in GitHub)",
        type=["zip"],
        accept_multiple_files=True,
        key=f"ref_zip_files_{rc}"
    )

auto_detected_model = ""
if xvl_file is not None:
    auto_detected_model = derive_model_code_from_filename(xvl_file.name, esop_type)
    state_sig = f"{xvl_file.name}|{esop_type}"
    if st.session_state.get(f"last_xvl_sig_{rc}") != state_sig:
        st.session_state[f"last_xvl_sig_{rc}"] = state_sig
        st.session_state[f"model_code_{rc}"] = auto_detected_model
        if "Packing" in esop_type:
            st.session_state[f"doc_title_{rc}"] = "Packing & Backbone Work Manual"
        else:
            st.session_state[f"doc_title_{rc}"] = "Main Assembly Work Manual"
elif st.session_state.get(f"last_esop_type_{rc}") != esop_type:
    st.session_state[f"last_esop_type_{rc}"] = esop_type
    if "Packing" in esop_type:
        st.session_state[f"doc_title_{rc}"] = "Packing & Backbone Work Manual"
    else:
        st.session_state[f"doc_title_{rc}"] = "Main Assembly Work Manual"

ref_knowledge = load_all_reference_knowledge(ref_zip_files, esop_type)
if ref_knowledge and learn_ref_style:
    mode_label = "Packing / Backbone" if ref_knowledge["desired_cat"] == "packing" else "Main Assembly"
    st.info(
        f"**{mode_label}** Knowledge Base Active: Learning from **{len(ref_knowledge['sources'])} source(s)** "
        f"({', '.join(ref_knowledge['sources'])}) — **{ref_knowledge['total_steps']} total steps**, "
        f"**{len(ref_knowledge['sections'])} section patterns**, and **{len(ref_knowledge['jigs'])} jig codes**."
    )

st.subheader("2. Document Header & Metadata")
h1, h2, h3, h4 = st.columns(4)
with h1:
    model_code = st.text_input(
        "Model / Assembly Code (Auto-fills from XVL)",
        placeholder="Auto-detected on XVL upload...",
        key=f"model_code_{rc}"
    )
with h2:
    doc_title = st.text_input("E-SOP Title", value="Main Assembly Work Manual", key=f"doc_title_{rc}")
with h3:
    author_name = st.text_input("Prepared By", value="Manufacturing Eng.", key=f"author_name_{rc}")
with h4:
    rev_code = st.text_input("Revision", value="Rev 01", key=f"rev_code_{rc}")

default_fallback_code = "MODEL-PACKING" if "Packing" in esop_type else "MODEL-ASSY"
effective_model_code = model_code.strip() if model_code.strip() else (auto_detected_model if auto_detected_model else default_fallback_code)

st.subheader("3. Process Input (Excel/CSV Upload OR Text Notes)")
tab_excel, tab_text = st.tabs(["Upload Excel / CSV Time-Study Sheet", "Type / Paste Process Notes"])

with tab_excel:
    uploaded_sheet = st.file_uploader(
        "Upload Assembly / Packing BOM & Time-Study (.xlsx, .xls, .csv)",
        type=["xlsx", "xls", "csv"],
        key=f"uploaded_sheet_{rc}"
    )
    sheet_import_mode = st.radio(
        "Spreadsheet Import Mode",
        [
            "Direct Load (Matches AWM_ESOP_Template.xlsx columns - No API key needed)",
            "AI Smart Mapping (Auto-convert any custom engineering Excel/CSV via Gemini)"
        ],
        index=0,
        key=f"sheet_import_mode_{rc}"
    )

with tab_text:
    raw_notes = st.text_area(
        "Process Notes, Jigs, Torque Specs & Sequence (Optional if XVL, Reference Library/ZIP, or Excel is provided):",
        height=160,
        placeholder="Example (Assembly): ***** PCB BREAKING ***** | S0001: Router Cut MAIN Ass'y\nExample (Packing): ***** ACCESSORY & CARTON PACKING ***** | S0001: Put unit into Polybag & Cushion",
        key=f"raw_notes_{rc}"
    )

uploaded_images = st.file_uploader(
    "Upload Step Photos (Optional - e.g., S0001.jpg, S0008.jpg - overrides auto-generated cards)",
    type=["jpg", "jpeg", "png"],
    accept_multiple_files=True,
    key=f"uploaded_images_{rc}"
)

def extract_xvl_metadata(uploaded_xvl):
    if not uploaded_xvl:
        return {"filename": "", "extracted_tokens": []}
    uploaded_xvl.seek(0)
    raw_bytes = uploaded_xvl.read()
    ascii_tokens = re.findall(rb"[A-Za-z0-9_\-\.]{4,35}", raw_bytes)
    unique_tokens = []
    seen = set()
    for tok in ascii_tokens:
        s = tok.decode("ascii", errors="ignore")
        if s not in seen and not s.isdigit():
            seen.add(s)
            unique_tokens.append(s)
        if len(unique_tokens) >= 120:
            break
    return {
        "filename": uploaded_xvl.name,
        "size_kb": round(len(raw_bytes) / 1024, 1),
        "extracted_tokens": unique_tokens
    }

def normalize_dataframe(df, fill_missing_times=True):
    for col in AWM_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[AWM_COLUMNS].copy()
    for col in AWM_COLUMNS:
        df[col] = df[col].fillna("").astype(str)
    if fill_missing_times:
        df = enforce_step_times(df)
    df = normalize_image_filenames(df)
    return df

def render_step_card_jpeg(model_name, step_row, xvl_filename=""):
    width, height = 800, 600
    img = Image.new("RGB", (width, height), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()

    dspno = str(step_row.get("Step ID (dspno)", "")).strip()
    action = str(step_row.get("Process / Action", "")).strip()
    steptime = str(step_row.get("Step Time (s)", "")).strip()
    part_no = str(step_row.get("Part No", "")).strip()
    part_name = str(step_row.get("Part Name", "")).strip()
    part_qty = str(step_row.get("Part Qty", "")).strip()
    jig_code = str(step_row.get("Jig Code (item 3)", "")).strip()
    tool_name = str(step_row.get("Tool / Jig Name (item 4)", "")).strip()
    sec_tool = str(step_row.get("Secondary Tool (item 6)", "")).strip()
    torque = str(step_row.get("Torque / Spec (item 7)", "")).strip()
    ctq = str(step_row.get("CTQ / Note (item 8)", "")).strip()

    draw.rectangle([0, 0, width, 64], fill=(30, 58, 95))
    draw.text((20, 14), f"MODEL: {model_name}", fill=(255, 255, 255), font=font)
    step_label = f"STEP: {dspno}" if dspno else "SECTION OVERVIEW"
    draw.text((20, 36), step_label, fill=(147, 197, 253), font=font)
    if steptime:
        draw.rectangle([620, 14, 780, 50], fill=(15, 23, 42), outline=(96, 165, 250))
        draw.text((635, 26), f"STD TIME: {steptime} s", fill=(255, 255, 255), font=font)

    draw.rectangle([20, 80, 780, 165], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    draw.text((35, 92), "WORK INSTRUCTION:", fill=(71, 85, 105), font=font)
    wrapped_action = textwrap.fill(action if action else "Standard Operation", width=85)
    draw.text((35, 114), wrapped_action, fill=(15, 23, 42), font=font)

    draw.rectangle([20, 180, 380, 515], fill=(241, 245, 249), outline=(148, 163, 184), width=2)
    draw.text((35, 192), "2D OPERATION SCHEMATIC VIEW", fill=(51, 65, 85), font=font)

    draw.rectangle([90, 370, 310, 425], fill=(203, 213, 225), outline=(71, 85, 105), width=2)
    jig_display = jig_code if jig_code else (tool_name[:22] if tool_name else "WORK JIG / CARTON")
    draw.text((110, 392), jig_display, fill=(30, 41, 59), font=font)

    draw.rectangle([115, 285, 285, 340], fill=(219, 234, 254), outline=(37, 99, 235), width=2)
    part_display = part_name[:22] if part_name else (dspno if dspno else "UNIT / SUB-ASSY")
    draw.text((130, 307), part_display, fill=(30, 58, 138), font=font)

    draw.line([(200, 230), (200, 280)], fill=(220, 38, 38), width=3)
    draw.polygon([(200, 282), (193, 270), (207, 270)], fill=(220, 38, 38))
    draw.text((155, 215), "PLACE / INSTALL", fill=(220, 38, 38), font=font)

    if xvl_filename:
        draw.text((35, 488), f"3D CAD Ref: {xvl_filename[:38]}", fill=(100, 116, 139), font=font)

    draw.rectangle([395, 180, 780, 515], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    draw.text((415, 192), "PARAMETERS, PARTS & TOOLING", fill=(30, 58, 95), font=font)

    specs = [
        ("Part Number:", part_no if part_no else "-"),
        ("Part Name:", f"{part_name} (Qty: {part_qty})" if part_name else "-"),
        ("Jig Code:", jig_code if jig_code else "-"),
        ("Primary Tool:", tool_name if tool_name else "-"),
        ("Secondary Tool:", sec_tool if sec_tool else "-"),
        ("Torque / Spec:", torque if torque else "-")
    ]
    y_pos = 225
    for label, val in specs:
        draw.text((415, y_pos), label, fill=(100, 116, 139), font=font)
        draw.text((525, y_pos), str(val)[:36], fill=(15, 23, 42), font=font)
        draw.line([(415, y_pos + 24), (760, y_pos + 24)], fill=(241, 245, 249), width=1)
        y_pos += 44

    draw.rectangle([20, 530, 780, 585], fill=(254, 242, 242), outline=(220, 38, 38), width=2)
    ctq_text = ctq if ctq else "Verify orientation, seating, and zero defects before passing."
    draw.text((35, 542), "CTQ / QUALITY & SAFETY ALERT:", fill=(185, 28, 28), font=font)
    draw.text((35, 560), ctq_text[:95], fill=(127, 29, 29), font=font)

    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=88)
    return buf.getvalue()

def build_exact_awm_data_xml(model_name, title, df_steps):
    root = ET.Element("workmanual")
    procedures = ET.SubElement(root, "procedures", version="2.2", procmode="1")

    prop = ET.SubElement(procedures, "property")
    name_el = ET.SubElement(prop, "name")
    name_el.text = f"{model_name} - {title}" if title else ""
    smd_el = ET.SubElement(prop, "smdunit")
    smd_el.text = "sec"

    max_seq = len(df_steps)
    try:
        seq_nums = [int(float(x)) for x in df_steps["Seq No"] if str(x).strip().replace(".", "").isdigit()]
        if seq_nums:
            max_seq = max(seq_nums)
    except Exception:
        pass

    process = ET.SubElement(procedures, "process", maxseq=str(max_seq))

    for idx, row in df_steps.iterrows():
        seq_val = str(row["Seq No"]).strip()
        step_no = str(int(float(seq_val))) if seq_val.replace(".", "").isdigit() else str(idx + 1)

        step_el = ET.SubElement(process, "step", no=step_no, type="1")
        stepinfo = ET.SubElement(step_el, "stepinfo")

        dspno_val = str(row["Step ID (dspno)"]).strip()
        action_val = str(row["Process / Action"]).strip()
        is_section = (dspno_val == "" or dspno_val.lower() == "none" or action_val.startswith("*****"))

        dspno_el = ET.SubElement(stepinfo, "dspno")
        if not is_section:
            dspno_el.text = dspno_val

        name_step_el = ET.SubElement(stepinfo, "name")
        name_step_el.text = action_val

        steptime_el = ET.SubElement(stepinfo, "steptime")
        time_val = str(row["Step Time (s)"]).strip()
        if time_val and time_val.lower() not in ["none", "nan", "0", "0.0", ""]:
            steptime_el.text = time_val

        item_slots = [
            "",
            "",
            str(row["Jig Code (item 3)"]).strip(),
            str(row["Tool / Jig Name (item 4)"]).strip(),
            "",
            str(row["Secondary Tool (item 6)"]).strip(),
            str(row["Torque / Spec (item 7)"]).strip(),
            str(row["CTQ / Note (item 8)"]).strip(),
            "",
            ""
        ]
        for slot_val in item_slots:
            item_el = ET.SubElement(stepinfo, "item")
            if slot_val and slot_val.lower() not in ["none", "nan", "-"]:
                item_el.text = slot_val

        play_el = ET.SubElement(step_el, "play")
        img_raw = str(row["Image Files"]).strip()
        img_list = [x.strip() for x in img_raw.split(",") if x.strip() and x.strip().lower() not in ["none", "nan", "-"]]
        if img_list:
            for x_idx, img_name in enumerate(img_list, start=1):
                pn = ET.SubElement(play_el, "playname", xtype="1", xno=str(x_idx))
                pn.text = img_name
        else:
            ET.SubElement(play_el, "playname", xtype="0", xno="1")

        useparts_el = ET.SubElement(step_el, "useparts")
        p_no = str(row["Part No"]).strip()
        p_name = str(row["Part Name"]).strip()
        p_qty = str(row["Part Qty"]).strip()

        has_part = any(v and v.lower() not in ["none", "nan", "-"] for v in [p_no, p_name])
        if has_part:
            vol_attr = p_qty if p_qty.lower() not in ["none", "nan", "-"] else ""
            up_el = ET.SubElement(useparts_el, "usepart", partid="", partvol=vol_attr)
            for elem_val in [p_no, p_name, p_qty]:
                el = ET.SubElement(up_el, "element", itemname="")
                if elem_val and elem_val.lower() not in ["none", "nan", "-"]:
                    el.text = elem_val

        ET.SubElement(step_el, "detail")
        ET.SubElement(step_el, "image")
        ET.SubElement(step_el, "startsound")

    rough_xml = ET.tostring(root, encoding="utf-8")
    parsed = minidom.parseString(rough_xml)
    pretty_xml = parsed.toprettyxml(indent="  ", encoding="utf-8").decode("utf-8")
    lines = [line for line in pretty_xml.splitlines() if line.strip() != ""]
    return ("\n".join(lines) + "\n").encode("utf-8")

def build_exact_awm_partslist_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<workmanual>\n'
        '  <procedures version="2.2">\n'
        '    <partslist />\n'
        '  </procedures>\n'
        '</workmanual>\n'
    ).encode("utf-8")

def build_standalone_viewer_html(model_name, title, author, rev, xvl_name, df_steps):
    records = df_steps.to_dict(orient="records")
    steps_json = json.dumps(records, ensure_ascii=False)
    safe_model = html.escape(model_name)
    safe_title = html.escape(title)
    safe_author = html.escape(author)
    safe_rev = html.escape(rev)
    safe_xvl = html.escape(xvl_name if xvl_name else "None")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>{safe_model} - {safe_title} (AWM E-SOP)</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; background: #f4f6f9; color: #1e293b; display: flex; flex-direction: column; height: 100vh; }}
  .topbar {{ background: #1e3a5f; color: #fff; padding: 12px 20px; display: flex; justify-content: space-between; align-items: center; border-bottom: 3px solid #0f172a; }}
  .topbar h1 {{ margin: 0; font-size: 18px; }}
  .topbar .meta {{ font-size: 12px; opacity: 0.9; }}
  .container {{ display: flex; flex: 1; overflow: hidden; }}
  .sidebar {{ width: 320px; background: #ffffff; border-right: 1px solid #cbd5e1; overflow-y: auto; }}
  .step-item {{ padding: 10px 14px; border-bottom: 1px solid #e2e8f0; cursor: pointer; font-size: 13px; }}
  .step-item:hover {{ background: #eff6ff; }}
  .step-item.active {{ background: #dbeafe; border-left: 4px solid #1d4ed8; font-weight: bold; }}
  .section-item {{ background: #334155; color: #fff; font-weight: bold; padding: 8px 14px; font-size: 12px; letter-spacing: 0.5px; }}
  .main {{ flex: 1; padding: 20px; overflow-y: auto; display: flex; flex-direction: column; gap: 16px; }}
  .card {{ background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 16px; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }}
  .step-header {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #e2e8f0; padding-bottom: 10px; margin-bottom: 12px; }}
  .badge {{ background: #1e3a5f; color: #fff; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 13px; }}
  .time-badge {{ background: #e0f2fe; color: #0369a1; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 13px; }}
  .spec-table {{ width: 100%; border-collapse: collapse; margin-top: 10px; }}
  .spec-table th, .spec-table td {{ border: 1px solid #cbd5e1; padding: 8px 10px; font-size: 13px; text-align: left; }}
  .spec-table th {{ background: #f1f5f9; width: 180px; }}
  .ctq-box {{ background: #fef2f2; border: 1px solid #fecaca; color: #991b1b; padding: 10px; border-radius: 4px; font-weight: bold; margin-top: 10px; font-size: 13px; }}
  .img-box {{ display: flex; gap: 12px; flex-wrap: wrap; margin-top: 10px; }}
  .img-box img {{ max-height: 360px; max-width: 100%; border: 1px solid #94a3b8; border-radius: 4px; }}
  .nav-btns {{ display: flex; gap: 10px; }}
  button {{ background: #1e3a5f; color: #fff; border: none; padding: 8px 16px; border-radius: 4px; cursor: pointer; font-weight: bold; }}
  button:hover {{ background: #2c5282; }}
</style>
</head>
<body>
  <div class="topbar">
    <div>
      <h1>{safe_model} - {safe_title}</h1>
      <div class="meta">Revision: {safe_rev} | Prepared By: {safe_author} | XVL Model: {safe_xvl}</div>
    </div>
    <div class="nav-btns">
      <button onclick="prevStep()">Previous Step</button>
      <button onclick="nextStep()">Next Step</button>
    </div>
  </div>
  <div class="container">
    <div class="sidebar" id="stepList"></div>
    <div class="main">
      <div class="card" id="detailCard"></div>
    </div>
  </div>
<script>
  const steps = {steps_json};
  let currentIndex = 0;

  function isSection(row) {{
    const dsp = (row["Step ID (dspno)"] || "").trim();
    const act = (row["Process / Action"] || "").trim();
    return dsp === "" || act.startsWith("*****");
  }}

  function renderSidebar() {{
    const list = document.getElementById("stepList");
    list.innerHTML = "";
    steps.forEach((row, idx) => {{
      const div = document.createElement("div");
      if (isSection(row)) {{
        div.className = "section-item";
        div.textContent = row["Process / Action"];
      }} else {{
        div.className = "step-item" + (idx === currentIndex ? " active" : "");
        div.textContent = `${{row["Step ID (dspno)"]}} - ${{row["Process / Action"]}}`;
        div.onclick = () => selectStep(idx);
      }}
      list.appendChild(div);
    }});
  }}

  function selectStep(idx) {{
    currentIndex = idx;
    renderSidebar();
    const row = steps[idx];
    const card = document.getElementById("detailCard");
    if (!row) return;

    const imgs = (row["Image Files"] || "").split(",").map(s => s.trim()).filter(Boolean);
    let imgHtml = "";
    if (imgs.length > 0) {{
      imgHtml = '<div class="img-box">' + imgs.map(name =>
        `<div><img src="template/data/awm_image/${{name}}" alt="${{name}}"><div style="font-size:11px;color:#64748b;margin-top:4px;">${{name}}</div></div>`
      ).join("") + '</div>';
    }}

    const ctq = (row["CTQ / Note (item 8)"] || "").trim();
    const ctqHtml = ctq ? `<div class="ctq-box">CTQ / Quality Alert: ${{ctq}}</div>` : "";

    card.innerHTML = `
      <div class="step-header">
        <div><span class="badge">${{row["Step ID (dspno)"] || "SECTION"}}</span> &nbsp; <strong style="font-size:17px;">${{row["Process / Action"]}}</strong></div>
        <div class="time-badge">Std Time: ${{row["Step Time (s)"] || "-"}} sec</div>
      </div>
      ${{imgHtml}}
      ${{ctqHtml}}
      <table class="spec-table">
        <tr><th>Part Number</th><td>${{row["Part No"] || "-"}}</td></tr>
        <tr><th>Part Name & Qty</th><td>${{row["Part Name"] || "-"}} (Qty: ${{row["Part Qty"] || "-"}})</td></tr>
        <tr><th>Jig Code</th><td>${{row["Jig Code (item 3)"] || "-"}}</td></tr>
        <tr><th>Primary Tool / Jig</th><td>${{row["Tool / Jig Name (item 4)"] || "-"}}</td></tr>
        <tr><th>Secondary Tool</th><td>${{row["Secondary Tool (item 6)"] || "-"}}</td></tr>
        <tr><th>Torque / Parameter Spec</th><td>${{row["Torque / Spec (item 7)"] || "-"}}</td></tr>
      </table>
    `;
  }}

  function nextStep() {{
    for (let i = currentIndex + 1; i < steps.length; i++) {{
      if (!isSection(steps[i])) {{ selectStep(i); return; }}
    }}
  }}

  function prevStep() {{
    for (let i = currentIndex - 1; i >= 0; i--) {{
      if (!isSection(steps[i])) {{ selectStep(i); return; }}
    }}
  }}

  const firstReal = steps.findIndex(r => !isSection(r));
  selectStep(firstReal >= 0 ? firstReal : 0);
</script>
</body>
</html>""".encode("utf-8")

def build_awm_row_schema():
    return types.Schema(
        type=types.Type.ARRAY,
        items=types.Schema(
            type=types.Type.OBJECT,
            properties={col: types.Schema(type=types.Type.STRING) for col in AWM_COLUMNS},
            required=AWM_COLUMNS
        )
    )

def call_gemini_with_fallback(client, primary_model, prompt_text, temp=0.2):
    discovered = []
    try:
        for mdl in client.models.list():
            m_name = getattr(mdl, "name", "").replace("models/", "")
            methods = getattr(mdl, "supported_generation_methods", []) or []
            if m_name and ("generateContent" in methods or not methods):
                if "gemini" in m_name and "embedding" not in m_name and "vision" not in m_name:
                    discovered.append(m_name)
    except Exception:
        pass

    preferred = [primary_model, "gemini-3.5-flash-lite", "gemini-2.5-flash-lite", "gemini-2.0-flash", "gemini-1.5-flash"]
    fallback_models = []
    for m in preferred + discovered:
        if m and m not in fallback_models:
            fallback_models.append(m)

    last_err = None
    row_schema = build_awm_row_schema()

    for m in fallback_models:
        for attempt in range(3):
            try:
                resp = client.models.generate_content(
                    model=m,
                    contents=[prompt_text],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=row_schema,
                        temperature=temp if attempt == 0 else 0.0
                    )
                )
                return safe_parse_json_array(resp.text)
            except Exception as err:
                last_err = err
                err_str = str(err)
                if "404" in err_str or "NOT_FOUND" in err_str:
                    break
                if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                    if attempt < 2:
                        time.sleep(2 * (attempt + 1))
                        continue
                break
    raise last_err

btn_gen_col, btn_reset_col = st.columns([3, 1])
with btn_gen_col:
    generate_clicked = st.button(f"Generate {esop_type} Package", type="primary", use_container_width=True)
with btn_reset_col:
    if st.button("Reset All", use_container_width=True, key=f"bottom_reset_{rc}"):
        for k in list(st.session_state.keys()):
            if k != "reset_counter":
                del st.session_state[k]
        st.session_state["reset_counter"] = rc + 1
        st.rerun()

if generate_clicked:
    try:
        if uploaded_sheet is not None:
            if uploaded_sheet.name.lower().endswith(".csv"):
                df_raw = pd.read_csv(uploaded_sheet)
            else:
                df_raw = pd.read_excel(uploaded_sheet)

            if sheet_import_mode.startswith("Direct Load"):
                st.session_state["awm_df"] = normalize_dataframe(df_raw, fill_missing_times=True)
                st.success(f"Loaded {len(df_raw)} rows directly from {uploaded_sheet.name}.")
            else:
                if not api_key:
                    st.error("Please enter your Gemini API Key in the sidebar for AI Smart Mapping.")
                else:
                    with st.spinner("AI is mapping your spreadsheet columns into Lattice3D AWM format..."):
                        client = genai.Client(api_key=api_key)
                        csv_preview = df_raw.to_csv(index=False)
                        style_hint = ""
                        if ref_knowledge and learn_ref_style:
                            style_hint = f"\nFollow the exact section style and terminology from our factory library:\n{json.dumps(ref_knowledge['sample_steps'][:12], ensure_ascii=False)}\n"

                        map_prompt = f"""
                        You are a Manufacturing Engineer converting an assembly/packing spreadsheet into Lattice3D AWM E-SOP format ({esop_type}).
                        Map the spreadsheet rows below into a JSON array using these exact keys:
                        {json.dumps(AWM_COLUMNS)}
                        {style_hint}
                        Rules:
                        - Preserve section divider rows as "***** SECTION NAME *****" with empty "Step ID (dspno)" and empty "Step Time (s)".
                        - EVERY non-section step row MUST have a numeric standard time in seconds (2 decimal places, e.g., "3.46", "12.50", "24.19") in "Step Time (s)".
                        - Image Files MUST use exact .jpg format matching Step ID (e.g., "S0001.jpg", "S0002.jpg").
                        - Assign sequential "Seq No" starting from 1.
                        - Output Language: {language_mode}.

                        Spreadsheet CSV Data:
                        {csv_preview}
                        """
                        parsed_rows = call_gemini_with_fallback(client, gemini_model, map_prompt, temp=0.1)
                        mapped_df = normalize_dataframe(pd.DataFrame(parsed_rows), fill_missing_times=True)
                        st.session_state["awm_df"] = mapped_df
                        st.success("Spreadsheet mapped into Lattice3D AWM format.")
        else:
            if not api_key:
                st.error("Please enter your Gemini API Key in the sidebar (or upload a spreadsheet using Direct Load).")
            elif not xvl_file and not raw_notes.strip():
                st.warning("Please upload an XVL file, upload a spreadsheet, or enter process notes.")
            else:
                with st.spinner(f"Analyzing XVL structure & Factory Reference Knowledge to generate {esop_type}..."):
                    xvl_info = extract_xvl_metadata(xvl_file)
                    client = genai.Client(api_key=api_key)

                    ref_style_block = ""
                    if ref_knowledge and learn_ref_style:
                        ref_style_block = f"""
                        FACTORY REFERENCE KNOWLEDGE BASE (Learned from {len(ref_knowledge['sources'])} E-SOPs: {', '.join(ref_knowledge['sources'])}):
                        Match the exact shop-floor micro-step granularity, action phrasing, section header formatting ("***** SECTION NAME *****"), standard time precision (2 decimal places), jig code style (MK-xxxx / MP-xxxx), and torque/packaging format shown in these factory reference examples:
                        Known Section Patterns: {json.dumps(ref_knowledge['sections'], ensure_ascii=False)}
                        Known Jig Codes & Names: {json.dumps(ref_knowledge['jigs'], ensure_ascii=False)}
                        Sample Steps across Reference Models: {json.dumps(ref_knowledge['sample_steps'][:35], ensure_ascii=False)}
                        """

                    if "Full Factory Detail" in target_step_depth:
                        depth_instruction = (
                            "- GRANULARITY: Generate a full, exhaustive factory-level breakdown of 45 to 75 micro-steps across 6 to 10 logical sub-assembly sections "
                            "(break every sub-assembly down into individual operator motions: Take a part & put on Jig, Apply Dry Surf/Grease, Paste Double Side Tape, Attach Sub-part, Fasten SCREW with torque, Bend FFC, Move Ass'y to Press Jig & Press, Visual Check, etc.). Do NOT summarize into 10-15 high-level steps!"
                        )
                    elif "Standard Line Detail" in target_step_depth:
                        depth_instruction = "- GRANULARITY: Generate 25 to 45 detailed operator steps grouped under 4 to 7 section headers."
                    else:
                        depth_instruction = "- GRANULARITY: Generate 12 to 20 operator steps grouped under 3 to 4 section headers."

                    if "Packing" in esop_type:
                        scope_rule = (
                            "- SCOPE: Generate ONLY the Packing / Backbone E-SOP steps (polybag wrapping, foam/cushion placement, "
                            "accessory kit insertion, manual/cable packing, master carton boxing, serial/barcode labeling, carton taping/sealing, and final weighing/palletizing). "
                            "Do NOT include internal PCB soldering or internal sub-assembly screwing."
                        )
                    else:
                        scope_rule = (
                            "- SCOPE: Generate ONLY the Main Assembly E-SOP steps (PCB breaking/router cut, sub-assembly preparation, "
                            "jig placement, screw fastening with torque specs, FFC/harness connection, and functional/visual inspection). "
                            "Do NOT include final shipping carton packing."
                        )

                    prompt = f"""
                    You are a Manufacturing & Industrial Engineer creating a Lattice3D AWM E-SOP ({esop_type}) for {effective_model_code}.
                    Generate a comprehensive, realistic step-by-step sequence matching Lattice3D workmanual XML fields.

                    Target E-SOP Type: {esop_type}
                    Model Code: {effective_model_code}
                    E-SOP Title: {doc_title}
                    Language: {language_mode}
                    XVL File Info: {json.dumps(xvl_info, ensure_ascii=False)}
                    {ref_style_block}
                    Additional Process Notes:
                    {raw_notes}

                    Return ONLY a valid JSON array of objects with these exact keys:
                    {json.dumps(AWM_COLUMNS)}

                    Rules:
                    {scope_rule}
                    {depth_instruction}
                    - Adapt the parts, packaging materials, or sub-assemblies to fit {effective_model_code} and the XVL tokens while following the learned factory writing style.
                    - Do NOT use unescaped double quotes inside text strings (write Ass'y or inch instead of ").
                    - Include section header rows with empty "Step ID (dspno)", empty "Step Time (s)", and "***** SECTION NAME *****" in "Process / Action".
                    - Number real operator steps sequentially in "Step ID (dspno)" as S0001, S0002, S0003, etc.
                    - Image Files column MUST strictly use exact .jpg filenames matching Step ID: "S0001.jpg", "S0002.jpg", etc. (never .png and never prefixed with model name).
                    - CRITICAL: Every single operator step (S0001, S0002, etc.) MUST include a realistic standard time in seconds with 2 decimal places (e.g., "3.46", "8.06", "12.50", "24.19") in "Step Time (s)".
                    - Put Jig codes in "Jig Code (item 3)".
                    - Put Tool/Jig names in "Tool / Jig Name (item 4)".
                    - Put Secondary tools in "Secondary Tool (item 6)".
                    - Put Torque/Spec details in "Torque / Spec (item 7)".
                    - Put CTQ/Quality warnings in "CTQ / Note (item 8)".
                    """

                    parsed_rows = call_gemini_with_fallback(client, gemini_model, prompt, temp=0.2)
                    gen_df = normalize_dataframe(pd.DataFrame(parsed_rows), fill_missing_times=True)
                    st.session_state["awm_df"] = gen_df
                    st.success(f"Generated {len(gen_df)} rows ({esop_type}) for {effective_model_code}!")
    except Exception as e:
        st.error(f"Error generating E-SOP: {e}")

if "awm_df" in st.session_state:
    st.subheader("4. Review & Edit E-SOP Steps Before Building ZIP")
    edited_df = st.data_editor(
        st.session_state["awm_df"],
        num_rows="dynamic",
        use_container_width=True,
        key=f"awm_editor_{rc}"
    )

    uploaded_img_names = {img.name for img in uploaded_images} if uploaded_images else set()
    generated_card_files = {}
    xvl_fname = xvl_file.name if xvl_file else ""

    for idx, row in edited_df.iterrows():
        dspno = str(row["Step ID (dspno)"]).strip()
        action = str(row["Process / Action"]).strip()
        is_section = (dspno == "" or dspno.lower() == "none" or action.startswith("*****"))
        existing_imgs = [x.strip() for x in str(row["Image Files"]).split(",") if x.strip() and x.strip().lower() not in ["none", "nan", "-"]]

        if not existing_imgs and auto_generate_cards:
            auto_filename = "picture.jpg" if is_section else f"{dspno}.jpg"
            edited_df.at[idx, "Image Files"] = auto_filename
            existing_imgs = [auto_filename]

        if auto_generate_cards:
            for fname in existing_imgs:
                if fname not in uploaded_img_names and fname not in generated_card_files:
                    generated_card_files[fname] = render_step_card_jpeg(effective_model_code, row.to_dict(), xvl_fname)

    if auto_generate_cards and "picture.jpg" not in uploaded_img_names and "picture.jpg" not in generated_card_files and len(edited_df) > 0:
        first_row = edited_df.iloc[0].to_dict()
        generated_card_files["picture.jpg"] = render_step_card_jpeg(effective_model_code, first_row, xvl_fname)

    awm_data_bytes = build_exact_awm_data_xml(effective_model_code, doc_title, edited_df)
    awm_parts_bytes = build_exact_awm_partslist_xml()

    zip_buffer = io.BytesIO()
    player_source_bytes = None
    if ref_zip_files and len(ref_zip_files) > 0:
        ref_zip_files[0].seek(0)
        player_source_bytes = ref_zip_files[0].read()
    else:
        perm_path = find_permanent_player_template_zip()
        if perm_path:
            with open(perm_path, "rb") as pf:
                player_source_bytes = pf.read()

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zout:
        if player_source_bytes is not None:
            with zipfile.ZipFile(io.BytesIO(player_source_bytes), "r") as zin:
                root_prefix = detect_zip_root_prefix(zin.namelist())
                for item in zin.infolist():
                    raw_name = item.filename.replace("\\", "/")
                    if root_prefix and raw_name.startswith(root_prefix):
                        clean_name = raw_name[len(root_prefix):]
                    else:
                        clean_name = raw_name

                    if not clean_name or clean_name.endswith("/"):
                        continue
                    if clean_name in ["template/data/awm_data.xml", "template/data/awm_partslist.xml"]:
                        continue
                    if clean_name.startswith("template/data/awm_image/"):
                        continue
                    if clean_name.lower().endswith((".xv2", ".xv3", ".xvl")) and xvl_file is not None:
                        continue
                    zout.writestr(clean_name, zin.read(item.filename))
        else:
            viewer_bytes = build_standalone_viewer_html(
                effective_model_code, doc_title, author_name, rev_code, xvl_fname, edited_df
            )
            zout.writestr("AWM_TOP.html", viewer_bytes)
            zout.writestr("template/AWM_STEP.html", viewer_bytes)

        zout.writestr("template/data/awm_data.xml", awm_data_bytes)
        zout.writestr("template/data/awm_partslist.xml", awm_parts_bytes)

        if xvl_file is not None:
            xvl_file.seek(0)
            zout.writestr(f"template/data/{xvl_file.name}", xvl_file.read())

        for gen_name, gen_bytes in generated_card_files.items():
            zout.writestr(f"template/data/awm_image/{gen_name}", gen_bytes)

        if uploaded_images:
            for img in uploaded_images:
                img.seek(0)
                zout.writestr(f"template/data/awm_image/{img.name}", img.read())

    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        st.download_button(
            label=f"Download Complete AWM E-SOP ({effective_model_code}_esop.zip)",
            data=zip_buffer.getvalue(),
            file_name=f"{effective_model_code}_esop.zip",
            mime="application/zip",
            type="primary"
        )
    with col_d2:
        st.download_button(
            label="Download awm_data.xml Only",
            data=awm_data_bytes,
            file_name="awm_data.xml",
            mime="application/xml"
        )
    with col_d3:
        with st.expander("Preview Generated awm_data.xml"):
            st.code(awm_data_bytes.decode("utf-8"), language="xml")
