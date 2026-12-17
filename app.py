import streamlit as st
import zipfile
import io
import os
import re
import json
import html
import textwrap
import pandas as pd
import xml.etree.ElementTree as ET
from xml.dom import minidom
from PIL import Image, ImageDraw, ImageFont
from google import genai
from google.genai import types

st.set_page_config(page_title="XVL to AWM E-SOP Generator v5", layout="wide")

st.title("XVL to AWM E-SOP Package Generator (v5)")
st.caption("Convert XVL models, Excel/CSV Time-Study sheets, or rough notes into a complete Lattice3D AWM E-SOP ZIP package with auto-rendered step cards.")

with st.sidebar:
    st.header("Configuration")
    api_key = st.text_input("Gemini API Key", type="password", help="Required for AI step generation & smart Excel mapping")
    
    lang_mode = st.selectbox(
        "E-SOP Instruction Language",
        ["English", "Bilingual (English + Bahasa Melayu)", "Bilingual (English + Japanese)"],
        index=0
    )
    
    detail_level = st.radio(
        "Detail Level",
        ["Shop-Floor Operator", "Senior Manufacturing Engineer"],
        index=0
    )
    
    auto_gen_placeholders = st.checkbox(
        "Auto-generate 2D Step Cards (S0001.jpg, etc.) when photos are missing",
        value=True,
        help="Renders clean shop-floor visual instruction cards into template/data/awm_image/ for any step without an uploaded photo."
    )
    
    st.divider()
    st.subheader("Blank Excel Template")
    st.caption("Download this standard template to fill in your BOM & Time-Study offline.")

def build_blank_excel_template():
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
            "CTQ / Note (item 8)": "Check smooth PCB edge, no crack",
            "Image Files": ""
        },
        {
            "Seq No": 3,
            "Step ID (dspno)": "S0008",
            "Process / Action": "Take a part & put on Jig & Apply Dry Surf",
            "Step Time (s)": "3.46",
            "Part No": "DNK7375-",
            "Part Name": "RING",
            "Part Qty": "2",
            "Jig Code (item 3)": "MK-2163",
            "Tool / Jig Name (item 4)": "BRAKE ASS'Y SCREW SUPPORT JIG",
            "Secondary Tool (item 6)": "",
            "Torque / Spec (item 7)": "",
            "CTQ / Note (item 8)": "Apply thin even Dry Surf layer",
            "Image Files": "S0008.jpg, S0008 B.jpg"
        },
        {
            "Seq No": 4,
            "Step ID (dspno)": "S0014",
            "Process / Action": "Fasten SCREW",
            "Step Time (s)": "24.19",
            "Part No": "DBA1461-",
            "Part Name": "SCREW",
            "Part Qty": "6",
            "Jig Code (item 3)": "",
            "Tool / Jig Name (item 4)": "+ M2 Screw Driver Bit",
            "Secondary Tool (item 6)": "",
            "Torque / Spec (item 7)": "0.17 (0.14 ~ 0.20)",
            "CTQ / Note (item 8)": "No tilted screw or stripped head",
            "Image Files": "S0014.jpg"
        }
    ]
    df_tmpl = pd.DataFrame(sample_rows)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_tmpl.to_excel(writer, index=False, sheet_name="ESOP_Input")
    return buf.getvalue()

with st.sidebar:
    st.download_button(
        label="Download Excel Template (.xlsx)",
        data=build_blank_excel_template(),
        file_name="AWM_ESOP_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

st.subheader("1. Upload XVL Model & Base AWM Template ZIP")
col1, col2 = st.columns(2)

with col1:
    xvl_file = st.file_uploader(
        "Upload Lattice3D XVL Model (.xv2, .xv3, .xvl)",
        type=["xv2", "xv3", "xvl"],
        help="Binary or ASCII XVL assembly file"
    )

with col2:
    template_zip = st.file_uploader(
        "Upload Reference AWM E-SOP ZIP (Optional - e.g., ep163_esop.zip)",
        type=["zip"],
        help="If uploaded, preserves original Lattice XVL Player JS/CSS/license. If skipped, a standalone HTML viewer is bundled automatically."
    )

st.subheader("2. Model & Document Header")
c1, c2, c3, c4 = st.columns(4)
with c1:
    model_code = st.text_input("Model / Product Code", value="EP145-ASSY")
with c2:
    doc_title = st.text_input("E-SOP Title", value="Main Assembly Work Manual")
with c3:
    author_name = st.text_input("Prepared By", value="Manufacturing Engineering")
with c4:
    rev_date = st.text_input("Revision / Date", value="Rev 01")

st.subheader("3. Input Process Data (Choose Spreadsheet OR Text Notes)")
tab_excel, tab_notes = st.tabs(["Upload Excel / CSV Time-Study Sheet", "Type / Paste Process Notes"])

with tab_excel:
    spreadsheet_file = st.file_uploader(
        "Upload BOM & Time-Study Spreadsheet (.xlsx, .xls, .csv)",
        type=["xlsx", "xls", "csv"],
        help="Supports both our standard template and custom engineering Excel/CSV sheets."
    )
    excel_import_mode = st.radio(
        "Spreadsheet Import Mode",
        [
            "Direct Load (Fast - No API key needed if using our template headers)",
            "AI Smart Mapping (Uses Gemini to convert any custom Excel/CSV layout into AWM steps)"
        ],
        index=0
    )

with tab_notes:
    process_notes = st.text_area(
        "Assembly Sequence / Station Notes (or paste rough BOM, jigs & torque specs):",
        height=150,
        placeholder="Example:
Section: ***** PCB BREAKING *****
S0001: Router Cut MAIN Ass'y | Part: DWX5372- DP -/PJ (MAIN ASSY, Qty: 1)
Section: ***** JOG ASS'Y - BRAKE ASS'Y PREPARATION *****
S0008: Take a part & put on Jig & Apply Dry Surf | Jig: MK-2163 (BRAKE ASS'Y SCREW SUPPORT JIG) | Part: DNK7375- (RING, Qty: 2) | Time: 3.46s"
    )

uploaded_photos = st.file_uploader(
    "Upload Step Photos (Optional - named S0008.jpg, S0008 B.jpg, picture.jpg, etc.)",
    type=["jpg", "jpeg", "png"],
    accept_multiple_files=True
)

def parse_xvl_metadata(file_bytes, filename):
    header_match = re.match(rb"XVL:version=(\d+)\s+xsize=(\d+)\s+format=(\d+)", file_bytes[:100])
    version = header_match.group(1).decode() if header_match else "9"
    xsize = header_match.group(2).decode() if header_match else str(len(file_bytes))
    fmt = header_match.group(3).decode() if header_match else "1"
    
    ascii_strings = re.findall(rb"[A-Za-z0-9_\-\.]{4,40}", file_bytes)
    unique_tokens = []
    seen = set()
    for s in ascii_strings:
        decoded = s.decode("ascii", errors="ignore")
        if decoded not in seen and not decoded.startswith("XVL:"):
            seen.add(decoded)
            unique_tokens.append(decoded)
            if len(unique_tokens) >= 60:
                break
                
    return {
        "filename": filename,
        "version": version,
        "xsize": xsize,
        "format": fmt,
        "extracted_tokens": unique_tokens
    }

EXPECTED_COLUMNS = [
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

def normalize_dataframe(df):
    for col in EXPECTED_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[EXPECTED_COLUMNS].fillna("")
    return df

def load_fonts():
    font_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "arialbd.ttf",
        "arial.ttf"
    ]
    bold_font = None
    reg_font = None
    for p in font_paths:
        if os.path.exists(p):
            if "Bold" in p or "bd" in p:
                bold_font = p
            else:
                reg_font = p
    try:
        f_title = ImageFont.truetype(bold_font, 28) if bold_font else ImageFont.load_default()
        f_sub = ImageFont.truetype(bold_font, 20) if bold_font else ImageFont.load_default()
        f_body = ImageFont.truetype(reg_font, 18) if reg_font else ImageFont.load_default()
        f_small = ImageFont.truetype(reg_font, 15) if reg_font else ImageFont.load_default()
    except Exception:
        f_title = f_sub = f_body = f_small = ImageFont.load_default()
    return f_title, f_sub, f_body, f_small

def render_step_card_jpeg(model_code, row_dict, xvl_filename=""):
    """
    Renders an 800x600 shop-floor 2D visual snapshot / schematic card in JPEG format
    for steps without an uploaded photo.
    """
    W, H = 800, 600
    img = Image.new("RGB", (W, H), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)
    f_title, f_sub, f_body, f_small = load_fonts()
    
    dspno = str(row_dict.get("Step ID (dspno)", "")).strip()
    action = str(row_dict.get("Process / Action", "")).strip()
    st_time = str(row_dict.get("Step Time (s)", "")).strip()
    part_no = str(row_dict.get("Part No", "")).strip()
    part_name = str(row_dict.get("Part Name", "")).strip()
    part_qty = str(row_dict.get("Part Qty", "")).strip()
    jig_code = str(row_dict.get("Jig Code (item 3)", "")).strip()
    tool_name = str(row_dict.get("Tool / Jig Name (item 4)", "")).strip()
    sec_tool = str(row_dict.get("Secondary Tool (item 6)", "")).strip()
    torque = str(row_dict.get("Torque / Spec (item 7)", "")).strip()
    ctq = str(row_dict.get("CTQ / Note (item 8)", "")).strip()
    
    is_cover = (dspno == "" or action.startswith("*****"))
    
    # Header Banner
    banner_color = (30, 58, 95) if not is_cover else (51, 65, 85)
    draw.rectangle([0, 0, W, 74], fill=banner_color)
    header_label = f"{model_code}  |  {dspno}" if not is_cover else f"{model_code}  |  ASSEMBLY OVERVIEW"
    draw.text((24, 22), header_label, fill=(255, 255, 255), font=f_title)
    
    if st_time and not is_cover:
        time_badge = f"STD TIME: {st_time}s"
        draw.rectangle([W - 220, 18, W - 20, 56], fill=(37, 99, 235))
        draw.text((W - 205, 27), time_badge, fill=(255, 255, 255), font=f_small)
        
    # Main Instruction Box
    draw.rectangle([24, 92, W - 24, 210], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    wrapped_action = textwrap.fill(action, width=48)
    draw.text((40, 110), wrapped_action, fill=(15, 23, 42), font=f_sub)
    
    # Left Panel: 2D Schematic Assembly Block Diagram
    draw.rectangle([24, 228, 390, 515], fill=(241, 245, 249), outline=(148, 163, 184), width=2)
    draw.text((40, 240), "2D SCHEMATIC / PART CALLOUT", fill=(71, 85, 105), font=f_small)
    
    # Draw stylized isometric/2D assembly schematic box
    cx, cy = 207, 365
    # Base fixture / jig rectangle
    draw.rectangle([cx - 110, cy + 25, cx + 110, cy + 65], fill=(203, 213, 225), outline=(71, 85, 105), width=2)
    jig_label = jig_code if jig_code else "WORK STATION / JIG"
    draw.text((cx - 95, cy + 36), jig_label[:26], fill=(30, 41, 59), font=f_small)
    
    # Component block above jig
    draw.rectangle([cx - 85, cy - 45, cx + 85, cy + 5], fill=(219, 234, 254), outline=(37, 99, 235), width=2)
    comp_label = part_name if part_name else (dspno if dspno else "SUB-ASSEMBLY")
    draw.text((cx - 75, cy - 28), comp_label[:22], fill=(30, 58, 138), font=f_small)
    
    # Assembly direction arrow
    draw.line([(cx, cy - 75), (cx, cy - 50)], fill=(220, 38, 38), width=4)
    draw.polygon([(cx - 8, cy - 55), (cx + 8, cy - 55), (cx, cy - 45)], fill=(220, 38, 38))
    
    if xvl_filename:
        draw.text((40, 485), f"3D Ref: {xvl_filename[:34]}", fill=(100, 116, 139), font=f_small)
        
    # Right Panel: BOM, Tooling & Torque Specs
    draw.rectangle([406, 228, W - 24, 515], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    y_cursor = 242
    specs = [
        ("PART NO:", part_no or "-"),
        ("PART NAME:", f"{part_name} (Qty: {part_qty})" if part_name and part_qty else (part_name or "-")),
        ("JIG CODE:", jig_code or "-"),
        ("TOOL / BIT:", tool_name or "-"),
        ("2ND TOOL:", sec_tool or "-"),
        ("TORQUE / SPEC:", torque or "-")
    ]
    for label, val in specs:
        draw.text((422, y_cursor), label, fill=(100, 116, 139), font=f_small)
        val_color = (15, 118, 110) if "TORQUE" in label and val != "-" else (15, 23, 42)
        wrapped_val = textwrap.shorten(str(val), width=30, placeholder="...")
        draw.text((422, y_cursor + 18), wrapped_val, fill=val_color, font=f_small)
        y_cursor += 44
        
    # Footer CTQ / Quality Bar
    if ctq and ctq.lower() not in ["none", "nan", "-"]:
        draw.rectangle([24, 530, W - 24, 578], fill=(254, 242, 242), outline=(220, 38, 38), width=2)
        ctq_text = textwrap.shorten(f"CTQ / QUALITY CHECK: {ctq}", width=76, placeholder="...")
        draw.text((38, 545), ctq_text, fill=(153, 27, 27), font=f_small)
    else:
        draw.rectangle([24, 530, W - 24, 578], fill=(241, 245, 249), outline=(203, 213, 225), width=1)
        draw.text((38, 545), "AUTO-GENERATED E-SOP VISUAL REFERENCE CARD", fill=(100, 116, 139), font=f_small)
        
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=90)
    return buf.getvalue()

def assign_and_generate_images(model_code, df_steps, uploaded_photos, auto_generate=True, xvl_filename=""):
    """
    Ensures every step has an image reference in Image Files if auto_generate is enabled,
    and returns a dict of {filename: jpeg_bytes} for all generated placeholder images.
    """
    df_out = df_steps.copy()
    uploaded_names = {p.name for p in uploaded_photos} if uploaded_photos else set()
    generated_images = {}
    
    # Always ensure cover picture.jpg exists if referenced or if no photos uploaded
    has_cover = "picture.jpg" in uploaded_names
    
    for idx, row in df_out.iterrows():
        dspno = str(row.get("Step ID (dspno)", "")).strip()
        action = str(row.get("Process / Action", "")).strip()
        raw_imgs = str(row.get("Image Files", "")).strip()
        img_list = [x.strip() for x in raw_imgs.split(",") if x.strip() and x.strip().lower() not in ["none", "nan", "-"]]
        
        is_header = (dspno == "" or dspno.lower() == "none" or action.startswith("*****"))
        
        if not img_list and auto_generate:
            if is_header:
                if idx == 0:
                    img_list = ["picture.jpg"]
                    df_out.at[idx, "Image Files"] = "picture.jpg"
            else:
                default_name = f"{dspno}.jpg"
                img_list = [default_name]
                df_out.at[idx, "Image Files"] = default_name
                
        if auto_generate:
            for img_name in img_list:
                if img_name not in uploaded_names and img_name not in generated_images:
                    generated_images[img_name] = render_step_card_jpeg(model_code, row.to_dict(), xvl_filename)
                    
    if auto_generate and not has_cover and "picture.jpg" not in generated_images and len(df_out) > 0:
        generated_images["picture.jpg"] = render_step_card_jpeg(model_code, df_out.iloc[0].to_dict(), xvl_filename)
        
    return df_out, generated_images

def build_lattice_awm_data_xml(model_code, doc_title, df_steps):
    root = ET.Element("workmanual")
    procedures = ET.SubElement(root, "procedures", version="2.2", procmode="1")
    
    prop = ET.SubElement(procedures, "property")
    name_el = ET.SubElement(prop, "name")
    name_el.text = f"{model_code} - {doc_title}" if model_code else ""
    smdunit = ET.SubElement(prop, "smdunit")
    smdunit.text = "sec"
    
    max_seq = len(df_steps)
    process = ET.SubElement(procedures, "process", maxseq=str(max_seq))
    
    for idx, row in df_steps.iterrows():
        raw_seq = str(row["Seq No"]).strip()
        try:
            seq_no = int(float(raw_seq)) if raw_seq else (idx + 1)
        except ValueError:
            seq_no = idx + 1
            
        step_el = ET.SubElement(process, "step", no=str(seq_no), type="1")
        stepinfo = ET.SubElement(step_el, "stepinfo")
        
        dspno_val = str(row["Step ID (dspno)"]).strip()
        action_val = str(row["Process / Action"]).strip()
        is_header = (dspno_val == "" or dspno_val.lower() == "none" or action_val.startswith("*****"))
        
        dspno_el = ET.SubElement(stepinfo, "dspno")
        if not is_header:
            dspno_el.text = dspno_val
            
        step_name_el = ET.SubElement(stepinfo, "name")
        step_name_el.text = action_val
        
        steptime_el = ET.SubElement(stepinfo, "steptime")
        st_val = str(row["Step Time (s)"]).strip()
        if st_val and st_val.lower() not in ["none", "nan", "0", "0.0", ""]:
            steptime_el.text = st_val
            
        items_text = [""] * 10
        items_text[2] = str(row.get("Jig Code (item 3)", "")).strip()
        items_text[3] = str(row.get("Tool / Jig Name (item 4)", "")).strip()
        items_text[5] = str(row.get("Secondary Tool (item 6)", "")).strip()
        items_text[6] = str(row.get("Torque / Spec (item 7)", "")).strip()
        items_text[7] = str(row.get("CTQ / Note (item 8)", "")).strip()
        
        for val in items_text:
            it_el = ET.SubElement(stepinfo, "item")
            if val and val.lower() not in ["none", "nan", "-"]:
                it_el.text = val
                
        play_el = ET.SubElement(step_el, "play")
        raw_imgs = str(row.get("Image Files", "")).strip()
        img_list = [x.strip() for x in raw_imgs.split(",") if x.strip() and x.strip().lower() not in ["none", "nan", "-"]]
        
        if img_list:
            for x_idx, img_name in enumerate(img_list, start=1):
                pn = ET.SubElement(play_el, "playname", xtype="1", xno=str(x_idx))
                pn.text = img_name
        else:
            ET.SubElement(play_el, "playname", xtype="0", xno="1")
            
        useparts_el = ET.SubElement(step_el, "useparts")
        part_no = str(row.get("Part No", "")).strip()
        part_name = str(row.get("Part Name", "")).strip()
        part_qty = str(row.get("Part Qty", "")).strip()
        
        if (part_no and part_no.lower() not in ["none", "nan", "-"]) or (part_name and part_name.lower() not in ["none", "nan", "-"]):
            vol_attr = part_qty if part_qty.lower() not in ["none", "nan", "-"] else ""
            up = ET.SubElement(useparts_el, "usepart", partid="", partvol=vol_attr)
            
            el1 = ET.SubElement(up, "element", itemname="")
            if part_no and part_no.lower() not in ["none", "nan", "-"]:
                el1.text = part_no
                
            el2 = ET.SubElement(up, "element", itemname="")
            if part_name and part_name.lower() not in ["none", "nan", "-"]:
                el2.text = part_name
                
            el3 = ET.SubElement(up, "element", itemname="")
            if vol_attr:
                el3.text = vol_attr
                
        ET.SubElement(step_el, "detail")
        ET.SubElement(step_el, "image")
        ET.SubElement(step_el, "startsound")
        
    rough_string = ET.tostring(root, encoding="utf-8")
    reparsed = minidom.parseString(rough_string)
    pretty_xml = reparsed.toprettyxml(indent="  ", encoding="utf-8")
    lines = [line for line in pretty_xml.decode("utf-8").splitlines() if line.strip()]
    return ("
".join(lines) + "
").encode("utf-8")

def build_lattice_partslist_xml():
    xml_str = '<?xml version="1.0" encoding="UTF-8"?>
<workmanual>
  <procedures version="2.2">
    <partslist />
  </procedures>
</workmanual>
'
    return xml_str.encode("utf-8")

def build_fallback_standalone_viewer(model_code, doc_title, author_name, rev_date, xvl_filename, df_steps):
    steps_records = []
    for idx, row in df_steps.iterrows():
        raw_imgs = str(row.get("Image Files", "")).strip()
        img_list = [x.strip() for x in raw_imgs.split(",") if x.strip() and x.strip().lower() not in ["none", "nan", "-"]]
        steps_records.append({
            "seq": str(row.get("Seq No", idx + 1)),
            "dspno": str(row.get("Step ID (dspno)", "")).strip(),
            "action": str(row.get("Process / Action", "")).strip(),
            "time": str(row.get("Step Time (s)", "")).strip(),
            "part_no": str(row.get("Part No", "")).strip(),
            "part_name": str(row.get("Part Name", "")).strip(),
            "part_qty": str(row.get("Part Qty", "")).strip(),
            "jig_code": str(row.get("Jig Code (item 3)", "")).strip(),
            "tool_name": str(row.get("Tool / Jig Name (item 4)", "")).strip(),
            "sec_tool": str(row.get("Secondary Tool (item 6)", "")).strip(),
            "torque": str(row.get("Torque / Spec (item 7)", "")).strip(),
            "ctq": str(row.get("CTQ / Note (item 8)", "")).strip(),
            "images": img_list
        })
        
    steps_json = json.dumps(steps_records)
    safe_model = html.escape(model_code)
    safe_title = html.escape(doc_title)
    safe_author = html.escape(author_name)
    safe_rev = html.escape(rev_date)
    safe_xvl = html.escape(xvl_filename) if xvl_filename else "None"
    
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>{safe_model} - {safe_title} (AWM E-SOP Viewer)</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: 'Segoe UI', Arial, sans-serif; background: #eef2f6; color: #1e293b; }}
  .topbar {{ background: #1e3a5f; color: #fff; padding: 12px 20px; display: flex; justify-content: space-between; align-items: center; }}
  .topbar h1 {{ margin: 0; font-size: 18px; }}
  .topbar .meta {{ font-size: 12px; opacity: 0.9; }}
  .layout {{ display: flex; height: calc(100vh - 54px); }}
  .sidebar {{ width: 340px; background: #fff; border-right: 1px solid #cbd5e1; overflow-y: auto; }}
  .step-item {{ padding: 10px 14px; border-bottom: 1px solid #e2e8f0; cursor: pointer; font-size: 13px; }}
  .step-item:hover {{ background: #f1f5f9; }}
  .step-item.active {{ background: #dbeafe; border-left: 4px solid #2563eb; font-weight: 600; }}
  .step-item.section {{ background: #334155; color: #fff; font-weight: bold; cursor: default; }}
  .badge {{ display: inline-block; background: #2563eb; color: #fff; padding: 2px 6px; border-radius: 3px; font-size: 11px; margin-right: 6px; }}
  .main {{ flex: 1; padding: 20px; overflow-y: auto; display: flex; flex-direction: column; gap: 16px; }}
  .nav-bar {{ display: flex; gap: 10px; align-items: center; background: #fff; padding: 10px 15px; border-radius: 6px; border: 1px solid #cbd5e1; }}
  button {{ padding: 8px 16px; border: none; border-radius: 4px; background: #2563eb; color: #fff; font-weight: 600; cursor: pointer; }}
  button:disabled {{ background: #94a3b8; cursor: not-allowed; }}
  .card {{ background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 16px; }}
  .grid-2 {{ display: grid; grid-template-columns: 1.1fr 1.1fr; gap: 16px; }}
  .img-box {{ text-align: center; min-height: 300px; display: flex; flex-direction: column; justify-content: center; align-items: center; background: #f8fafc; border: 1px dashed #94a3b8; border-radius: 6px; padding: 12px; }}
  .img-box img {{ max-width: 100%; max-height: 440px; border-radius: 4px; margin-bottom: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.1); }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 8px; text-align: left; }}
  th {{ background: #f1f5f9; width: 35%; }}
  .ctq-alert {{ background: #fef2f2; border-left: 4px solid #dc2626; padding: 10px; color: #991b1b; font-weight: 600; margin-top: 10px; }}
</style>
</head>
<body>
<div class="topbar">
  <div>
    <h1>{safe_model} — {safe_title}</h1>
    <div class="meta">Prepared By: {safe_author} | Revision: {safe_rev} | XVL Model: {safe_xvl}</div>
  </div>
  <div class="meta">Standalone AWM E-SOP Viewer</div>
</div>
<div class="layout">
  <div class="sidebar" id="stepList"></div>
  <div class="main">
    <div class="nav-bar">
      <button id="prevBtn" onclick="moveStep(-1)">&laquo; Previous Step</button>
      <button id="nextBtn" onclick="moveStep(1)">Next Step &raquo;</button>
      <span id="stepCounter" style="margin-left:auto; font-weight:bold; font-size:14px;"></span>
    </div>
    <div class="grid-2">
      <div class="card">
        <h2 id="stepTitle" style="margin-top:0; color:#1e3a5f;">Select a step</h2>
        <table>
          <tr><th>Step ID (dspno)</th><td id="tdDspno">-</td></tr>
          <tr><th>Standard Time</th><td id="tdTime">-</td></tr>
          <tr><th>Part Number</th><td id="tdPartNo">-</td></tr>
          <tr><th>Part Name &amp; Qty</th><td id="tdPartName">-</td></tr>
          <tr><th>Jig Code</th><td id="tdJig">-</td></tr>
          <tr><th>Tool / Jig Name</th><td id="tdTool">-</td></tr>
          <tr><th>Secondary Tool</th><td id="tdSecTool">-</td></tr>
          <tr><th>Torque / Parameter Spec</th><td id="tdTorque" style="font-weight:bold; color:#0f766e;">-</td></tr>
        </table>
        <div id="ctqBox" class="ctq-alert" style="display:none;"></div>
      </div>
      <div class="card">
        <h3 style="margin-top:0;">Visual Work Instruction</h3>
        <div class="img-box" id="imgContainer">No image assigned for this step.</div>
      </div>
    </div>
  </div>
</div>
<script>
  const steps = {steps_json};
  let currentIdx = 0;

  function renderSidebar() {{
    const list = document.getElementById('stepList');
    list.innerHTML = '';
    steps.forEach((s, idx) => {{
      const div = document.createElement('div');
      const isSec = !s.dspno || s.action.startsWith('*****');
      div.className = 'step-item' + (isSec ? ' section' : '') + (idx === currentIdx ? ' active' : '');
      div.innerHTML = isSec ? s.action : `<span class="badge">${{s.dspno}}</span> ${{s.action}}`;
      if (!isSec) {{
        div.onclick = () => selectStep(idx);
      }}
      list.appendChild(div);
    }});
  }}

  function selectStep(idx) {{
    currentIdx = idx;
    const s = steps[idx];
    document.getElementById('stepTitle').textContent = (s.dspno ? s.dspno + ': ' : '') + s.action;
    document.getElementById('tdDspno').textContent = s.dspno || '-';
    document.getElementById('tdTime').textContent = s.time ? s.time + ' sec' : '-';
    document.getElementById('tdPartNo').textContent = s.part_no || '-';
    document.getElementById('tdPartName').textContent = s.part_name ? (s.part_name + (s.part_qty ? ' (Qty: ' + s.part_qty + ')' : '')) : '-';
    document.getElementById('tdJig').textContent = s.jig_code || '-';
    document.getElementById('tdTool').textContent = s.tool_name || '-';
    document.getElementById('tdSecTool').textContent = s.sec_tool || '-';
    document.getElementById('tdTorque').textContent = s.torque || '-';
    
    const ctqBox = document.getElementById('ctqBox');
    if (s.ctq) {{
      ctqBox.style.display = 'block';
      ctqBox.textContent = 'CTQ / Quality Check: ' + s.ctq;
    }} else {{
      ctqBox.style.display = 'none';
    }}

    const imgContainer = document.getElementById('imgContainer');
    if (s.images && s.images.length > 0) {{
      imgContainer.innerHTML = s.images.map(img => 
        `<div><img src="template/data/awm_image/${{img}}" alt="${{img}}" onerror="this.style.display='none'"/><div style="font-size:12px; color:#475569;">${{img}}</div></div>`
      ).join('');
    }} else {{
      imgContainer.innerHTML = '<div style="color:#64748b;">No photo linked to this step.</div>';
    }}

    document.getElementById('stepCounter').textContent = `Row ${{idx + 1}} of ${{steps.length}}`;
    document.getElementById('prevBtn').disabled = idx <= 0;
    document.getElementById('nextBtn').disabled = idx >= steps.length - 1;
    renderSidebar();
  }}

  function moveStep(delta) {{
    let next = currentIdx + delta;
    while (next >= 0 && next < steps.length && (!steps[next].dspno || steps[next].action.startsWith('*****'))) {{
      next += delta;
    }}
    if (next >= 0 && next < steps.length) {{
      selectStep(next);
    }}
  }}

  const firstValid = steps.findIndex(s => s.dspno && !s.action.startsWith('*****'));
  selectStep(firstValid >= 0 ? firstValid : 0);
</script>
</body>
</html>"""

if st.button("Generate Lattice AWM E-SOP Package", type="primary"):
    if spreadsheet_file is not None:
        with st.spinner("Processing uploaded spreadsheet..."):
            try:
                if spreadsheet_file.name.lower().endswith(".csv"):
                    raw_df = pd.read_csv(spreadsheet_file)
                else:
                    raw_df = pd.read_excel(spreadsheet_file)
                
                if excel_import_mode.startswith("Direct Load"):
                    st.session_state["awm_df"] = normalize_dataframe(raw_df)
                    st.success(f"Loaded {len(st.session_state['awm_df'])} rows directly from {spreadsheet_file.name}!")
                else:
                    if not api_key:
                        st.error("Please enter your Gemini API Key in the sidebar for AI Smart Mapping.")
                    else:
                        client = genai.Client(api_key=api_key)
                        csv_preview = raw_df.to_csv(index=False)
                        prompt = f"""
                        Map the following manufacturing BOM / Time-Study spreadsheet into the exact Lattice3D AWM E-SOP JSON structure.
                        Preserve all section headers (e.g. "***** SECTION *****") with empty "Step ID (dspno)", and map step IDs, times, part numbers, quantities, jigs, tools, and torque specs accurately.
                        
                        Spreadsheet Data (CSV):
                        {csv_preview}
                        
                        Return ONLY a valid JSON array of objects with these exact keys:
                        {json.dumps(EXPECTED_COLUMNS)}
                        """
                        response = client.models.generate_content(
                            model="gemini-2.5-flash",
                            contents=[prompt],
                            config=types.GenerateContentConfig(
                                response_mime_type="application/json",
                                temperature=0.1
                            )
                        )
                        mapped_list = json.loads(response.text)
                        st.session_state["awm_df"] = normalize_dataframe(pd.DataFrame(mapped_list))
                        st.success(f"AI mapped {len(st.session_state['awm_df'])} rows from {spreadsheet_file.name}!")
            except Exception as e:
                st.error(f"Spreadsheet import failed: {e}")
    else:
        if not api_key:
            st.error("Please enter your Gemini API Key in the sidebar (or upload a spreadsheet using Direct Load).")
        elif not xvl_file and not process_notes.strip():
            st.warning("Please upload an XVL file, upload a spreadsheet, or enter assembly notes.")
        else:
            with st.spinner("Analyzing XVL & building Lattice3D <workmanual> XML..."):
                try:
                    xvl_meta = {}
                    if xvl_file:
                        xvl_file.seek(0)
                        xvl_meta = parse_xvl_metadata(xvl_file.read(), xvl_file.name)
                        st.info(f"Parsed XVL File: {xvl_meta['filename']} (Version {xvl_meta['version']}, Size: {xvl_meta['xsize']} bytes)")
                    
                    client = genai.Client(api_key=api_key)
                    photo_names = [p.name for p in uploaded_photos] if uploaded_photos else []
                    
                    prompt = f"""
                    You are a Senior Manufacturing Engineer generating a Lattice3D XVL Web Player E-SOP (awm_data.xml).
                    Generate a complete sequence of assembly steps and section headers matching standard electronics/DJ equipment manufacturing SOPs.
                    
                    Rules:
                    1. Include section header rows where "Step ID (dspno)" is "" (empty) and "Process / Action" is formatted like "***** SECTION NAME *****".
                    2. For actual operator steps, use sequential IDs like "S0001", "S0002", etc. in "Step ID (dspno)".
                    3. Map Jigs, Tools, and Torque values to their exact Lattice <item> columns:
                       - "Jig Code (item 3)": e.g. "MK-2163" or ""
                       - "Tool / Jig Name (item 4)": e.g. "BRAKE ASS'Y SCREW SUPPORT JIG" or "+ M2 Screw Driver Bit" or ""
                       - "Secondary Tool (item 6)": e.g. "Tape Dispencer" or ""
                       - "Torque / Spec (item 7)": e.g. "0.17 (0.14 ~ 0.20)" or ""
                       - "CTQ / Note (item 8)": Critical quality check or ""
                    4. If uploaded image filenames match steps, put them in "Image Files"; otherwise leave "Image Files" empty so the system auto-generates S0001.jpg, S0002.jpg, etc.
                    
                    Model Code: {model_code}
                    Title: {doc_title}
                    Language: {lang_mode}
                    Detail Level: {detail_level}
                    XVL Metadata: {json.dumps(xvl_meta)}
                    Uploaded Image Filenames: {photo_names}
                    User Notes:
                    {process_notes}
                    
                    Return ONLY a valid JSON array of objects with these exact keys:
                    {json.dumps(EXPECTED_COLUMNS)}
                    """
                    
                    contents = [prompt]
                    if uploaded_photos:
                        for p in uploaded_photos[:6]:
                            p.seek(0)
                            contents.append(Image.open(p))
                            
                    response = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=contents,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            temperature=0.2
                        )
                    )
                    
                    steps_list = json.loads(response.text)
                    st.session_state["awm_df"] = normalize_dataframe(pd.DataFrame(steps_list))
                    st.success("Generated Lattice3D <workmanual> E-SOP data! Edit any cell below before exporting the ZIP.")
                    
                except Exception as e:
                    st.error(f"Generation failed: {e}")

if "awm_df" in st.session_state:
    st.subheader("4. Review & Edit E-SOP Data (Lattice3D XML Schema)")
    edited_df = st.data_editor(
        st.session_state["awm_df"],
        num_rows="dynamic",
        use_container_width=True
    )
    
    xvl_name = xvl_file.name if xvl_file is not None else ""
    final_df, auto_images_dict = assign_and_generate_images(
        model_code, edited_df, uploaded_photos, auto_generate=auto_gen_placeholders, xvl_filename=xvl_name
    )
    
    if auto_images_dict:
        st.info(f"Auto-rendered {len(auto_images_dict)} 2D step instruction cards (e.g., {', '.join(list(auto_images_dict.keys())[:4])}) into template/data/awm_image/.")
        with st.expander("Preview Auto-Rendered Step Image Card"):
            first_key = next(iter(auto_images_dict))
            st.image(auto_images_dict[first_key], caption=f"Preview: template/data/awm_image/{first_key}", width=600)
            
    awm_xml_bytes = build_lattice_awm_data_xml(model_code, doc_title, final_df)
    parts_xml_bytes = build_lattice_partslist_xml()
    
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zout:
        if template_zip is not None:
            template_zip.seek(0)
            with zipfile.ZipFile(template_zip, "r") as zin:
                for item in zin.infolist():
                    if item.filename in ["template/data/awm_data.xml", "template/data/awm_partslist.xml"]:
                        continue
                    if item.filename.startswith("template/data/awm_image/"):
                        continue
                    zout.writestr(item, zin.read(item.filename))
        else:
            fallback_html = build_fallback_standalone_viewer(
                model_code, doc_title, author_name, rev_date, xvl_name, final_df
            )
            zout.writestr("AWM_TOP.html", fallback_html.encode("utf-8"))
            zout.writestr("template/AWM_STEP.html", fallback_html.encode("utf-8"))
            
        zout.writestr("template/data/awm_data.xml", awm_xml_bytes)
        zout.writestr("template/data/awm_partslist.xml", parts_xml_bytes)
        
        if xvl_file is not None:
            xvl_file.seek(0)
            zout.writestr(f"template/data/{xvl_file.name}", xvl_file.read())
            
        # Write auto-generated 2D step cards first
        for img_filename, img_bytes in auto_images_dict.items():
            zout.writestr(f"template/data/awm_image/{img_filename}", img_bytes)
            
        # Overwrite with any real user-uploaded photos
        if uploaded_photos:
            for photo in uploaded_photos:
                photo.seek(0)
                zout.writestr(f"template/data/awm_image/{photo.name}", photo.read())
                
    st.subheader("5. Download Complete AWM E-SOP ZIP & XML")
    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        st.download_button(
            label="Download Complete AWM E-SOP (.zip)",
            data=zip_buffer.getvalue(),
            file_name=f"{model_code}_esop.zip",
            mime="application/zip",
            type="primary"
        )
    with col_d2:
        st.download_button(
            label="Download awm_data.xml",
            data=awm_xml_bytes,
            file_name="awm_data.xml",
            mime="application/xml"
        )
    with col_d3:
        st.download_button(
            label="Download awm_partslist.xml",
            data=parts_xml_bytes,
            file_name="awm_partslist.xml",
            mime="application/xml"
        )
        
    with st.expander("Preview Generated awm_data.xml"):
        st.code(awm_xml_bytes.decode("utf-8")[:4000], language="xml")
