# /// script
# dependencies = [
#   "pandas",
#   "openpyxl",
#   "python-docx"
# ]
# ///

import os
import json
import re
import html
import pandas as pd
from datetime import datetime
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

# Paths
DATA_DIR = "data"
JSON_PATH = os.path.join(DATA_DIR, "contributions.json")
CSV_PATH = os.path.join(DATA_DIR, "contributions.csv")
DOCX_PATH = os.path.join(DATA_DIR, "user2026_abstracts.docx")

def format_datetime(iso_str):
    if not iso_str:
        return ""
    try:
        # e.g., "2026-07-09T08:30:00+00:00" -> "2026-07-09 08:30"
        dt = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
        return dt.strftime("%Y-%m-%d %H:%M")
    except Exception:
        return iso_str

def get_custom_field_value(fields, field_id):
    for f in fields:
        if f.get("id") == field_id:
            return f.get("value", "").strip()
    return ""

def clean_text_for_csv(text):
    if not text:
        return ""
    # 1. Unescape HTML entities
    text = html.unescape(text)
    # Normalize spaces
    text = text.replace('\xa0', ' ').replace('\u2009', ' ').replace('&nbsp;', ' ').replace('&thinsp;', ' ')
    # Clean links
    text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', r'\1 (\2)', text)
    # 2. Strip Markdown headers
    text = re.sub(r'(?m)^#+\s*(.*?)\s*$', r'\1', text)
    # 3. Strip Markdown bold/italic
    text = re.sub(r'\*\*\*([^\n*]+)\*\*\*', r'\1', text)
    text = re.sub(r'\*\*([^\n*]+)\*\*', r'\1', text)
    text = re.sub(r'__([^\n_]+)__', r'\1', text)
    text = re.sub(r'\*([^\n*]+)\*', r'\1', text)
    text = re.sub(r'_([^\n_]+)_', r'\1', text)
    # 4. Normalize list markers
    text = re.sub(r'(?m)^[*-]\s+', r'• ', text)
    return text.strip()

def clean_general_text(text):
    if not text:
        return ""
    text = html.unescape(text)
    text = text.replace('\xa0', ' ').replace('\u2009', ' ').replace('&nbsp;', ' ').replace('&thinsp;', ' ')
    return text.strip()

def add_paragraph_with_markdown(doc, text, style='Book_Body'):
    p = doc.add_paragraph(style=style)
    # Tokenise text by bold and italic markers, preventing false positive matches
    # for math or list symbols by checking that there are no spaces immediately inside the markers.
    pattern = re.compile(
        r"("
        r"\*\*\*(?!\s).+?(?<!\s)\*\*\*"
        r"|\*\*(?!\s).+?(?<!\s)\*\*"
        r"|__(?!\s).+?(?<!\s)__"
        r"|\*(?!\s)[^*]+?(?<!\s)\*"
        r"|_(?!\s)[^_]+?(?<!\s)_"
        r")"
    )
    parts = pattern.split(text)
    
    for part in parts:
        if not part:
            continue
        
        if part.startswith('***') and part.endswith('***'):
            run = p.add_run(part[3:-3])
            run.bold = True
            run.italic = True
        elif part.startswith('**') and part.endswith('**'):
            run = p.add_run(part[2:-2])
            run.bold = True
        elif part.startswith('__') and part.endswith('__'):
            run = p.add_run(part[2:-2])
            run.bold = True
        elif part.startswith('*') and part.endswith('*'):
            run = p.add_run(part[1:-1])
            run.italic = True
        elif part.startswith('_') and part.endswith('_'):
            run = p.add_run(part[1:-1])
            run.italic = True
        else:
            p.add_run(part)
    return p

def add_abstract_description(doc, desc_text):
    if not desc_text:
        return
    
    # 1. Unescape HTML and normalize spaces
    desc_text = html.unescape(desc_text)
    desc_text = desc_text.replace('\xa0', ' ').replace('\u2009', ' ').replace('&nbsp;', ' ').replace('&thinsp;', ' ')
    
    # Clean links first
    desc_text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', r'\1 (\2)', desc_text)
    
    # 2. Split into blocks/paragraphs by double newlines
    raw_paragraphs = [p.strip() for p in re.split(r'\n\s*\n', desc_text) if p.strip()]
    
    for raw_p in raw_paragraphs:
        # Check if the block is a header
        header_match = re.match(r'^(#+)\s*(.*)$', raw_p)
        if header_match:
            header_content = header_match.group(2).strip()
            add_paragraph_with_markdown(doc, header_content, style='Book_SubHeader')
            continue
            
        # Or starts and ends with ** (e.g. **Outline:**) and doesn't span multiple lines
        bold_hdr_match = re.match(r'^\*\*([^\n*]+)\*\*(:?)$', raw_p)
        if bold_hdr_match:
            header_content = bold_hdr_match.group(1).strip() + bold_hdr_match.group(2)
            add_paragraph_with_markdown(doc, header_content, style='Book_SubHeader')
            continue
            
        # Check if this paragraph contains list items separated by single newlines.
        lines = raw_p.split('\n')
        is_list_block = all(re.match(r'^\s*([*-•]|\d+\.)\s+', line) for line in lines if line.strip())
        
        if is_list_block and len(lines) > 1:
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                item_match = re.match(r'^\s*([*-•]|\d+\.)\s+(.*)$', line)
                if item_match:
                    marker = item_match.group(1)
                    content = item_match.group(2).strip()
                    if re.match(r'^\d+\.', marker):
                        p_text = f"{marker} {content}"
                    else:
                        p_text = f"• {content}"
                    add_paragraph_with_markdown(doc, p_text, style='Book_List')
            continue
            
        # Single line list item
        item_match = re.match(r'^\s*([*-•]|\d+\.)\s+(.*)$', raw_p)
        if item_match:
            marker = item_match.group(1)
            content = item_match.group(2).strip()
            if re.match(r'^\d+\.', marker):
                p_text = f"{marker} {content}"
            else:
                p_text = f"• {content}"
            add_paragraph_with_markdown(doc, p_text, style='Book_List')
            continue
            
        # Regular paragraph
        p_text = " ".join([line.strip() for line in lines if line.strip()])
        add_paragraph_with_markdown(doc, p_text, style='Book_Body')

def setup_styles(doc):
    styles = doc.styles
    
    # 1. Book_Session style
    try:
        s_session = styles.add_style('Book_Session', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_session = styles['Book_Session']
    s_session.font.name = 'Liberation Sans'
    s_session.font.size = Pt(14)
    s_session.font.bold = True
    s_session.font.color.rgb = RGBColor(27, 54, 93)  # Dark Blue
    s_session.paragraph_format.space_before = Pt(24)
    s_session.paragraph_format.space_after = Pt(8)
    s_session.paragraph_format.keep_with_next = True
    
    # 2. Book_Title style
    try:
        s_title = styles.add_style('Book_Title', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_title = styles['Book_Title']
    s_title.font.name = 'Liberation Sans'
    s_title.font.size = Pt(12)
    s_title.font.bold = True
    s_title.font.color.rgb = RGBColor(0, 0, 0)
    s_title.paragraph_format.space_before = Pt(12)
    s_title.paragraph_format.space_after = Pt(4)
    s_title.paragraph_format.keep_with_next = True
    
    # 3. Book_Authors style
    try:
        s_authors = styles.add_style('Book_Authors', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_authors = styles['Book_Authors']
    s_authors.font.name = 'Liberation Sans'
    s_authors.font.size = Pt(10)
    s_authors.font.italic = True
    s_authors.paragraph_format.space_before = Pt(2)
    s_authors.paragraph_format.space_after = Pt(2)
    s_authors.paragraph_format.keep_with_next = True
    
    # 4. Book_Affiliations style
    try:
        s_affil = styles.add_style('Book_Affiliations', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_affil = styles['Book_Affiliations']
    s_affil.font.name = 'Liberation Sans'
    s_affil.font.size = Pt(9)
    s_affil.font.color.rgb = RGBColor(90, 90, 90)  # Muted gray
    s_affil.paragraph_format.space_before = Pt(0)
    s_affil.paragraph_format.space_after = Pt(6)
    s_affil.paragraph_format.keep_with_next = True
    
    # 5. Book_Body style
    try:
        s_body = styles.add_style('Book_Body', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_body = styles['Book_Body']
    s_body.font.name = 'Liberation Sans'
    s_body.font.size = Pt(10)
    s_body.paragraph_format.space_before = Pt(4)
    s_body.paragraph_format.space_after = Pt(12)
    s_body.paragraph_format.line_spacing = 1.15
    
    # 6. Book_Prereqs style
    try:
        s_prereq = styles.add_style('Book_Prereqs', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_prereq = styles['Book_Prereqs']
    s_prereq.font.name = 'Liberation Sans'
    s_prereq.font.size = Pt(9.5)
    s_prereq.font.italic = True
    s_prereq.font.color.rgb = RGBColor(46, 91, 136)  # Slate blue
    s_prereq.paragraph_format.space_before = Pt(4)
    s_prereq.paragraph_format.space_after = Pt(8)
    
    # 7. Book_SubHeader style
    try:
        s_sub = styles.add_style('Book_SubHeader', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_sub = styles['Book_SubHeader']
    s_sub.font.name = 'Liberation Sans'
    s_sub.font.size = Pt(10.5)
    s_sub.font.bold = True
    s_sub.font.color.rgb = RGBColor(27, 54, 93)  # Dark Blue
    s_sub.paragraph_format.space_before = Pt(10)
    s_sub.paragraph_format.space_after = Pt(3)
    s_sub.paragraph_format.keep_with_next = True
    
    # 8. Book_List style
    try:
        s_list = styles.add_style('Book_List', WD_STYLE_TYPE.PARAGRAPH)
    except ValueError:
        s_list = styles['Book_List']
    s_list.font.name = 'Liberation Sans'
    s_list.font.size = Pt(10)
    s_list.paragraph_format.space_before = Pt(2)
    s_list.paragraph_format.space_after = Pt(4)
    s_list.paragraph_format.left_indent = Pt(12)
    s_list.paragraph_format.line_spacing = 1.15

def main():
    print("Loading contributions JSON...")
    with open(JSON_PATH, "r", encoding="utf-8") as f:
        contributions = json.load(f)
    
    print(f"Loaded {len(contributions)} contributions.")
    
    # --- Part 1: Process Data for Tabular (CSV) ---
    flat_rows = []
    for c in contributions:
        # Extract basic info
        cid = c.get("id")
        friendly_id = c.get("friendly_id")
        title = c.get("title", "").strip()
        description = c.get("description", "").strip()
        duration_min = c.get("duration", 0) // 60
        
        session_title = c.get("session", {}).get("title", "") if c.get("session") else ""
        session_block_title = c.get("session_block", {}).get("title", "") if c.get("session_block") else ""
        track_title = c.get("track", {}).get("title", "") if c.get("track") else ""
        type_name = c.get("type", {}).get("name", "") if c.get("type") else ""
        
        start_time = format_datetime(c.get("start_dt"))
        end_time = format_datetime(c.get("end_dt"))
        room_name = c.get("room_name", "")
        
        # Persons
        persons = c.get("persons", [])
        author_strings = []
        speaker_names = []
        for p in persons:
            name = clean_general_text(p.get("full_name", ""))
            affiliation = clean_general_text(p.get("affiliation", ""))
            is_speaker = p.get("is_speaker", False)
            author_type = p.get("author_type", "")
            
            affil_suffix = f" ({affiliation})" if affiliation else ""
            speaker_suffix = " [Speaker]" if is_speaker else ""
            author_strings.append(f"{name}{affil_suffix}{speaker_suffix}")
            
            if is_speaker:
                speaker_names.append(name)
        
        authors_flat = "; ".join(author_strings)
        speakers_flat = "; ".join(speaker_names)
        
        # Custom fields
        custom_fields = c.get("custom_fields", [])
        keywords = get_custom_field_value(custom_fields, 16)
        virtual_opt = get_custom_field_value(custom_fields, 17)
        add_material = get_custom_field_value(custom_fields, 20)
        learning_goals = get_custom_field_value(custom_fields, 21)
        target_audience = get_custom_field_value(custom_fields, 22)
        prereqs = get_custom_field_value(custom_fields, 23)
        ai_tools = get_custom_field_value(custom_fields, 24)
        
        row = {
            "ID": cid,
            "Friendly ID": friendly_id,
            "Title": clean_general_text(title),
            "Abstract": clean_text_for_csv(description),
            "Session": clean_general_text(session_title),
            "Session Block": clean_general_text(session_block_title),
            "Track": clean_general_text(track_title),
            "Type": clean_general_text(type_name),
            "Start Time": start_time,
            "End Time": end_time,
            "Duration (Min)": duration_min,
            "Room": clean_general_text(room_name),
            "Speakers": clean_general_text(speakers_flat),
            "Authors & Affiliations": clean_general_text(authors_flat),
            "Keywords": clean_text_for_csv(keywords),
            "Virtual Option": clean_general_text(virtual_opt),
            "Prerequisites": clean_text_for_csv(prereqs),
            "Learning Goals": clean_text_for_csv(learning_goals),
            "Target Audience": clean_text_for_csv(target_audience),
            "AI Tools Used": clean_text_for_csv(ai_tools),
            "Additional Material": clean_text_for_csv(add_material)
        }
        flat_rows.append(row)
        
    df = pd.DataFrame(flat_rows)
    df.to_csv(CSV_PATH, index=False, encoding="utf-8")
    print(f"Saved tabular export to {CSV_PATH}")
    
    # --- Part 2: Generate Styled DOCX ---
    print("Generating styled Word document...")
    doc = Document()
    setup_styles(doc)
    
    # Title Page / Header
    title_p = doc.add_paragraph()
    title_run = title_p.add_run("useR! 2026 Abstract Book")
    title_run.font.size = Pt(24)
    title_run.font.bold = True
    title_run.font.name = 'Liberation Sans'
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(24)
    
    # Sorting logic for the book:
    # 1. Group by session type priority: Keynote -> Tutorials -> Talks -> Lightning Talks -> Poster -> Unscheduled/Other
    # 2. Within each group: sort by start_dt. If start_dt is missing, sort by title.
    def get_session_priority(session_name):
        session_name = session_name.lower()
        if "keynote" in session_name:
            return 1
        elif "tutorial" in session_name:
            return 2
        elif "talk" in session_name:
            return 3
        elif "lightning" in session_name:
            return 4
        elif "poster" in session_name:
            return 5
        elif session_name == "":
            return 9  # Unscheduled last
        return 6
        
    def sort_key(contrib):
        sess_title = contrib.get("session", {}).get("title", "") if contrib.get("session") else ""
        priority = get_session_priority(sess_title)
        start_dt = contrib.get("start_dt", "") or ""
        title = contrib.get("title", "") or ""
        return (priority, start_dt, title)
        
    sorted_contributions = sorted(contributions, key=sort_key)
    
    current_session = None
    
    for c in sorted_contributions:
        # Session Header
        sess_title = c.get("session", {}).get("title", "") if c.get("session") else "Unscheduled"
        sess_block = c.get("session_block", {}).get("title", "") if c.get("session_block") else ""
        full_session_hdr = f"{sess_title} - {sess_block}" if sess_block else sess_title
        full_session_hdr = clean_general_text(full_session_hdr)
        
        if full_session_hdr != current_session:
            current_session = full_session_hdr
            doc.add_paragraph(current_session, style='Book_Session')
            
        # Title
        title_text = clean_general_text(c.get("title", ""))
        doc.add_paragraph(title_text, style='Book_Title')
        
        # Authors (with Speaker underlined)
        persons = c.get("persons", [])
        if persons:
            author_p = doc.add_paragraph(style='Book_Authors')
            # Sort primary authors first
            persons_sorted = sorted(persons, key=lambda x: 0 if x.get("author_type") == "primary" else 1)
            
            for i, p in enumerate(persons_sorted):
                name = clean_general_text(p.get("full_name", ""))
                is_speaker = p.get("is_speaker", False)
                
                run = author_p.add_run(name)
                if is_speaker:
                    run.underline = True
                    run.bold = True
                    
                if i < len(persons_sorted) - 1:
                    author_p.add_run(", ")
            
            # Affiliations
            affiliations = []
            seen_affils = set()
            for p in persons_sorted:
                aff = clean_general_text(p.get("affiliation", ""))
                if aff and aff not in seen_affils:
                    seen_affils.add(aff)
                    affiliations.append(aff)
            
            if affiliations:
                affil_text = "; ".join(affiliations)
                doc.add_paragraph(affil_text, style='Book_Affiliations')
        
        # Abstract Body
        desc_text = c.get("description", "").strip()
        if desc_text:
            add_abstract_description(doc, desc_text)
            
        # Custom Info (Prerequisites / Learning Goals for Tutorials)
        custom_fields = c.get("custom_fields", [])
        prereqs = get_custom_field_value(custom_fields, 23)
        learning_goals = get_custom_field_value(custom_fields, 21)
        
        prereq_lines = []
        if prereqs:
            prereq_lines.append(f"Prerequisites: {clean_text_for_csv(prereqs)}")
        if learning_goals:
            prereq_lines.append(f"Learning Goals:\n{clean_text_for_csv(learning_goals)}")
            
        if prereq_lines:
            prereq_text = "\n".join(prereq_lines)
            doc.add_paragraph(prereq_text, style='Book_Prereqs')
            
    # Save the document
    doc.save(DOCX_PATH)
    print(f"Saved styled Word document to {DOCX_PATH}")
    print("Done!")

if __name__ == "__main__":
    main()
