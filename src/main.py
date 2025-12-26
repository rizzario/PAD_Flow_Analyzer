import re
import html
import os
import tkinter as tk
from tkinter import filedialog

# ==========================================
# 1. Helper Functions
# ==========================================
def normalize_pad_code(text):
    pattern = re.compile(r"\$'''(.*?)'''", re.DOTALL)
    def replace_newlines(match):
        content = match.group(1)
        cleaned = content.replace('\n', '<<NL>>').replace('\r', '')
        return f"$'''{cleaned}'''"
    return pattern.sub(replace_newlines, text)

def clean_pad_string(text):
    text = re.sub(r"\$'''(.*?)'''", r'"\1"', text)
    text = re.sub(r"[a-zA-Z][0-9]+: ", "", text)
    return text.strip()

def summarize_variable_content(text):
    analysis_text = text.replace("<<NL>>", "\n").replace('\\"', '"')
    if "GetScriptingEngine" in analysis_text and "SapGuiAuto" in analysis_text: return "🔌 [SAP Connection]"
    if ".text =" in analysis_text and "/NY" in analysis_text: return "🤖 [SAP Transaction]"
    if "session.findById" in analysis_text: return f"🤖 [SAP Script] ({analysis_text.count('findById')} steps)"
    if "ExpandEnvironmentStrings" in analysis_text and "USERNAME" in analysis_text: return "👤 [System] Get Username"
    if "Excel.Application" in analysis_text: return "📊 [Excel VBScript]"
    clean_text = clean_pad_string(text).replace("<<NL>>", " ")
    return clean_text[:60] + "..." if len(clean_text) > 60 else clean_text

# ==========================================
# 2. Logic: Pseudo Code (Strict Counter Logic)
# ==========================================
def generate_pseudo_code(pad_source_code):
    normalized_code = normalize_pad_code(pad_source_code)
    lines = normalized_code.strip().split('\n')
    
    pseudo_lines = []
    indent_level = 0
    indent_str = "    " 

    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'): continue

        # Regex จับ Keyword หลัก รวมถึง **REGION และ EXIT
        match = re.match(r"^(\*\*REGION|[a-zA-Z]+\.[a-zA-Z]+|Loop\.[a-zA-Z]+|IF|ELSE|END|SET|LOOP|SWITCH|CASE|DefaultCase|EXIT|\*\*END)(.*)", line, re.IGNORECASE)
        if not match: continue
        
        action_full = match.group(1)
        params = match.group(2)
        
        display_text = ""
        
        # Flags สำหรับจัดการ Counter
        is_opening = False  # บรรทัดนี้เปิด Block (IF, LOOP, REGION)
        is_closing = False  # บรรทัดนี้ปิด Block (END)
        is_middle  = False  # บรรทัดนี้อยู่ตรงกลาง (ELSE, CASE) -> ถอยแล้วเดินหน้า

        # --- 1. Identify Action Type ---

        # Region (PAD Grouping)
        if "**REGION" in action_full.upper():
            region_name = params.strip()
            display_text = f"📦 REGION: {region_name}"
            is_opening = True

        # IF / ELSE
        elif "IF" in action_full:
            cond = params.replace("If (", "").replace(") Then", "").strip()
            display_text = f"❓ If {clean_pad_string(cond)}:"
            is_opening = True
        elif "ELSE" in action_full:
            display_text = "🔀 Else:"
            is_middle = True
        
        # LOOP
        elif "Loop" in action_full or action_full.upper() == "LOOP":
            if "FOREACH" in line.upper(): display_text = f"🔄 {line.replace('LOOP', '').strip()}"
            else: display_text = "🔄 Loop:"
            is_opening = True

        # SWITCH / CASE
        # --- SWITCH ---
        elif "SWITCH" in action_full:
            # Logic ใหม่: รองรับทั้ง "Value: ..." และ "SWITCH ตัวแปร"
            val_match = re.search(r"Value: (.*)", params)
            if val_match:
                raw_val = val_match.group(1)
            else:
                # ถ้าไม่เจอ Value: ให้เอา text ที่เหลือมาเลย (ตัด = ออกเผื่อมี)
                raw_val = params.replace("=", "").strip()
            
            val_str = clean_pad_string(raw_val)
            display_text = f"🔻 Switch ({val_str}):"
            is_opening = True

        # --- CASE ---
        elif "CASE" in action_full and "ChangeCase" not in action_full:
            # Logic ใหม่: รองรับทั้ง "Value: ..." และ "CASE = 1"
            val_match = re.search(r"Value: (.*)", params)
            if val_match:
                raw_val = val_match.group(1)
            else:
                # ถ้าไม่เจอ Value: ให้ตัดเครื่องหมาย = ทิ้ง แล้วเอาเลขมา
                raw_val = params.replace("=", "").strip()

            val_str = clean_pad_string(raw_val)
            display_text = f"🔹 Case {val_str}:"
            is_middle = True

        elif "DefaultCase" in action_full:
            display_text = f"🔹 Default Case:"
            is_middle = True

        # END
        elif "END" in action_full:
            print(action_full)
            # เช็คว่าเป็น End Region หรือไม่ (ถ้า PAD เขียน End Region)
            if "REGION" in params.upper(): display_text = "End Region"
            else: display_text = "End Block"
            is_closing = True

        # EXIT
        elif "EXIT" in action_full.upper():
            display_text = f"🚪 EXIT Process (Code: 0)"
            # Exit ไม่เปลี่ยน Indent เพราะมันแค่จบการทำงานบรรทัดนั้น

        # Standard Actions
        elif "Variables.Set" in action_full or action_full.upper() == "SET":
            if "Name:" in params:
                var_name = re.search(r"Name: (\$.*?'''|%.*?%)", params)
                var_val = re.search(r"Value: (\$.*?'''|%.*?%)", params)
                name = clean_pad_string(var_name.group(1)) if var_name else "Var"
                raw_val = var_val.group(1) if var_val else ""
            else:
                parts = params.split(" TO ", 1)
                name = parts[0].strip()
                raw_val = parts[1].strip() if len(parts) > 1 else ""
            summary_val = summarize_variable_content(raw_val)
            if "[SAP" in summary_val or "GetScriptingEngine" in raw_val.replace("<<NL>>", "\n"): continue 
            display_text = f"📝 Set {name} = {summary_val}"

        elif "RunVBScript" in action_full:
             code_snippet = re.search(r"VBScriptCode: (\$.*?'''|%.*?%)", params)
             raw_code = code_snippet.group(1) if code_snippet else params
             if raw_code.strip().replace("$'''", "").replace("'''", "").strip().startswith("%"):
                 var_ref = raw_code.replace("$'''", "").replace("'''", "").replace("%", "").strip()
                 summary_code = f"Variable ({var_ref})" 
             else:
                 summary_code = summarize_variable_content(raw_code)
             display_text = f"⚡ Run VBScript: {summary_code}"

        elif "Excel.Launch" in action_full:
            path = re.search(r"Path: (\$.*?'''|%.*?%)", params)
            path_str = clean_pad_string(path.group(1)) if path else "New Excel"
            display_text = f"📂 Open Excel: {path_str}"
        
        else:
            clean_params = clean_pad_string(params).replace("<<NL>>", " ")
            clean_params = re.sub(r"Instance=>.*", "", clean_params)
            action_name = action_full.split('.')[-1]
            display_text = f"⚙️ {action_name} {clean_params[:50]}"

        # --- 2. Apply Indentation Logic (The Counter) ---
        
        # ถ้าเป็นบรรทัดปิด (END) หรือตรงกลาง (ELSE/CASE) ให้ถอย Indent ก่อนพิมพ์
        if is_closing or is_middle:
            indent_level = max(0, indent_level - 1)

        prefix = indent_str * indent_level
        
        # Color Styling
        color = "#bdc3c7"
        if "Set" in display_text: color = "#a29bfe"
        elif "If" in display_text or "Else" in display_text: color = "#e67e22; font-weight:bold;"
        elif "SWITCH" in display_text: color = "#d35400; font-weight:bold;"
        elif "CASE" in display_text: color = "#e67e22;"
        elif "Loop" in display_text: color = "#3498db; font-weight:bold;"
        elif "REGION" in display_text: color = "#1abc9c; font-weight:bold; text-decoration: none;" # สีเขียวทะเล
        elif "Run VBScript" in display_text: color = "#e74c3c;"
        elif "EXIT" in display_text: color = "#c0392b; font-weight:bold;"
        
        pseudo_lines.append(f"<div style='font-family: Consolas, monospace; white-space: pre; color: {color};'>{prefix}{html.escape(display_text)}</div>")

        # ถ้าเป็นบรรทัดเปิด (IF/LOOP) หรือตรงกลาง (ELSE/CASE) ให้เพิ่ม Indent สำหรับบรรทัดถัดไป
        if is_opening or is_middle:
            indent_level += 1

    return "\n".join(pseudo_lines)

# ==========================================
# 3. Logic: Risk Analyzer
# ==========================================
def analyze_logic(pad_source_code):
    normalized_code = normalize_pad_code(pad_source_code)
    report = []
    
    if re.search(r"Excel\.Launch", normalized_code) and not re.search(r"Excel\.Close", normalized_code):
        report.append({"type": "High", "msg": "Excel Opened but not Closed."})
    
    emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", normalized_code)
    if emails:
        unique_emails = list(set(emails))
        report.append({"type": "Medium", "msg": f"Hardcoded Email found: {', '.join(unique_emails)}"})

    if "RunVBScript" in normalized_code:
        lines = normalized_code.split('\n')
        in_loop = False
        vb_in_loop = False
        for line in lines:
            if "Loop" in line or "LOOP" in line: in_loop = True
            if ("End" in line or "END" in line) and in_loop: in_loop = False 
            #print(str(in_loop) + " code: " + line)
            if in_loop and "RunVBScript" in line:
                vb_in_loop = True; break
        
        if vb_in_loop: report.append({"type": "High", "msg": "Performance Risk: VBScript executed inside a Loop."})
    
    return report

# ==========================================
# 4. Logic: Flowchart Generator (Fixed ChangeCase)
# ==========================================
def generate_mermaid_syntax(pad_source_code):
    normalized_code = normalize_pad_code(pad_source_code)
    
    mermaid_lines = ["graph TD"]
    mermaid_lines.append("    classDef default fill:#f5f5f5,stroke:#333,stroke-width:1px;")
    mermaid_lines.append("    classDef excel fill:#e1f5fe,stroke:#01579b,stroke-width:2px;")
    mermaid_lines.append("    classDef vbscript fill:#ffcdd2,stroke:#b71c1c,stroke-width:2px;")
    mermaid_lines.append("    classDef loop fill:#fff9c4,stroke:#fbc02d,stroke-width:2px,stroke-dasharray: 5 5;")
    mermaid_lines.append("    classDef group fill:#e0e0e0,stroke:#333,stroke-width:2px,stroke-dasharray: 5 5;")
    mermaid_lines.append("    classDef decision fill:#ffe0b2,stroke:#e65100,stroke-width:2px,shape:rhombus;") 

    lines = normalized_code.strip().split('\n')
    
    node_counter = 0
    previous_node_id = "Start"
    mermaid_lines.append(f'    Start("Start")')
    stack = []

    buffer_action = ""
    buffer_count = 0
    
    def flush_buffer(action, count, prev_id):
        nonlocal node_counter
        node_counter += 1
        curr_id = f"node_{node_counter}"
        label = html.escape(action)
        style = ""
        
        if count > 1:
            label = f"<b>{label} (x{count})</b>"
            style = ":::group"
        else:
            if "Excel" in action: style = ":::excel"
            elif "VBScript" in action: style = ":::vbscript"
            elif "findById" in action: label = "SAP Interaction"; style = ":::default"
        
        mermaid_lines.append(f'    {curr_id}["{label}"]{style}')
        mermaid_lines.append(f'    {prev_id} --> {curr_id}')
        return curr_id

    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'): continue

        match = re.match(r"^([a-zA-Z]+\.[a-zA-Z]+|findById|Loop\.[a-zA-Z]+|If|Else|End|SET|LOOP|Switch|Case|DefaultCase)", line, re.IGNORECASE)
        if not match: continue
        action_type_full = match.group(1)
        action_type = action_type_full.split('.')[-1]

        if action_type.upper() in ["FOREACH", "LOOP", "IF", "ELSE", "END", "SWITCH", "CASE", "DEFAULTCASE"]:
            # [FIXED] ดัก ChangeCase ออกจาก Case Logic
            if "CASE" in action_type.upper() and "CHANGECASE" in action_type.upper():
                pass # ปล่อยผ่านเป็น Action ปกติ
            else:
                if buffer_action:
                    previous_node_id = flush_buffer(buffer_action, buffer_count, previous_node_id)
                    buffer_action = ""; buffer_count = 0
                
                if action_type.upper() == "END":
                    if stack:
                        mermaid_lines.append("    end")
                        stack.pop()
                    continue
                
                node_counter += 1
                curr_id = f"node_{node_counter}"
                
                style = ""
                label = action_type
                if "LOOP" in action_type_full.upper():
                    mermaid_lines.append(f"    subgraph Loop_{node_counter} [Loop]")
                    stack.append(f"Loop_{node_counter}")
                    style = ":::loop"
                
                elif any(x in action_type.upper() for x in ["IF", "ELSE", "SWITCH", "CASE"]):
                    style = ":::decision"
                
                mermaid_lines.append(f'    {curr_id}["{label}"]{style}')
                mermaid_lines.append(f'    {previous_node_id} --> {curr_id}')
                previous_node_id = curr_id
                continue

        if action_type.upper() == "SET": continue 

        # Grouping
        if action_type == buffer_action:
            buffer_count += 1
        else:
            if buffer_action:
                previous_node_id = flush_buffer(buffer_action, buffer_count, previous_node_id)
            buffer_action = action_type
            buffer_count = 1

    if buffer_action:
        previous_node_id = flush_buffer(buffer_action, buffer_count, previous_node_id)

    mermaid_lines.append(f'    End("End")')
    mermaid_lines.append(f'    {previous_node_id} --> End')
    
    return "\n".join(mermaid_lines)

# ==========================================
# 5. Main Execution
# ==========================================
def create_full_report(pad_source_code, output_filename):
    pseudo_code_html = generate_pseudo_code(pad_source_code)
    mermaid_diagram = generate_mermaid_syntax(pad_source_code)
    analysis_results = analyze_logic(pad_source_code)
    
    report_html_items = ""
    if not analysis_results:
        report_html_items = "<div class='alert' style='background:#d4edda; color:#155724;'>✅ Good Job! No risks found.</div>"
    else:
        for item in analysis_results:
            color = "#f8d7da" if item['type'] == 'High' else "#fff3cd"
            text_color = "#721c24" if item['type'] == 'High' else "#856404"
            report_html_items += f"<div class='alert' style='background:{color}; color:{text_color};'><strong>[{item['type']}]</strong> {item['msg']}</div>"

    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>PAD Code Inspector</title>
        <script type="module">
            import mermaid from 'https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.esm.min.mjs';
            mermaid.initialize({{ startOnLoad: true }});
        </script>
        <style>
            body {{ font-family: 'Segoe UI', sans-serif; padding: 20px; background-color: #e9ecef; height: 95vh; box-sizing: border-box; }}
            .container {{ display: flex; gap: 15px; height: 100%; }}
            .card {{ background: white; padding: 15px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); overflow-y: auto; display: flex; flex-direction: column; }}
            .col-flow {{ flex: 1.5; }}
            .col-code {{ flex: 2; background-color: #2c3e50; color: #ecf0f1; }}
            .col-risk {{ flex: 1; }}
            h2 {{ margin-top: 0; border-bottom: 1px solid #ddd; padding-bottom: 10px; font-size: 1.2rem; }}
            .alert {{ padding: 10px; margin-bottom: 8px; border-radius: 4px; font-size: 0.9rem; }}
            .col-code h2 {{ color: #ecf0f1; border-color: #7f8c8d; }}
            ::-webkit-scrollbar {{ width: 8px; }}
            ::-webkit-scrollbar-track {{ background: #f1f1f1; }}
            ::-webkit-scrollbar-thumb {{ background: #888; border-radius: 4px; }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="card col-flow"><h2>🧩 Flowchart</h2><div class="mermaid">{mermaid_diagram}</div></div>
            <div class="card col-code"><h2>📜 Logic (Pseudo Code)</h2><div style="background: #2c3e50; padding: 10px;">{pseudo_code_html}</div></div>
            <div class="card col-risk"><h2>⚠️ Risk Analysis</h2>{report_html_items}</div>
        </div>
    </body>
    </html>
    """
    with open(output_filename, "w", encoding="utf-8") as f: f.write(html_content)
    print(f"✅ Report generated: {output_filename}")

if __name__ == "__main__":
    root = tk.Tk(); root.withdraw()
    print("⏳ Select PAD text file...")
    file_path = filedialog.askopenfilename(filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")])
    if file_path:
        try:
            with open(file_path, "r", encoding="utf-8") as f: content = f.read()
            out_path = os.path.splitext(file_path)[0] + "_insight.html"
            create_full_report(content, out_path)
            os.startfile(out_path)
            print("🚀 Report opened automatically!")
        except Exception as e: print(f"❌ Error: {e}")