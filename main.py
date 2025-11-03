
from openai import OpenAI
import json, os, re, openpyxl, warnings

# ====== GLOBAL CONFIG (shared) ======
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# API key handling (kept compatible with originals)
API_KEY = os.getenv("OPENAI_OPENAI_API_KEY", os.getenv("OPENAI_API_KEY", "REPLACE_ME"))
if API_KEY == "REPLACE_ME":
    API_KEY = ""  # fallback key if env var not set

# ---- Paths from the 8-sheet script  ----
transcript_path = r"D:\Freelancer\OpenAI\files\09-17_ã__ã_¼ã__ã_£ã_³ã_°_è¦_ã__æ_¹é__æ_®ã_»å_¦ç¿_æ_¯æ_´ã__é__å__å®_å_¨å_ºæº_ã__å__çµ¦.txt"
excel_path      = r"D:\Freelancer\OpenAI\Test files\Test-Jap\ã_µã_¼ã__ã_¹æ__å½_è__ä¼_è_°è¨_é_²ï¼_ä¿_å__ç_¨ï¼_æ¨_æº_æ§_å¼_ã__å__ç¨®å_ ç®_æ¨_æº_æ§_å¼_ï¼_Excelå½¢å¼_ï¼_92KBï¼_.xlsx"
output_path     = r"D:\Freelancer\OpenAI\Test files\Test-Jap\Output\ã_µã_¼ã__ã_¹æ__å½_è__ä¼_è_°è¨_é_²ï¼_ä¿_å__ç_¨ï¼_æ¨_æº_æ§_å¼_ã__å__ç¨®å_ ç®_æ¨_æº_æ§_å¼_ï¼_Excelå½¢å¼_ï¼_92KBï¼_.xlsx"

# Ensure output directory exists for the 8-sheet writer
out_dir = os.path.dirname(output_path) or "."
os.makedirs(out_dir, exist_ok=True)

# ====== INIT OPENAI (shared) ======
client = OpenAI(api_key=API_KEY)

# ====== READ TRANSCRIPT (shared for 8-sheet writer) ======
with open(transcript_path, "r", encoding="utf-8") as f:
    transcript = f.read()

# ====== SHARED HELPERS (used by all) ======
def strip_fences(s: str) -> str:
    s = s.strip()
    s = re.sub(r"^```(?:json)?\\s*", "", s)
    s = re.sub(r"\\s*```$", "", s)
    return s.strip()

def safe_json_loads(s: str):
    s2 = strip_fences(s)
    try:
        obj = json.loads(s2)
        if isinstance(obj, dict):
            return obj
    except json.JSONDecodeError:
        pass
    start, end = s2.find("{"), s2.rfind("}")
    if start != -1 and end != -1 and end > start:
        try:
            obj = json.loads(s2[start:end+1])
            if isinstance(obj, dict):
                return obj
        except Exception:
            pass
    return {}

def canon(key: str) -> str:
    k = key.lower()
    k = k.replace("（","(").replace("）",")")
    k = re.sub(r"\\s+"," ",k)
    k = re.sub(r"^[\\d\\.\\)\\s]+","",k)
    return k.strip()

def resolve_target_cell(ws, cell_ref):
    try:
        cell = ws[cell_ref]
        r, c = cell.row, cell.column
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
                return ws.cell(row=rng.min_row, column=rng.min_col).coordinate
        return cell_ref
    except Exception:
        for mr in ws.merged_cells.ranges:
            if cell_ref in mr:
                return ws.cell(row=mr.min_row, column=mr.min_col).coordinate
        return cell_ref

def get_load_wb():
    load_path = output_path if os.path.exists(output_path) else excel_path
    return openpyxl.load_workbook(load_path)

def get_val(data_canon, label: str, lang="Japanese"):
    block = data_canon.get(canon(label), {})
    if not isinstance(block, dict):
        return ""
    return str(block.get(lang,"") or "").strip()

def call_openai_and_parse(prompt: str):
    resp = client.chat.completions.create(
        model="gpt-4.1-mini-2025-04-14",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
            {"role": "user",   "content": prompt},
        ],
        temperature=0
    )
    raw = resp.choices[0].message.content or ""
    data = safe_json_loads(raw)
    if not data:
        resp_retry = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
                {"role": "user",   "content": prompt},
            ],
            temperature=0
        )
        raw = resp_retry.choices[0].message.content or ""
        data = safe_json_loads(raw)
    if not isinstance(data, dict) or not data:
        raise ValueError("No valid JSON returned.")
    return data

# ===============================================================
# ======================= SHEET 1..8 (inline) ===================
# ===============================================================
def run_sheet1():
    sheet_name = "特定事業所加算\u3000保存様式"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

 Below Details belongs to Record on Compliance with Standards Related to Specified Office Additions in Plan Consultation Support and Disability Child Consultation Support (For Storage) [Standard Format]:                        

    1. Status of Chief Consultation Support Specialists:
     -Consultation support specialist name?

    2 Status of consultation support specialists (those who have completed current training)"
      -Consultation support specialist name?    

    3. Holding regular meetings:
      -"Meetings are held at least once a week for the purpose of communicating information about users or points to note when providing services.*If ""yes,"" please attach a record of the meeting" presence or absence  ?        

    4. Ensuring a 24-hour contact system:
        -"Meetings are held at least once a week for the purpose of communicating information about users or points to note when providing services.*If ""yes,"" please attach a record of the meeting"    presence or absence    ?
        -specific method?

    5. Conducting training:
        -All newly hired consultation support specialists at the consultation support facility undergo training accompanied by a chief consultation support specialist in the case of the specific facility surcharge (I), and by a consultation support specialist who has completed in-service training in other cases.    presence or absence?

    6. Cooperation with core consultation support centers, etc:

      -(When a core consultation support center, etc. introduces a user who is difficult to support) We have begun providing planned consultation support (consultation support for children with disabilities) to that user.                         
        (i) presence or absence    ?        
        (ii) (Number of starts: )?

       -"(If a case study meeting is held by a core consultation support center, etc.)If participated in that case study meeting, etc."
            (i)presence or absence    ?        
            (ii)"Date of participation:?"
            (iii)Organizer:?    

    7. Number of cases handled per consultation support specialist:
        -Number of service use support cases per month (average for the previous six months)?
        -subject?
        -Number of consultation support specialists per month (average for the previous six months)?
        -people?                

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "Consultation support specialist name (Chief)": "F21",
        "Consultation support specialist name (Training completed)": "F26",
        "Holding regular meetings  presence or absence": "K35",
        "Ensuring a 24-hour contact system  presence or absence": "K43",
        "Ensuring a 24-hour contact system   specific method": "E45",
        "Conducting training   presence or absence": "K50",
        "Cooperation with core consultation support centers   presence or absence": "K56",
        "Cooperation with core consultation support centers   number of starts": "K57",
        "Participation in case study meeting   presence or absence": "K60",
        "Participation in case study meeting   date of participation": "K61",
        "Participation in case study meeting   organizer": "N61",
        "Number of service use support cases per month (avg previous six months)": "K67",
        "Number of consultation support specialists per month (avg previous six months)": "K68"
    }

    for label, cell_ref in cell_mapping.items():
        actual_cell = resolve_target_cell(ws, cell_ref)
        val = get_val(data_canon, label, "Japanese")
        ws[actual_cell] = val

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet2():
    sheet_name = "入院時情報提供書"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

    Below Details belongs to Hospitalization information form:                                                                                    
        -User name
        -Consultation support specialist name                                
        -Name of the institution providing the information
        -Family structure etc.
        -Life history
        -Medical history/disability history(Max 6 if avail):
            (-year and month            
            -matters)

        -Medical institution usage status
        -□ Overview of current living situation (daily routine of the person and caregiver, etc.)
        -1. Areas related to living standards (economic situation, living environment, etc.)                                                
        -2. Health and physical areas (medication status, dietary status, health management status)                           
        -3. Areas related to daily life (status of activities of daily living and instrumental activities of daily living)
        -"4. Communication Skills
        (Methods of expressing and communicating intentions and necessary support, understanding the intentions of others, etc.)"    
        -5. Areas related to social life skills (interpersonal relationships, outdoor mobility, money management, crisis management, etc.)
        -6. Areas related to social participation (hobbies, social activities, etc.)
        -7. Education and employment areas (study and employment status)    
        8. Family support area                
Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    def _pick_lang(value, lang="Japanese"):
        if isinstance(value, dict):
            return str(value.get(lang, "") or "").strip()
        return str(value or "").strip()

    def _get_mh_list(data_obj, lang="Japanese"):
        raw = data_obj.get("Medical history/disability history", [])
        if isinstance(raw, dict):
            raw_list = raw.get(lang, []) or []
            if not isinstance(raw_list, list):
                raw_list = []
        else:
            raw_list = raw if isinstance(raw, list) else []
        normalized = []
        for row in raw_list:
            if not isinstance(row, dict):
                continue
            ym_raw = row.get("year and month", "")
            mt_raw = row.get("matters", "")
            ym = _pick_lang(ym_raw, lang=lang)
            mt = _pick_lang(mt_raw, lang=lang)
            normalized.append({"year and month": ym, "matters": mt})
        return normalized

    cell_mapping = {
        "User name": "C3",
        "Consultation support specialist name": "S3",
        "Name of the institution providing the information": "E6",
        "Family structure etc.": "B9",
        "Life history": "B14",
        "Medical institution usage status": "I26",
        "Overview of current living situation (daily routine of the person and caregiver, etc.)": "A32",
        "1. Areas related to living standards (economic situation, living environment, etc.)": "A41",
        "2. Health and physical areas (medication status, dietary status, health management status)": "A50",
        "3. Areas related to daily life (status of activities of daily living and instrumental activities of daily living)": "A61",
        "4. Communication Skills (Methods of expressing and communicating intentions and necessary support, understanding the intentions of others, etc.)": "A74",
        "5. Areas related to social life skills (interpersonal relationships, outdoor mobility, money management, crisis management, etc.)": "A85",
        "6. Areas related to social participation (hobbies, social activities, etc.)": "A93",
        "7. Education and employment areas (study and employment status)": "A101",
        "8. Family support area": "A109"
    }

    for label, cell_ref in cell_mapping.items():
        actual_cell = resolve_target_cell(ws, cell_ref)
        ws[actual_cell] = get_val(data_canon, label, "Japanese")

    cell_mapping_table = {
        "Medical history/disability history - year and month 1": "B20",
        "Medical history/disability history - matters 1":       "F20",
        "Medical history/disability history - year and month 2": "B22",
        "Medical history/disability history - matters 2":       "F22",
        "Medical history/disability history - year and month 3": "B24",
        "Medical history/disability history - matters 3":       "F24",
        "Medical history/disability history - year and month 4": "M20",
        "Medical history/disability history - matters 4":       "Q20",
        "Medical history/disability history - year and month 5": "M22",
        "Medical history/disability history - matters 5":       "Q22",
        "Medical history/disability history - year and month 6": "M24",
        "Medical history/disability history - matters 6":       "Q24",
    }

    _mh_rows = _get_mh_list(data, lang="Japanese")
    for idx in range(1, 6+1):
        ym  = _mh_rows[idx-1]["year and month"] if idx-1 < len(_mh_rows) else ""
        mat = _mh_rows[idx-1]["matters"]        if idx-1 < len(_mh_rows) else ""
        cell_year = cell_mapping_table.get(f"Medical history/disability history - year and month {idx}")
        cell_mat  = cell_mapping_table.get(f"Medical history/disability history - matters {idx}")
        if cell_year:
            ws[resolve_target_cell(ws, cell_year)] = ym
        if cell_mat:
            ws[resolve_target_cell(ws, cell_mat)] = mat

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet3():
    sheet_name = "退院・退所加算\u3000保存様式"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

 Below Details Belongs to Discharge/Discharge Surcharge Record (for storage) [Standard Form].

    -User Name
    -Consultation support specialist name
    -Records of information exchange with hospitals, facilities, etc (Max 3):
     1.Institution Name(Person in Charge)
     2.year
     3.month
     4.Time
     5.Place
     6.Contents of information exchange, etc.

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "User Name": "D4",
        "Consultation support specialist name": "T4",
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet4():
    sheet_name = "医療・保育・教育連携加算\u3000保存様式"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

Below details Belongs to Medical, Childcare, and Educational Institutions Collaboration — Record (For Storage) [Standard Format]

    -User Name        
    -Consultation support specialist name

    -Record of information exchange with medical institutions, childcare centers, educational institutions, etc (Max 3):
      1. Institution Name (Person in Charge)
      2. year
      3. month
      4. Time
      5. Place
      6. Contents of information exchange, etc.

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "User Name": "D4", 
        "Consultation support specialist name": "T4",
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet5():
    sheet_name = "サービス担当者会議記録\u3000保存様式"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

 Below details Belongs to Service Provider Meeting — Record (For Storage) [Standard Format]
        -User Name        
        -Consultation support specialist name
        - Meeting Date:
            -Year
            -Month
            -Day
            -Meeting Time

        -Meeting location        

        -Category (Choose one):
            1. Service Use Support
            2. Continued Service Use Support

        -Meeting Attendees (Max6):
            -Affiliation (Occupation)                
            -Name

        -Items Discussed?
        -Content Discussed?
        -Results Discussed?
        -Other?

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}

Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "UserName": "D3",
        "User Name": "D3",
        "Meeting location": "D7",
        "ConsultationSupportSpecialistName": "T3",
        "Consultation support specialist name": "T3",
        "Category": "F9",
        "Items Discussed": "D16",
        "Content Discussed": "D25",
        "Results Discussed": "D39",
        "Other": "D53"
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet6():
    sheet_name = "サービス提供時モニタリング記録\u3000保存様式"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

 Below details Belongs to Service Provision Monitoring — Record (For Storage)

    -User Name        
    -Consultation support specialist name
    - Implementation Date:
        -Year
        -Month
        -Day
    -Implementation Time
    -Implementation Location (Home / Office Name, etc.)    
    -Items to Confirm (To be filled in before monitoring)
    -Support Provided
    -User's Condition at the Time of Service Provision
    -Other(Interactions with the user, service providers, etc.)

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "User Name": "D4",
        "Consultation support specialist name": "T4",
        "Implementation Date": "E6",
        "Implementation Time": "Q6",
        "Implementation Location": "K8",
        "Items to Confirm": "F11",
        "Support Provided": "F22",
        "User's Condition at the Time of Service Provision": "F36",
        "Other": "F49"
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet7():
    sheet_name = "体制加算\u3000記録"
    prompt = f"""
Below details Belongs to Record on Compliance Status with Standards Related to Various Support System Additions in Plan Consultation Support and Child Disability Consultation Support.
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

  -Heisei
  -Year
  -Month of Service Provision

  *Type of Addition:
      1. Behavioral Disability Support System Addition:Category( 1. New 2. Continued 3. Ended)?
      2. Medical Care Support System Addition: Category( 1. New 2. Continued 3. Ended)?
      3. Mental Disability Support System Addition: Category( 1. New 2. Continued 3. Ended)?

  *Status of Consultation Support Specialists:
       1) Status of Consultation Support Specialists (Those who have completed the “Practical Training for Severe Behavioral Disability Support Providers,” etc.):
         -Training Name
         -Name of Trainee    

        2) Status of Consultation Support Specialists(Those who have completed the “Medical Care Coordinator Training for Children Requiring Medical Care,” etc.):
          -Training Name
          -Name of Trainee

        3) Status of Consultation Support Specialists(Those who have completed training on the characteristics of disabilities and support techniques for supporting people with mental disabilities):
           -Training Name
           -Name of Trainee

 *Publication Status of Deployment of the Above Consultation Support Specialists:
        1) Behavioral Disability Support System Addition:  -It is publicly stated that personnel who have completed “Practical Training for Severe Behavioral Disability Support Providers,” etc., are deployed. Answer only(Yes/No)?
            -Specific Method?

        2) Medical Care Support System Addition:-It is publicly stated that personnel who have completed “Medical Care Coordinator Training for Children Requiring Medical Care,” etc., are deployed. Answer only(Yes/No)?
            -Specific Method?

        3) Mental Disability Support System Addition: -It is publicly stated that personnel who have completed “Medical Care Coordinator Training for Children Requiring Medical Care,” etc., are deployed. Answer only (Yes/No)?
            -Specific Method?

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "Heisei": "B4",
        "Year": "D4",
        "Month of Service Provision": "J4",
        "Type of Addition": "I7",
        "Status of Consultation Support Specialists": "F18",
        "Publication Status of Deployment of the Above Consultation Support Specialists": "M45"
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

def run_sheet8():
    sheet_name = "体制加算\u3000名簿"
    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.

Below details Belongs to "<Behavioral Disorder Support System Surcharge> Register of users with expertise in behavioral disorder support, such as those receiving behavioral support and severe home care services."

-NO
-User Name
-Contract Start Date
-Contract end Date

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}


Transcript:
{transcript}
"""
    data = call_openai_and_parse(prompt)
    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False, indent=2))

    wb = get_load_wb()
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    data_canon = {canon(k): v for k, v in data.items()}

    cell_mapping = {
        "NO": "A4",
        "User Name": "B4",
        "Contract Start Date": "E4",
        "Contract end Date": "H4",
    }
    for label, cell_ref in cell_mapping.items():
        ws[resolve_target_cell(ws, cell_ref)] = get_val(data_canon, label, "Japanese")

    wb.active = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else 0
    wb.save(output_path)

# ===============================================================
# ============= モニタ/計画/別紙１ =========
# ===============================================================
def run_sheet_monitor():
    API_KEY_LOCAL = os.getenv("OPENAI_API_KEY", "REPLACE_ME")
    client_local = OpenAI(api_key=API_KEY_LOCAL)

    transcript_path_local = r"C:\Users\hp\Downloads\music\test.txt"
    excel_path_local      = r"D:\Freelancer\OpenAI\Test files\Test-Jap\æ§_å¼_11ã__ã_¢ã__ã_¿ã_ªã_³ã_°å ±å__æ_¸ï¼_Excelå½¢å¼_ï¼_45KBï¼_.xlsx"
    output_path_local     = r"D:\Freelancer\OpenAI\Test files\Test-Jap\Output\æ§_å¼_11ã__ã_¢ã__ã_¿ã_ªã_³ã_°å ±å__æ_¸ï¼_Excelå½¢å¼_ï¼_45KBï¼_.xlsx"
    sheet_name      = "モニタ"

    os.makedirs(os.path.dirname(output_path_local) or ".", exist_ok=True)

    with open(transcript_path_local, "r", encoding="utf-8") as f:
        transcript_local = f.read().strip()

    prompt = f"""
Extract the following information in bilingual format (Japanese & English) from the transcript below.

If any information is missing, return empty strings.
Always return valid JSON — no explanations, no markdown, no text outside the JSON.

Return structure example:
{{
  "User name (child's name)": {{"Japanese":"", "English":""}},
  "Parent's name": {{"Japanese":"", "English":""}},
  ...
}}

Fields to extract:
1. User name (child's name)
2. Parent's name
3. Disability welfare service recipient certificate number
4. Community consultation support recipient certificate number
5. Plan Creation Date
6. Disability support category
7. Relationship to the person
8. Maximum user fee
9. Daycare recipient card number
10. Monitoring date
11. Consultation support business name
12. Planner
13. User consent signature field
14. Comprehensive assistance policy
15. Overall situation
16. Support goal (Max 6)
17. Achievement time (Max 6)
18. Service availability (Max 6)
19. Personal impressions and satisfaction (Max 6)
20. Degree of achievement of support goals (Max 6)
21. Future challenges and solutions (Max 6)
22. Other points to note (Max 6)

Transcript:
{transcript_local}
"""

    resp = client_local.chat.completions.create(
        model="gpt-4.1",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON. No extra text."},
            {"role": "user", "content": prompt},
        ],
        temperature=0
    )
    raw = resp.choices[0].message.content or ""
    data = safe_json_loads(raw)

    if not data:
        resp_retry = client_local.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "Return only valid JSON — no markdown or text outside it."},
                {"role": "user", "content": prompt},
            ],
            temperature=0
        )
        raw = resp_retry.choices[0].message.content or ""
        data = safe_json_loads(raw)

    if not isinstance(data, dict) or not any(isinstance(v, dict) for v in data.values()):
        data = {}

    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False))

    def _get_val(label: str, lang="Japanese"):
        block = {canon(k): v for k, v in data.items()}.get(canon(label), {})
        if not isinstance(block, dict):
            return ""
        val = block.get(lang, "")
        if isinstance(val, str) and val.strip().lower() in [canon(label), label.lower()]:
            return ""
        return str(val).strip()

    def _get_list(label: str, lang="Japanese"):
        block = {canon(k): v for k, v in data.items()}.get(canon(label), {})
        v = block.get(lang, []) if isinstance(block, dict) else []
        if isinstance(v, list):
            return [x for x in v if x and canon(x) != canon(label)][:6]
        elif isinstance(v, str) and v and canon(v) != canon(label):
            return [v]
        return []

    load_path = output_path_local if os.path.exists(output_path_local) else excel_path_local
    wb = openpyxl.load_workbook(load_path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    cell_mapping = {
        "User name (child's name)": "I4",
        "Parent's name": "I5",
        "Disability welfare service recipient certificate number": "I6",
        "Community consultation support recipient certificate number": "I7",
        "Plan Creation Date": "I9",
        "Disability support category": "AD4",
        "Relationship to the person": "AD5",
        "Maximum user fee": "AD6",
        "Daycare recipient card number": "AD7",
        "Monitoring date": "AD9",
        "Consultation support business name": "AY4",
        "Planner": "AY6",
        "User consent signature field": "AY9",
        "Comprehensive assistance policy": "A12",
        "Overall situation": "AF12",
    }

    for label, addr in cell_mapping.items():
        val = _get_val(label, "Japanese")
        if val:
            target = resolve_target_cell(ws, addr)
            ws[target] = val

    table_fields = {
        "Support goal (Max 6)": "B16",
        "Achievement time (Max 6)": "I16",
        "Service availability (Max 6)": "L16",
        "Personal impressions and satisfaction (Max 6)": "T16",
        "Degree of achievement of support goals (Max 6)": "AB16",
        "Future challenges and solutions (Max 6)": "AJ16",
        "Other points to note (Max 6)": "BD16",
    }

    for label, start in table_fields.items():
        col = ''.join(filter(str.isalpha, start))
        row0 = int(''.join(filter(str.isdigit, start)))
        items = _get_list(label, "Japanese")
        for i, item in enumerate(items):
            addr = f"{col}{row0 + i}"
            target = resolve_target_cell(ws, addr)
            ws[target] = item

    wb.save(output_path_local)

def run_sheet_keikaku():
    API_KEY_LOCAL = os.getenv("OPENAI_API_KEY", "REPLACE_ME")
    client_local = OpenAI(api_key=API_KEY_LOCAL)

    transcript_path_local = r"C:\Users\hp\Downloads\music\test.txt"
    excel_path_local      = r"D:\Freelancer\OpenAI\Test files\Test-Jap\æ§_å¼_8ã__ã_µã_¼ã__ã_¹ç__å_©ç_¨è¨_ç_»ã_»é__å®³å__æ_¯æ_´å_©ç_¨è¨_ç_»ï¼_Excelå½¢å¼_ï¼_46KBï¼_.xlsx"
    output_path_local     = r"D:\Freelancer\OpenAI\Test files\Test-Jap\Output\æ§_å¼_8ã__ã_µã_¼ã__ã_¹ç__å_©ç_¨è¨_ç_»ã_»é__å®³å__æ_¯æ_´å_©ç_¨è¨_ç_»ï¼_Excelå½¢å¼_ï¼_46KBï¼_.xlsx"
    sheet_name      = "計画"

    os.makedirs(os.path.dirname(output_path_local) or ".", exist_ok=True)

    with open(transcript_path_local, "r", encoding="utf-8") as f:
        transcript_local = f.read()

    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.
If Any field neeed direct values like name , numbers, date etc so try to give direct values without extra words.

Below Data belong to Service use plan/Support use plan for children with disabilities:
    1. User name (child's name)
    2.Parent's name
    3. Disability welfare service recipient certificate number
    4. Community consultation support recipient certificate number
    5. Plan Creation Date
    6. Disability support category
    7. Maximum user fee
    8. Daycare recipient card number
    9. Monitoring date(Start)
    10. Consultation support business name
    11. Planner
    12. User consent signature field
    13.The user and their family's wishes regarding their life (desired life)                            
    14.Comprehensive assistance policy
    15.long term goal
    16.short term goals

    Priority:
    17.Issues to be resolved (the individual's needs) (Max 6)                          
    18.Achievement time (Max 6)              
    19.Support goal (Max 6)                                
    20.Welfare services, etc:
        1. Type, content, and quantity (frequency and time) Max 6?
        2. Provider name (person in charge/telephone) Max 6 ?
    21.The individual's role in resolving the issue (Max 6)                                                            
    22.Evaluation period            (Max 6)                
    23.Other points to note        (Max 6)                                        

Return the result in JSON with this structure for each field:
"FieldName": {{
    "Japanese": "...",
    "English": "...",
}}

Transcript:
{transcript_local}
"""

    resp = client_local.chat.completions.create(
        model="gpt-4.1",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0
    )
    raw = resp.choices[0].message.content or ""
    data = safe_json_loads(raw)

    if not data:
        resp_retry = client_local.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
                {"role": "user", "content": prompt},
            ],
            temperature=0
        )
        raw = resp_retry.choices[0].message.content or ""
        data = safe_json_loads(raw)

    if not isinstance(data, dict):
        data = {}

    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False))

    data_canon = {canon(k): v for k, v in data.items()} if isinstance(data, dict) else {}

    def _get_val(label: str, lang="Japanese"):
        block = data_canon.get(canon(label), {})
        return "" if not isinstance(block, dict) else str(block.get(lang, "") or "")

    def _get_list(label: str, lang="Japanese"):
        block = data_canon.get(canon(label), {})
        v = block.get(lang, []) if isinstance(block, dict) else []
        if isinstance(v, list):
            return [str(x) for x in v][:6]
        return [str(v)] if v else []

    load_path = output_path_local if os.path.exists(output_path_local) else excel_path_local
    wb = openpyxl.load_workbook(load_path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    cell_mapping = {
        "User name (child's name)": "I4",
        "Parent's name": "I5",
        "Disability welfare service recipient certificate number": "I6",
        "Community consultation support recipient certificate number": "I7",
        "Plan Creation Date": "I9",
        "Disability support category": "AD4",
        "Relationship to the person": "AD5",
        "Maximum user fee": "AD6",
        "Daycare recipient card number": "AD7",
        "Monitoring date(Start)": "AD9",
        "Consultation support business name": "AY4",
        "Planner": "AY6",
        "User consent signature field": "AY9",
        "The user and their family's wishes regarding their life (desired life)": "I11",
        "Comprehensive assistance policy": "I12",
        "Long term goal": "I13",
        "Short term goals": "I14",
    }

    for label, addr in cell_mapping.items():
        target = resolve_target_cell(ws, addr)
        ws[target] = _get_val(label, "Japanese")

    table_fields = {
        "Issues to be resolved (the individual's needs)": "B18",
        "Support goal": "K18",
        "Achievement time": "T18",
        "Welfare services - type, content, and quantity (frequency and time)": "X18",
        "Welfare services - provider name (person in charge/telephone)": "AG18",
        "The individual's role in resolving the issue": "AM18",
        "Evaluation period": "AV18",
        "Other points to note": "AZ18",
    }

    for label, start in table_fields.items():
        col = ''.join(filter(str.isalpha, start))
        row0 = int(''.join(filter(str.isdigit, start)))
        for i, item in enumerate(_get_list(label, "Japanese")):
            addr = f"{col}{row0 + i}"
            target = resolve_target_cell(ws, addr)
            ws[target] = item

    wb.save(output_path_local)

def run_sheet_besshi1():
    API_KEY_LOCAL = os.getenv("OPENAI_API_KEY", "REPLACE_ME")
    client_local = OpenAI(api_key=API_KEY_LOCAL)

    transcript_path_local = r"C:\Users\hp\Downloads\test.txt"
    excel_path_local      = r"D:\Freelancer\OpenAI\Test files\Test-Jap\æ§_å¼_2ã__3ã__ã_¢ã_»ã_¹ã_¡ã_³ã__ç¥¨ï¼_è¨ªå__ç¥¨å_¼ç__æ´»æ_¯æ_´ã_¢ã_»ã_¹ã_¡ã_³ã__ç¥¨ï¼_ï¼_Excelå½¢å¼_ï¼_44KBï¼_.xlsx"
    output_path_local     = r"D:\Freelancer\OpenAI\Test files\Test-Jap\Output\æ§_å¼_2ã__3ã__ã_¢ã_»ã_¹ã_¡ã_³ã__ç¥¨ï¼_è¨ªå__ç¥¨å_¼ç__æ´»æ_¯æ_´ã_¢ã_»ã_¹ã_¡ã_³ã__ç¥¨ï¼_ï¼_Excelå½¢å¼_ï¼_44KBï¼_.xlsx"
    sheet_name      = "別紙１"

    os.makedirs(os.path.dirname(output_path_local) or ".", exist_ok=True)

    with open(transcript_path_local, "r", encoding="utf-8") as f:
        transcript_local = f.read()

    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.
If any field needs direct values like names, numbers, dates etc then give only the value without extra words.
Below all fields/data belong to Current status of applicant (basic information) Sheet and Make Sure if Output is avail genrate that:

 -Creation date                            
 -Consultation support business name    
 -Planner                                    

 1. Overview (support process, current situation, issues, etc.)(Must Answer)

- Full name
- date of birth
- Age
- Address [Owned home, Rented home, Group/Care home, Residential facility, Medical institution, Other ()]
- Name of disorder or disease
- Disability level classification
- sex
- telephone number

 - Family composition *Please include age, occupation, main caregiver, etc.

 - Social relationship diagram *Institutions and people who have a relationship with the individual (roles)

 - Life history *including medical history

 - Medical status *Medical department, frequency, attending physician, disease name, medication status, etc.

 - The person's main complaint (intentions and wishes)

 - Family's main complaint (intentions and wishes)

 3:Public support (disability welfare services, nursing care insurance, etc.):
    -Name
    -Provider
    -Support details
    -Frequency
    -Remarks

 4:Other Support:
    -Name
    -Provider
    -Support details
    -Frequency
    -Remarks

Return the result in JSON with this structure:
{{
  "FieldName": {{
    "Japanese": "...",
    "English": "..."
  }}
}}

Transcript:
{transcript_local}
"""

    resp = client_local.chat.completions.create(
        model="gpt-4.1-mini-2025-04-14",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0
    )

    raw = resp.choices[0].message.content or ""
    data = safe_json_loads(raw)

    if not data:
        resp_retry = client_local.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
                {"role": "user", "content": prompt},
            ],
            temperature=0
        )
        raw = resp_retry.choices[0].message.content or ""
        data = safe_json_loads(raw)

    if not isinstance(data, dict) or not data:
        data = {}

    print(json.dumps({"sheet": sheet_name, "data": data}, ensure_ascii=False))

    data_canon = {canon(k): v for k, v in data.items()}

    def _get_val(label: str, lang="Japanese"):
        block = data_canon.get(canon(label), {})
        if not isinstance(block, dict):
            return ""
        return str(block.get(lang, "") or "").strip()

    load_path = output_path_local if os.path.exists(output_path_local) else excel_path_local
    wb = openpyxl.load_workbook(load_path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    cell_mapping = {
        "Creation date": "I14",
        "Consultation support business name": "AD4",
        "Planner": "AY4",
        "Overview (support process, current situation, issues, etc.)(Must Answer)": "A6",
        "full name": "I8",
        "date of birth": "AD8",
        "Age": "AY8",
        "Address": "I10",
        "Name of disorder or disease": "I12",
        "Disability level classification": "AI12",
        "sex": "BG12",
        "telephone number": "AY10",
        "Family composition": "A14",
        "Social relationship diagram": "AG14",
        "Life history": "A16",
        "Medical status": "AQ16",
        "The person's main complaint": "A18",
        "Family's main complaint": "AG18",
        "Public support Name": "E21",
        "Public support Provider": "S21",
        "Public support Support details": "AG21",
        "Public support frequency": "AU21",
        "Public support remarks": "BB21",
        "Other support Name": "E22",
        "Other support Provider": "S22",
        "Other support Support details": "AG22",
        "Other support frequency": "AU22",
        "Other support remarks": "BB22",
    }

    for label, cell_ref in cell_mapping.items():
        actual_cell = resolve_target_cell(ws, cell_ref)
        val = _get_val(label, "Japanese")
        ws[actual_cell] = val

    wb.save(output_path_local)


def run_sheet_keikaku_an():
    from openai import OpenAI as _OpenAI_keikaku_an
    import json as _json_keikaku_an, os as _os_keikaku_an, re as _re_keikaku_an, openpyxl as _openpyxl_keikaku_an, warnings as _warnings_keikaku_an

    _warnings_keikaku_an.filterwarnings("ignore", category=UserWarning, module="openpyxl")

    _API_KEY = _os_keikaku_an.getenv("OPENAI_API_KEY", "REPLACE_ME")
    if _API_KEY == "REPLACE_ME":
        _API_KEY = "sk-..."

    transcript_path = r"C:\Users\hp\Downloads\music\test.txt"
    excel_path      = r"D:\Freelancer\OpenAI\Test files\Test-Jap\æ§_å¼_4ã__ã_µã_¼ã__ã_¹ç__å_©ç_¨è¨_ç_»æ¡_ã_»é__å®³å__æ_¯æ_´å_©ç_¨è¨_ç_»æ¡_ï¼_Excelå½¢å¼_ï¼_45KBï¼_.xlsx"
    output_path     = r"D:\Freelancer\OpenAI\Test files\Test-Jap\Output\æ§_å¼_4ã__ã_µã_¼ã__ã_¹ç__å_©ç_¨è¨_ç_»æ¡_ã_»é__å®³å__æ_¯æ_´å_©ç_¨è¨_ç_»æ¡_ï¼_Excelå½¢å¼_ï¼_45KBï¼_.xlsx"
    sheet_name      = "計画案"

    with open(transcript_path, "r", encoding="utf-8") as _f:
        transcript = _f.read()

    _client = _OpenAI_keikaku_an(api_key=_API_KEY)

    prompt = f"""
You are an expert assistant that extracts specific information from call transcripts related to welfare services for students with disabilities.
From the following transcript, if the information is available or can be reasonably inferred, fill it; otherwise leave empty.
If Any field neeed direct values like name , numbers, date etc so try to give direct values without extra words.

Below Data belong to サービス等利用計画案・障害児支援利用計画案\t:
    1. 利用者氏名（児童氏名）                            
    2.保護者氏名                            
    3. 障害福祉サービス受給者証番号
    4. 地域相談支援受給者証番号                    
    5. 計画案作成日            
    6. 障害支援区分    
    7. 本人との続柄    
    8. 通所受給者証番号                            
    9. モニタリング期間（開始年月）
    10. 相談支援事業者名
    11. 計画作成担当者
    12. 利用者同意署名欄                            

    13.利用者及びその家族の                            
    14.総合的な援助の方針
    15.長期目標
    16.短期目標

    優先順位:
    17."解決すべき課題（本人のニーズ）" (Max 6)                         
    18.支援目標    (Max 6)              
    19."達成 時期"    (Max 6)                                
    20.福祉サービス等:
        (i).種類・内容・量（頻度・時間）

    21."課題解決のための 本人の役割" (Max 6)                                                            
    22."評価 時期" (Max 6)                
    23.その他留意事項(Max 6)                                        

Return the result in JSON with this structure for each field:
"FieldName": {{
    "Japanese": "...",
    "English": "...",
}}

Transcript:
{transcript}
"""

    def _strip_fences(s: str) -> str:
        s = s.strip()
        s = _re_keikaku_an.sub(r"^```(?:json)?\s*", "", s)
        s = _re_keikaku_an.sub(r"\s*```$", "", s)
        return s.strip()

    def _safe_json_loads(s: str):
        s = _strip_fences(s)
        try:
            return _json_keikaku_an.loads(s)
        except _json_keikaku_an.JSONDecodeError:
            start, end = s.find("{"), s.rfind("}")
            if start != -1 and end != -1 and end > start:
                try:
                    return _json_keikaku_an.loads(s[start:end+1])
                except Exception:
                    pass
            return {}

    resp = _client.chat.completions.create(
        model="gpt-4.1",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0
    )
    raw = resp.choices[0].message.content or ""
    data = _safe_json_loads(raw)

    if not data:
        print("⚠️ JSON parse failed. Retrying once...")
        resp_retry = _client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
                {"role": "user", "content": prompt},
            ],
            temperature=0
        )
        raw = resp_retry.choices[0].message.content or ""
        data = _safe_json_loads(raw)

    if isinstance(data, dict):
        print("\n===== 🇯🇵 JAPANESE DATA =====")
        ja_dict = {k: v.get("Japanese", "") if isinstance(v, dict) else v for k, v in data.items()}
        print(_json_keikaku_an.dumps(ja_dict, ensure_ascii=False, indent=2))

        print("\n===== 🇬🇧 ENGLISH DATA =====")
        en_dict = {k: v.get("English", "") if isinstance(v, dict) else v for k, v in data.items()}
        print(_json_keikaku_an.dumps(en_dict, ensure_ascii=False, indent=2))
    else:
        print("⚠️ No valid JSON data to print.")
        data = {}

    def _canon(key: str) -> str:
        k = key.lower()
        k = k.replace("（", "(").replace("）", ")")
        k = _re_keikaku_an.sub(r"\s+", " ", k)
        k = _re_keikaku_an.sub(r"^[\d\.\)\s]+", "", k)
        return k.strip()

    data_canon = {_canon(k): v for k, v in data.items()} if isinstance(data, dict) else {}

    def _get_val(label: str, lang="Japanese"):
        block = data_canon.get(_canon(label), {})
        return "" if not isinstance(block, dict) else str(block.get(lang, "") or "")

    def _get_list(label: str, lang="Japanese"):
        block = data_canon.get(_canon(label), {})
        v = block.get(lang, []) if isinstance(block, dict) else []
        if isinstance(v, list):
            return [str(x) for x in v][:6]
        return [str(v)] if v else []

    load_path = output_path if _os_keikaku_an.path.exists(output_path) else excel_path
    wb = _openpyxl_keikaku_an.load_workbook(load_path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    cell_mapping = {
        "利用者氏名（児童氏名）": "I4",
        "保護者氏名": "I5",
        "障害福祉サービス受給者証番号": "I6",
        "地域相談支援受給者証番号": "I7",
        "計画案作成日": "I9",
        "障害支援区分": "AD4",
        "本人との続柄": "AD5",
        "通所受給者証番号": "AD7",
        "モニタリング期間（開始年月）": "AD9",
        "相談支援事業者名": "AY4",
        "計画作成担当者": "AY6",
        "利用者同意署名欄": "AY9",
        "利用者及びその家族の": "I11",
        "総合的な援助の方針": "I12",
        "長期目標": "I13",
        "短期目標": "I14",
    }

    for label, addr in cell_mapping.items():
        ws[addr] = _get_val(label, "Japanese")

    table_fields = {
        "解決すべき課題（本人のニーズ）": "B18",
        "支援目標": "K18",
        "達成 時期": "T18",
        "福祉サービス等": "X18",
        "課題解決のための 本人の役割": "AM18",
        "評価 時期": "AV18",
        "その他留意事項": "AZ18",
    }

    for label, start in table_fields.items():
        col = ''.join(filter(str.isalpha, start))
        row0 = int(''.join(filter(str.isdigit, start)))
        for i, item in enumerate(_get_list(label, "Japanese")):
            ws[f"{col}{row0 + i}"] = item

    wb.save(output_path)
    print(f"\n✅ Japanese data successfully written to sheet '{sheet_name}' in {output_path}")

# ======================= MAIN RUNNER ===========================
if __name__ == "__main__":
    # Preserve original execution order from both scripts
    # First: モニタ -> 計画 -> 別紙１
    run_sheet_monitor()
    run_sheet_keikaku()
    run_sheet_besshi1()
    run_sheet_keikaku_an()

    # Then: 1..8
    run_sheet1()
    run_sheet2()
    run_sheet3()
    run_sheet4()
    run_sheet5()
    run_sheet6()
    run_sheet7()
    run_sheet8()
