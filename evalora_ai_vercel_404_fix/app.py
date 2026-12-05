import os,re,json,io
from pathlib import Path
from fastapi import FastAPI,UploadFile,File,Form,HTTPException
import fitz,docx,gspread
from pptx import Presentation
from striprtf.striprtf import rtf_to_text
from google import genai
from google.genai import types
from google.oauth2.service_account import Credentials

app=FastAPI(title="Evalora AI")
SPREADSHEET_ID=os.getenv("SPREADSHEET_ID","1L8FuY_CFURGrRkWbEFAG_QsHTyF0oUJYfpCfNAl-sOw")
WORKSHEET=os.getenv("GOOGLE_WORKSHEET","Evaluations")
MODELS=["gemini-3.5-flash-lite"]  # Evalora uses only this model; no fallback models.
RATING_SCORES={"Outstanding":100,"Very Good":85,"Good":70,"Needs Improvement":40,"Incomplete":0}
RATED_QUESTIONS={"Ideation":5,"Design":5,"Build":4,"Demo":4}
BASE_HEADERS=["Name","Project ID","Project Name","Phase Type","Questions","AI Confidence Score","Feedback","Suggestions","Overall Score"]
EXTRA_HEADERS=["Model Name","Answer Accuracy (%)"]
HEADERS=BASE_HEADERS+EXTRA_HEADERS
PHASES={
    "Ideation":[
        "User and Context: How clearly has the student identified an everyday problem?",
        "Observation & Interviews: How well has the student observed the context and conducted interviews?",
        "Evidence & Quotes: How effectively has the student captured 3 evidence-based observations and 2 relevant quotes?",
        "How Might We (HMW): How clearly has the student framed the problem and created a relevant 'How Might We' question?",
        "Three Possible Solutions: How creatively and effectively has the student sketched 3 different solutions addressing the identified problem?",
        "Additional feedback: Provide constructive feedback on what stood out as good points and what needs to be improved."
    ],
    "Design":[
        "Research Plan & Participant Selection: Is the research goal clear? Has the student conducted quality interviews and used open-ended questions?",
        "Face-to-Face Interviews & Evidence: Are the notes relevant, anonymous, and based on real experiences? Are quality evidence-based observations provided? How relevant and meaningful are the quotes?",
        "AEIOU Context Observation: How well has the student documented Activities, Environment, Interactions, Objects, and Users to understand the situation? Are the notes specific and based on actual observations?",
        "Mind Map: Is the mind map properly developed? How would you rate the overall quality and completeness of the submission?",
        "Empathy: Are SAY, DO, THINK, and FEEL completed appropriately? Are direct statements and observed actions clearly separated from interpretations or hypotheses?",
        "Additional feedback: Provide constructive feedback on what stood out as good points and what needs to be improved."
    ],
    "Build":[
        "User Persona Clarity: How clearly has the student identified and described the target user, including their goals, needs, behaviors, and pain points?",
        "User Understanding & Empathy: How well does the persona reflect the user's real challenges, context, and experiences related to the selected problem statement?",
        "User Journey Mapping: How effectively has the student mapped the user's journey, including stages, actions, emotions, challenges, and pain points?",
        "Pain Point Identification: How well has the student identified meaningful pain points and opportunities for improvement throughout the user journey?",
        "Additional feedback: Provide constructive feedback on what stood out as good points and what needs to be improved."
    ],
    "Demo":[
        "Problem Reframing – HMW Statement: How effectively does the HMW statement reframe the selected problem statement?",
        "Brainstorming – Idea Generation: How creative, diverse, and relevant are the generated ideas in addressing the HMW statement?",
        "Idea Shortlisting: How logically and effectively has the team shortlisted the ideas?",
        "Final Idea Selection – Justification: How convincingly does the team justify its final idea selection based on feasibility, user impact, innovation, and evaluation results?",
        "Additional feedback: Provide constructive feedback on what stood out as good points and what needs to be improved."
    ]
}

def extract_document(filename,data):
 ext=Path(filename or '').suffix.lower()
 if ext in ['.txt','.md','.csv']: text=data.decode('utf-8-sig',errors='replace')
 elif ext=='.pdf':
  with fitz.open(stream=data,filetype='pdf') as pdf: text='\n'.join(p.get_text() for p in pdf)
 elif ext=='.docx':
  d=docx.Document(io.BytesIO(data)); parts=[p.text for p in d.paragraphs]
  for t in d.tables:
   for row in t.rows: parts.append(' | '.join(c.text for c in row.cells))
  text='\n'.join(parts)
 elif ext=='.pptx':
  prs=Presentation(io.BytesIO(data)); slides=[]
  for n,s in enumerate(prs.slides,1):
   parts=[f'Slide {n}']
   for sh in s.shapes:
    if getattr(sh,'has_text_frame',False) and sh.text.strip(): parts.append(sh.text.strip())
    if getattr(sh,'has_table',False):
     for row in sh.table.rows: parts.append(' | '.join(c.text for c in row.cells))
   try:
    if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip(): parts.append('Speaker notes: '+s.notes_slide.notes_text_frame.text)
   except Exception: pass
   slides.append('\n'.join(parts))
  text='\n\n'.join(slides)
 elif ext=='.rtf': text=rtf_to_text(data.decode('utf-8',errors='replace'))
 else: raise ValueError('Supported files: TXT, PDF, DOCX, PPTX, RTF, MD, CSV. Convert legacy DOC/PPT files first.')
 if not text.strip(): raise ValueError('No readable text found. Scanned PDFs or image-only slides require OCR.')
 return text.strip()[:50000]

def parse_json(s):
 s=re.sub(r'^```(?:json)?\s*|\s*```$','',(s or '').strip(),flags=re.I)
 try: v=json.loads(s)
 except json.JSONDecodeError:
  m=re.search(r'\{.*\}',s,re.S)
  if not m: raise ValueError('Gemini returned invalid JSON.')
  v=json.loads(m.group())
 if not isinstance(v,dict): raise ValueError('Gemini response must be a JSON object.')
 return v

def normalize_rating(v):
 v=str(v or '').strip().lower()
 for phrase,rating in [('needs improvement','Needs Improvement'),('outstanding','Outstanding'),('very good','Very Good'),('incomplete','Incomplete'),('good','Good')]:
  if re.search(r'\b'+re.escape(phrase)+r'\b',v): return rating
 return 'Incomplete'

def normalize_answers(raw, questions, phase):
    """Normalize phase answers; only the configured first N questions are rated."""
    rated_count = RATED_QUESTIONS[phase]
    lookup = {}
    raw_items = raw if isinstance(raw, list) else []
    for item in raw_items:
        if isinstance(item, dict) and str(item.get("question", "")).strip():
            lookup[str(item["question"]).strip()] = item.get("answer", item.get("rating", ""))

    out = []
    for index, question in enumerate(questions):
        answer = lookup.get(question, "")
        # If Gemini slightly changes a question label, use its answer by position.
        if not answer and index < len(raw_items) and isinstance(raw_items[index], dict):
            answer = raw_items[index].get("answer", raw_items[index].get("rating", ""))
        if index < rated_count:
            answer = normalize_rating(answer)
            item = {"question": question, "answer": answer,
                    "rating_score": RATING_SCORES[answer]}
        else:
            answer = str(answer or "").strip() or "No additional feedback provided."
            item = {"question": question, "answer": answer}
        out.append(item)
    return out

def add_rating_scores_to_report(report):
 """Ensure report question ratings include their numeric rating scores."""
 if not report:
  return report
 pattern=r'(\*\*Rating:\*\*\s*)(Outstanding|Very Good|Needs Improvement|Incomplete|Good)(?!\s*\n\s*\*\*Rating Score:\*\*)'
 def replace(match):
  rating=match.group(2)
  return f'{match.group(1)}{rating}\n\n**Rating Score:** {RATING_SCORES[rating]}/100'
 return re.sub(pattern,replace,report)

def get_phase_ratings(report):
 """Extract display-ready question ratings from the saved evaluation report."""
 report=add_rating_scores_to_report(report or '')
 pattern=r'### Q(\d+):\s*(.*?)\n\n\*\*Rating:\*\*\s*(Outstanding|Very Good|Needs Improvement|Incomplete|Good)'
 items=[]
 for number,question,rating in re.findall(pattern,report):
  items.append({'question_number':int(number),'question':question.strip(),'rating':rating,'rating_score':RATING_SCORES[rating]})
 return items

def normalize_compliance(raw):
 if not isinstance(raw,list): return []
 valid={'satisfied':'Satisfied','partially satisfied':'Partially Satisfied','not satisfied':'Not Satisfied','not applicable':'Not Applicable'}; out=[]
 for x in raw:
  if not isinstance(x,dict): continue
  req=str(x.get('requirement','')).strip()
  if req: out.append({'requirement':req,'status':valid.get(str(x.get('status','')).strip().lower(),'Not Satisfied'),'evidence':str(x.get('evidence','')).strip() or 'No supporting evidence identified.','gap':str(x.get('gap','')).strip() or 'No additional gap explanation provided.'})
 return out

def create_prompt(name, project_id, project_name, phase, guidelines="", submission="", sample_reference=""):
    questions = PHASES[phase]
    rated_count = RATED_QUESTIONS[phase]
    question_text = "\n".join(f"Q{i}: {question}" for i, question in enumerate(questions, 1))

    if phase == "Ideation":
        guideline_section = guidelines[:20000] if guidelines.strip() else "No readable guideline text was supplied."
        sample_section = sample_reference[:15000] if sample_reference.strip() else "No separate sample project PPT was supplied. Do not infer mandatory requirements from a missing sample."
        phase_scope = '''PHASE SCOPE — IDEATION ONLY:
The official guideline document and sample project PPT apply ONLY to Ideation. Official guidelines define explicit mandatory requirements. The sample PPT is illustrative only; its topic, domain, title, technology, features, and solution are NOT mandatory. Evaluate the student's own work and do not penalize a different topic. Extract compliance requirements only from explicit official guideline requirements, never from illustrative sample content.'''
        compliance_instructions = '''GUIDELINE COMPLIANCE:
Extract each distinct actionable requirement explicitly stated in the official Ideation guidelines. Do not convert sample PPT content into requirements. Check the student submission for semantic evidence; equivalent wording counts. For each requirement return status exactly one of Satisfied, Partially Satisfied, Not Satisfied, Not Applicable, plus evidence and gap/improvement. Missing evidence is Not Satisfied, not Not Applicable. Do not invent statistics, tests, page numbers, or citations. If no explicit requirements can be extracted, return an empty array and mention the limitation in feedback.'''
    else:
        guideline_section = "NOT APPLICABLE. Ideation guidelines must not influence this phase."
        sample_section = "NOT APPLICABLE. The Ideation sample PPT must not influence this phase."
        phase_scope = f"PHASE SCOPE — {phase.upper()}: Evaluate only the student's actual submission against the {phase} questions below. Do not use Ideation guidelines or sample PPT to rate this phase."
        compliance_instructions = 'Return "guideline_compliance": [] for this phase.'

    rating_questions = "\n".join(f"Q{i}: {questions[i-1]}" for i in range(1, rated_count + 1))
    feedback_question = questions[-1]
    example_answers = []
    for i, question in enumerate(questions, 1):
        example_answers.append({"question": question, "answer": "Good" if i <= rated_count else "Constructive, evidence-based feedback."})
    output_example = {
        "phase_answers": example_answers,
        "ai_confidence_score": 80,
        "answer_accuracy": 90,
        "feedback": "Evidence-based overall feedback.",
        "suggestions": "Specific actionable suggestions.",
        "guideline_compliance": []
    }

    return f'''You are Evalora AI, an evidence-based project evaluator. Compare meaning and evidence, not literal wording. Never invent evidence.

STUDENT DETAILS: Name={name}; Project ID={project_id}; Project={project_name}; Phase={phase}

PHASE QUESTIONS:
{question_text}

{phase_scope}

OFFICIAL GUIDELINES INPUT:
{guideline_section}

SAMPLE PROJECT PPT / REFERENCE INPUT:
{sample_section}

STUDENT SUBMISSION:
{submission[:30000]}

RATING INSTRUCTIONS:
Evaluate exactly the first {rated_count} questions as independent ratings. The final question is written feedback only and MUST NOT receive a rating or numeric score.
For each rated question, judge only evidence relevant to that question. Internally identify supporting evidence and important missing evidence before choosing a rating. Apply these fixed thresholds consistently:
- Outstanding: all key elements are explicitly evidenced with specific details and no material gap.
- Very Good: most key elements are evidenced with only minor gaps.
- Good: the core element is present but meaningful details or evidence are missing.
- Needs Improvement: major evidence or key elements are missing.
- Incomplete: the answer/section is absent, unreadable, or not assessable.
Do not upgrade ratings based on generic claims. If evidence is ambiguous, choose the lower rating clearly supported. Do not change ratings merely to create score variation.
Return only these exact rating labels: Outstanding, Very Good, Good, Needs Improvement, Incomplete.
The final question ({feedback_question}) must contain constructive written feedback, not a rating label.
Provide specific actionable suggestions grounded in the student's submission.
ai_confidence_score is 0-100 confidence in readability and completeness of the student evidence. answer_accuracy is a separate conservative AI-estimated 0-100 assessment of how accurately ratings, feedback, and suggestions reflect the submission; it is not independently verified ground truth. Do not calculate or return overall score; the application calculates the average of the {rated_count} rated questions.
Rating mapping: Outstanding=100, Very Good=85, Good=70, Needs Improvement=40, Incomplete=0.

{compliance_instructions}

Return valid JSON only, without markdown fences, following this exact structure. Example values are structural only; generate actual answers from the documents:
{json.dumps(output_example, ensure_ascii=False)}'''

def call_gemini(prompt):
 # Use Gemini 3.5 Flash-Lite only. Limit output size to reduce latency and
 # keep the request comfortably within the configured Vercel function duration.
 key = os.getenv('GEMINI_API_KEY')
 if not key:
  raise ValueError('GEMINI_API_KEY is missing from Vercel Environment Variables.')
 model = 'gemini-3.5-flash-lite'
 try:
  client = genai.Client(api_key=key, http_options=types.HttpOptions(timeout=180000))
  res = client.models.generate_content(
   model=model,
   contents=prompt,
   config=types.GenerateContentConfig(
    response_mime_type='application/json',
    temperature=0,
    max_output_tokens=4096,
   ),
  )
  if not res.text:
   raise ValueError('Gemini returned an empty response. Please retry once.')
  return parse_json(res.text), model
 except Exception as e:
  # Return a readable backend error rather than silently switching models.
  raise RuntimeError(f'{model} evaluation failed: {str(e)[:700]}') from e

def connect_sheets():
 """Connect to the evaluations worksheet and enforce the A:K schema.

 Existing rows are retained. When headers have changed or been reordered,
 known columns are migrated by header name before the standard header row is
 written. Unknown/missing columns are left blank rather than mislabelled.
 """
 raw=os.getenv('GOOGLE_SERVICE_ACCOUNT_JSON')
 if not raw:
  raise ValueError('GOOGLE_SERVICE_ACCOUNT_JSON is missing from Vercel Environment Variables.')
 creds=Credentials.from_service_account_info(
  json.loads(raw),
  scopes=['https://www.googleapis.com/auth/spreadsheets','https://www.googleapis.com/auth/drive']
 )
 book=gspread.authorize(creds).open_by_key(SPREADSHEET_ID)
 try:
  ws=book.worksheet(WORKSHEET)
 except gspread.WorksheetNotFound:
  ws=book.add_worksheet(title=WORKSHEET,rows=1000,cols=len(HEADERS))
  ws.update(range_name='A1:K1',values=[HEADERS],value_input_option='RAW')
  return ws

 old_values=ws.get_all_values()
 old_headers=old_values[0] if old_values else []

 def header_key(value):
  return re.sub(r'[^a-z0-9]+','',str(value or '').strip().lower())

 # Match columns by normalized header text, so spacing/case differences and
 # reordered columns do not cause the old values to be assigned to wrong fields.
 old_index={}
 for index, header in enumerate(old_headers):
  key=header_key(header)
  if key and key not in old_index:
   old_index[key]=index

 expected_keys=[header_key(h) for h in HEADERS]
 headers_match=(len(old_headers)>=len(HEADERS) and
                [header_key(h) for h in old_headers[:len(HEADERS)]]==expected_keys)

 if not headers_match:
  migrated=[HEADERS]
  for old_row in old_values[1:]:
   new_row=[]
   for key in expected_keys:
    old_col=old_index.get(key)
    new_row.append(old_row[old_col] if old_col is not None and old_col<len(old_row) else '')
   migrated.append(new_row)
  # Ensure the worksheet has enough rows/columns before rewriting A:K.
  required_rows=max(ws.row_count,len(migrated),2)
  if ws.row_count != required_rows or ws.col_count != len(HEADERS):
   ws.resize(rows=required_rows,cols=len(HEADERS))
  ws.update(range_name=f'A1:K{len(migrated)}',values=migrated,value_input_option='RAW')
 else:
  # Remove any obsolete columns after K while retaining the existing rows.
  if ws.col_count != len(HEADERS):
   ws.resize(cols=len(HEADERS))
  ws.update(range_name='A1:K1',values=[HEADERS],value_input_option='RAW')
 return ws

def append_to_google_sheet(row):
 if len(row)!=len(HEADERS): raise ValueError(f'Google Sheets expects exactly {len(HEADERS)} columns (A:K).')
 ws=connect_sheets()
 ws.append_row(row,value_input_option='RAW')

def compliance_report(items, phase="Ideation"):
 lines=['### Guideline vs Student Submission','','Assessment compares meaning and evidence, not literal text matching.','']
 if phase != "Ideation":
  return '\n'.join(lines+['**Not evaluated for this phase. The guideline document and sample project PPT are used only for Ideation.**'])
 if not items: return '\n'.join(lines+['**Compliance assessment unavailable.** No usable requirement-level results were returned.'])
 labels={'Satisfied':'SATISFIED','Partially Satisfied':'PARTIALLY SATISFIED','Not Satisfied':'NOT SATISFIED','Not Applicable':'NOT APPLICABLE'}; counts={k:0 for k in labels}
 for i,x in enumerate(items,1):
  s=x['status']; counts[s]+=1; lines += [f"#### Requirement {i}: {x['requirement']}",'',f"**Status:** {labels[s]}",'',f"**Student Evidence:** {x['evidence']}",'',f"**Gap / Improvement:** {x['gap']}",'','---','']
 applicable=len(items)-counts['Not Applicable']; lines += ['### Compliance Summary','',f'- Total requirements identified: {len(items)}',f"- Satisfied: {counts['Satisfied']}",f"- Partially Satisfied: {counts['Partially Satisfied']}",f"- Not Satisfied: {counts['Not Satisfied']}",f"- Not Applicable: {counts['Not Applicable']}"]
 lines += [f"- Fully satisfied applicable requirements: {round(counts['Satisfied']/applicable*100,2)}%" if applicable else '- No applicable requirements available for percentage calculation.','', 'This percentage is not the overall project score.']
 return '\n'.join(lines)

@app.get('/api/health')
def health(): return {'ok':True,'service':'Evalora AI','models':MODELS}
@app.get('/api/phases')
def phases(): return {'phases':list(PHASES),'questions':PHASES}
@app.post('/api/evaluate')
async def evaluate(
 name: str = Form(...),
 project_id: str = Form(...),
 project_name: str = Form(...),
 phase: str = Form(...),
 guideline_file: UploadFile | None = File(None),
 submission_file: UploadFile = File(...),
 sample_file: UploadFile | None = File(None),
):
 if phase not in PHASES:
  raise HTTPException(400, 'Select a valid phase.')
 try:
  sd = await submission_file.read()
  if len(sd) > 8 * 1024 * 1024:
   raise HTTPException(413, 'The student submission must be 8 MB or smaller.')
  submission = extract_document(submission_file.filename, sd)

  # Guidelines and sample reference are used in Ideation only.
  guidelines = ""
  sample_text = ""
  if phase == "Ideation":
   if guideline_file is None or not guideline_file.filename:
    raise HTTPException(400, 'Upload the official evaluation guideline for the Ideation phase.')
   gd = await guideline_file.read()
   if len(gd) > 8 * 1024 * 1024:
    raise HTTPException(413, 'The Ideation guideline file must be 8 MB or smaller.')
   guidelines = extract_document(guideline_file.filename, gd)
   if sample_file is not None and sample_file.filename:
    smd = await sample_file.read()
    if len(smd) > 8 * 1024 * 1024:
     raise HTTPException(413, 'The sample project PPT must be 8 MB or smaller.')
    sample_text = extract_document(sample_file.filename, smd)
  else:
   # Intentionally do not read, extract, or send the Ideation guideline/sample content
   # to Gemini for Design, Build, or Demo evaluations.
   guidelines = ""
   sample_text = ""

  # IMPORTANT: Always run a fresh Gemini evaluation for every submission,
  # including when the same document was submitted earlier. Each result gets
  # its own new row in Google Sheets; no old score is reused.
  result, model = call_gemini(create_prompt(name, project_id, project_name, phase, guidelines, submission, sample_text))
  rated_count = RATED_QUESTIONS[phase]
  answers = normalize_answers(result.get('phase_answers', []), PHASES[phase], phase)
  compliance = normalize_compliance(result.get('guideline_compliance', [])) if phase == 'Ideation' else []
  score = round(sum(x['rating_score'] for x in answers[:rated_count]) / rated_count, 2)
  try:
   confidence = float(result.get('ai_confidence_score', 0))
  except (ValueError, TypeError):
   confidence = 0
  confidence = max(0, min(100, confidence))
  try:
   answer_accuracy = round(max(0, min(100, float(result.get('answer_accuracy')))), 2)
  except (ValueError, TypeError):
   answer_accuracy = ''
  feedback = str(result.get('feedback', '')).strip() or 'No overall feedback provided.'
  suggestions = str(result.get('suggestions', '')).strip() or 'No suggestions provided.'
  questions = '\n\n'.join(
   (f"Q{i}: {x['question']}\nRating: {x['answer']} | Rating Score: {x['rating_score']}/100"
    if i <= rated_count else f"Q{i}: {x['question']}\nFeedback: {x['answer']}")
   for i, x in enumerate(answers, 1)
  )
  lines = ['# Evaluation Results', '', f'**Student:** {name}', f'**Project ID:** {project_id}', f'**Project:** {project_name}', f'**Phase:** {phase}', '', '## Overall Score: ' + str(score) + '/100', '', f'**AI Confidence:** {confidence}/100', '', '## Phase Ratings', '']
  for i, x in enumerate(answers[:rated_count], 1):
   lines += [f"### Q{i}: {x['question']}", '', f"**Rating:** {x['answer']}", '', f"**Rating Score:** {x['rating_score']}/100", '']
  lines += ['## Additional Feedback', '', answers[rated_count]['answer'], '', '## Overall Feedback', '', feedback, '', '## Suggestions', '', suggestions, '', compliance_report(compliance, phase)]
  report='\n'.join(lines)
  phase_ratings=[{'question_number':i,'question':x['question'],'rating':x['answer'],'rating_score':x['rating_score']} for i,x in enumerate(answers[:rated_count],1)]
  sheet_row=[name, project_id, project_name, phase, questions, confidence, feedback, suggestions, score, model, answer_accuracy]
  append_to_google_sheet(sheet_row)
  compliance_status = 'Ideation guideline compliance included.' if phase == 'Ideation' else 'Ideation guideline/sample PPT skipped for this phase.'
  return {'success': True, 'report': report, 'phase_ratings': phase_ratings, 'rating_score_mapping': RATING_SCORES, 'status': f'Fresh evaluation completed using {model}. Saved as a new row in Google Sheets. {compliance_status}', 'overall_score': score, 'confidence': confidence, 'model_used': model, 'sheet_saved': True, 'cache_hit': False}
 except HTTPException:
  raise
 except Exception as e:
  raise HTTPException(500, str(e)[:1200])
