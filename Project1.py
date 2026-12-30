import os
import time
from pathlib import Path
from pydantic import BaseModel #type: ignore
from dotenv import load_dotenv #type: ignore
from groq import Groq #type: ignore

load_dotenv()

my_api_key = os.getenv("GROQ_API_KEY")

if not my_api_key:
    raise ValueError("GROQ_API_KEY environment variable is not set.")

client = Groq(api_key=my_api_key)
model = "openai/gpt-oss-120b"


job_description='''# Job Description - Software Development Engineer (SDE)

**Company:** TechNova Solutions Pvt. Ltd.  
**Job Title:** Software Development Engineer (SDE)  
**Location:** Bangalore, India  
**Employment Type:** Full-Time

### About the Company
TechNova Solutions is a technology-driven company focused on developing scalable software applications, cloud-based platforms, and AI-powered solutions.

### Job Responsibilities
- Design, develop, test, and maintain software applications.
- Write clean, efficient, and reusable code.
- Work with data structures and algorithms to solve technical problems.
- Develop REST APIs and integrate backend services.
- Collaborate with frontend developers, designers, and testing teams.
- Debug applications and improve system performance.
- Participate in code reviews and technical discussions.

### Required Skills
- Strong knowledge of Java, Python, or C++.
- Good understanding of Data Structures and Algorithms.
- Knowledge of OOP concepts.
- Understanding of DBMS and SQL.
- Familiarity with HTML, CSS, and JavaScript.
- Knowledge of Git and GitHub.
- Problem-solving and analytical skills.

### Preferred Qualifications
- Bachelor's degree in Computer Science, IT, or a related field.
- Experience with Spring Boot or other backend frameworks.
- Basic understanding of cloud computing.
- Knowledge of REST APIs and software development Life cycle.

### Experience
Freshers and candidates with 0-2 years of experience can apply.

### Selection Process
1. Online Assessment (Coding and Aptitude).
2. Technical Interview.
3. Managerial Interview.
4. HR Interview.
'''



class JobD(BaseModel):
    role:str
    required_skills:list[str]
    preferred_skills:list[str]
    minimum_experience:float | None
    education:list[str]
    responsibilities:list[str]


jobd_schema=JobD.model_json_schema()


system_prompt=f'''You are an expert HR assistant.
Your job is to analyse the job description and extract structed 
information from them.

Return only valid json matching this schem:{jobd_schema}.

IMPORTANT:
Don't return the schema itself.
Don't return the fields like"properties","title" or "type".
Fill the schema with the actual information extracted from the Job Description.

If minimum experience is not mentioned,return null.
Do not invent information.
'''

user_prompt=f"""
Analyse the Following Job Description:{job_description}"""


message_system={
    "role":"system",
    "content":system_prompt
}

message_user={
    "role":"user",
    "content":user_prompt
}

response_format={
    "type":"json_object"
}

messages=[message_system,message_user]
response=client.chat.completions.create(model=model,messages=messages,response_format=response_format)
answer=response.choices[0].message.content
raw_json=answer


import json

job_data=json.loads(raw_json)

job=JobD(**job_data)
print(job.minimum_experience)
print(job.education)


class MatchResult(BaseModel):
    Score:float
    Details:dict

class Experience(BaseModel):
    company:str |None=None
    role:str |None=None
    duration:str | None=None
    description:str |None=None
    skills_used:list[str]=[]


class Resume(BaseModel):
    name:str |None=None
    email:str |None=None
    phone:str | None=None
    total_experience:float |None=None
    skills:list[str]=[]
    experience:list[Experience]=[]
    education:list[str]=[]
    projects:list[str]=[]
    certificate:list[str]=[]


resume_schema=Resume.model_json_schema()
def final_score(job, resume):

    match_schema = MatchResult.model_json_schema()

    system_prompt = f"""
    You are an expert HR recruiter.

    Compare the candidate resume with the job description.

    Evaluate:
    1. Required skills
    2. Preferred skills
    3. Work experience
    4. Education
    5. Projects
    6. Responsibilities

    Give a score between 0 and 100.

    Return only valid JSON matching this schema:
    {match_schema}

    Do not invent candidate information.
    Explain the score with clear reasons.
    """

    user_prompt = f"""
    Job Description:
    {job.model_dump_json(indent=2)}

    Candidate Resume:
    {resume.model_dump_json(indent=2)}
    """

    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": user_prompt}
    ]

    response = client.chat.completions.create(
        model=model,
        messages=messages,
        response_format={"type": "json_object"})

    raw_output = response.choices[0].message.content
    data = json.loads(raw_output)
    result = MatchResult(**data)

    return result


def parse_resume(resume_text):
    system_prompt=f"""You are expert resume parser.
    
    Extract informatino from the reusme based on its meaning,not only based on exact section headings.

    Different resumes may use different headings.

    For Example:
    -Experience
    -Professional Experience
    -Work History
    -Employment
    -Internships
    
    
    These may all conatin relevant experience.
    
    Skills may also appear in the skills section,work experience,internships or Projects.
    
    Return only  valid Json matching this schema:{resume_schema}

    Important rules:
    1.Don't invent information.
    2.If a value is not available ,return null or a list has no information,return an empty list.
    3.Include internships inside Experience.
    4.Extract Skills mentioned across the entire resume."""


    user_prompt=f"""Parse the following resume:{resume_text}"""

    message_system={
        "role":"system",
        "content":system_prompt
    }

    message_user={
        "role":"user",
        "content":user_prompt
    }


    messages=[message_system,message_user]
    response_format={
        "type":"json_object"
    }

    response=client.chat.completions.create(model=model,messages=messages,response_format=response_format)
    raw_output=response.choices[0].message.content
    data=json.loads(raw_output)
    resume=Resume(**data)
    return resume



from pypdf import PdfReader # type:ignore
from docx import Document #  type:ignore

def read_pdf(filepath):

    reader = PdfReader(filepath)
    text = ""
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text += page_text + "\n"

    return text


def read_docx(filepath):

    document=Document(filepath)
    text=""
    for paragraph in document.paragraphs:
        if paragraph.text.strip():
            text+=paragraph.text + "\n"


    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    text+=cell.text +"\n"

    return text


def read_resume(filepath):
    if filepath.suffix.lower()=='.pdf':
        return read_pdf(filepath)
    
    elif filepath.suffix.lower()=='.docx':
        return read_docx(filepath)
    else:
        return None


resumefolder = Path("resumes")
all_results = []

for file_path in resumefolder.iterdir():

    if file_path.suffix.lower() not in [".pdf", ".docx"]:
        continue

    print("\nProcessing:", file_path.name)

    resume_text = read_resume(file_path)
    parsed_resume = parse_resume(resume_text)

    time.sleep(5)

    result = final_score(job, parsed_resume)
    time.sleep(5)
    print("Score:", result.Score)

    all_results.append({
        "name": parsed_resume.name,
        "Score": result.Score,
        "Details": result.Details
    })


all_results.sort(
    key=lambda candidate: candidate["Score"],
    reverse=True)

top_2 = all_results[:2]
worst_2 = all_results[-2:]

print("\nTop 2 Candidates:-")

for candidate in top_2:
    print(candidate["name"], "->", candidate["Score"], "%")
    print(candidate["Details"])


print("\nWorst 2 Candidates:-")

for candidate in worst_2:
    print(candidate["name"], "->", candidate["Score"], "%")
    print(candidate["Details"])