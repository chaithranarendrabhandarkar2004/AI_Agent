import os
import re
from typing import List, Optional
from pydantic import BaseModel, Field
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from docx import Document
from docx.shared import Pt
from google import genai
from google.genai import types
from dotenv import load_dotenv

load_dotenv()

app = FastAPI(
    title="Autonomous Document Generation Agent API",
    description="An autonomous AI agent that plans, executes, and builds professional .docx reports.",
    version="1.0.0"
)

MODEL_ID = 'gemini-2.5-flash'
ai_client = None

def get_ai_client(api_key: Optional[str] = None):
    if api_key:
        return genai.Client(api_key=api_key)
    global ai_client
    if ai_client is None:
        env_key = os.environ.get("GEMINI_API_KEY")
        if not env_key:
            raise ValueError("GEMINI_API_KEY environment variable is not set. Please set it in a .env file or your environment.")
        ai_client = genai.Client(api_key=env_key)
    return ai_client

if os.environ.get("GEMINI_API_KEY"):
    try:
        get_ai_client()
    except Exception as e:
        print(f"Warning: Client initialization failed: {e}")


class AgentRequest(BaseModel):
    request: str = Field(..., description="The natural language request for the business document.")
    api_key: Optional[str] = Field(None, description="Optional Gemini API key overriding the server key.")

class TaskItem(BaseModel):
    task_id: int
    title: str
    description: str
    reasoning: str

class ExecutionPlan(BaseModel):
    document_title: str
    assumptions_made: List[str] = Field(description="Reasonable assumptions made to resolve ambiguity or missing info.")
    tasks: List[TaskItem] = Field(description="Sequential tasks required to build this document.")

class AgentResponse(BaseModel):
    status: str
    document_title: str
    assumptions: List[str]
    completed_tasks: List[str]
    download_url: str

def sanitize_filename(name: str) -> str:
    """Sanitizes document title to make it safe for Windows/Linux filesystems."""

    sanitized = re.sub(r'[^a-zA-Z0-9_\-\s]', '', name)
    sanitized = re.sub(r'\s+', '_', sanitized)
    sanitized = re.sub(r'_+', '_', sanitized)
    return sanitized.strip('_')

def create_professional_docx(title: str, sections: list) -> str:
    """Compiles generated sections into a styled .docx file."""
    doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)

    title_p = doc.add_paragraph()
    title_run = title_p.add_run(title)
    title_run.font.size = Pt(26)
    title_run.font.bold = True
    doc.add_paragraph("Generated Autonomously by AI Agent").paragraph_format.space_after = Pt(24)
    doc.add_page_break()

    for section in sections:
        h = doc.add_heading(level=1)
        h_run = h.add_run(section.get("heading", "Section"))
        h_run.font.name = 'Arial'
        h_run.font.size = Pt(16)
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(6)
        
        content = section.get("content", "")
        for paragraph in content.split('\n\n'):
            if paragraph.strip():
                p = doc.add_paragraph(paragraph.strip())
                p.paragraph_format.space_after = Pt(8)
                p.paragraph_format.line_spacing = 1.15

    os.makedirs("./output", exist_ok=True)
    safe_title = sanitize_filename(title)
    if not safe_title:
        safe_title = "document"
    filename = f"./output/{safe_title.lower()}.docx"
    doc.save(filename)
    return filename

class AutonomousAgent:
    def __init__(self, request: str, api_key: Optional[str] = None):
        self.request = request
        self.api_key = api_key
        self.plan: Optional[ExecutionPlan] = None
        self.compiled_sections = []

    def generate_plan(self) -> ExecutionPlan:
        """STAGE 1: Multi-Step Planning (Mandatory Engineering Improvement)"""
        prompt = f"""
        You are an expert project planner and business analyst. 
        Analyze the following user request and generate a sequential execution plan (a TODO list) 
        to build a comprehensive, highly professional Word document that addresses the request.
        If the request is ambiguous, lacks context, or has missing details, make realistic 
        assumptions and explicitly list them.
        
        User Request: "{self.request}"
        """
        client = get_ai_client(self.api_key)
        response = client.models.generate_content(
            model=MODEL_ID,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=ExecutionPlan,
                temperature=0.2,
            ),
        )
        self.plan = response.parsed
        return self.plan

    def execute_tasks(self):
        """STAGE 2: Sequential Step Execution with Context Chaining"""
        if not self.plan:
            raise ValueError("No execution plan available.")
            
        client = get_ai_client(self.api_key)
        for task in self.plan.tasks:
            previous_context = "\n".join([f"Heading: {s['heading']}\nContent Preview: {s['content'][:150]}..." for s in self.compiled_sections])
            
            exec_prompt = f"""
            You are an expert technical writer. We are generating a professional document titled: "{self.plan.document_title}".
            We are currently executing Task {task.task_id}: {task.title}
            Description: {task.description}
            
            Context written so far:
            {previous_context}
            
            Write the body content for this section. Do not include the heading in your text response. 
            Separate paragraphs with double newlines.
            """
            response = client.models.generate_content(
                model=MODEL_ID, contents=exec_prompt, config=types.GenerateContentConfig(temperature=0.5)
            )
            self.compiled_sections.append({"heading": task.title, "content": response.text.strip()})

    def run(self) -> str:
        self.generate_plan()
        self.execute_tasks()
        return create_professional_docx(self.plan.document_title, self.compiled_sections)

class SaveKeyRequest(BaseModel):
    api_key: str

@app.post("/api/save-key")
async def save_key(payload: SaveKeyRequest):
    try:
        with open(".env", "w", encoding="utf-8") as f:
            f.write(f'GEMINI_API_KEY="{payload.api_key}"\n')
        os.environ["GEMINI_API_KEY"] = payload.api_key
        global ai_client
        ai_client = None
        return {"status": "Success", "message": "API key saved to server .env successfully."}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to save API key to server: {e}")

@app.post("/agent", response_model=AgentResponse)
async def run_agent(payload: AgentRequest):
    try:
        get_ai_client(payload.api_key)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Gemini API client uninitialized. Error: {e}")
    try:
        agent = AutonomousAgent(request=payload.request, api_key=payload.api_key)
        file_path = agent.run()
        completed_titles = [f"{t.task_id}. {t.title}" for t in agent.plan.tasks]
        return AgentResponse(
            status="Success",
            document_title=agent.plan.document_title,
            assumptions=agent.plan.assumptions_made,
            completed_tasks=completed_titles,
            download_url=f"/download/{os.path.basename(file_path)}"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/", response_class=HTMLResponse)
async def serve_home():
    try:
        with open("./templates/index.html", "r", encoding="utf-8") as f:
            return HTMLResponse(content=f.read())
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="index.html not found")

@app.get("/api/key-status")
async def get_key_status():
    return {"is_set": bool(os.environ.get("GEMINI_API_KEY"))}

@app.get("/documents")
async def list_documents():
    os.makedirs("./output", exist_ok=True)
    files = []
    for f in os.listdir("./output"):
        if f.endswith(".docx"):
            path = os.path.join("./output", f)
            stat = os.stat(path)
            files.append({
                "filename": f,
                "size_kb": round(stat.st_size / 1024, 2),
                "created_at": stat.st_mtime
            })
    files.sort(key=lambda x: x["created_at"], reverse=True)
    return files

@app.get("/download/{filename}")
async def download_file(filename: str):
    safe_filename = os.path.basename(filename)
    file_path = os.path.join(".", "output", safe_filename)
    if os.path.exists(file_path):
        return FileResponse(path=file_path, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", filename=safe_filename)
    raise HTTPException(status_code=404, detail="File not found.")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=True)