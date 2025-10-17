import re
import logging
import time
from uuid import uuid4
import os
import shutil
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from contextlib import asynccontextmanager

from fastapi import FastAPI, status, UploadFile, File
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware
from langchain_ollama import ChatOllama, OllamaEmbeddings
from langchain_chroma import Chroma
from langchain_community.document_loaders import PyPDFLoader
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain.chains.combine_documents import create_stuff_documents_chain
from langchain.chains import create_retrieval_chain
from langchain_core.prompts import ChatPromptTemplate
from pydantic import BaseModel

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")


# Cleanup function to run at server startup
@asynccontextmanager
async def lifespan(app: FastAPI):
    files_to_delete = [
        "cv_summary.json",
        "job_description.txt",
        "generated_slides.pptx",
        "slides_content.txt",
    ]
    for fname in files_to_delete:
        try:
            if os.path.exists(fname):
                os.remove(fname)
        except Exception as e:
            logging.warning(f"Could not delete {fname}: {e}")

    if os.path.exists(DATA_FOLDER):
        for filename in os.listdir(DATA_FOLDER):
            file_path = os.path.join(DATA_FOLDER, filename)
            try:
                if os.path.isfile(file_path):
                    os.remove(file_path)
            except Exception as e:
                logging.warning(f"Could not delete {file_path}: {e}")
    yield  # Continue with app startup


app = FastAPI(lifespan=lifespan)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


llm = ChatOllama(model="llama3.2", temperature=0, base_url="http://ollama:11434")
embeddings = OllamaEmbeddings(model="mxbai-embed-large", base_url="http://ollama:11434")
vector_space = Chroma(
    collection_name="documents",
    embedding_function=embeddings,
)
DATA_FOLDER = "./data"
CHUNK_SIZE = 1000
CHUNK_OVERLAP = 50


class ChatRequest(BaseModel):
    user_input: str


def slides_from_llm_output(slides_content: str):
    """Splits the LLM output into a list of (title, content) tuples for each slide."""
    # Split by slide numbers or section headers
    slides = []
    current_title = None
    current_content = []
    for line in slides_content.splitlines():
        if line.strip().startswith("**") and line.strip().endswith("**"):
            # New slide title
            if current_title:
                slides.append((current_title, "\n".join(current_content)))
            current_title = line.strip(" *")
            current_content = []
        elif line.strip():
            current_content.append(line.strip())
    if current_title:
        slides.append((current_title, "\n".join(current_content)))
    return slides


def save_slides_to_pptx(slides, filename="output.pptx"):
    """Saves a list of slides to a PowerPoint (.pptx) file."""

    def clean_markdown(text):
        # Remove **, *, [, ], extra whitespace, and leading '* '
        text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)  # bold
        text = re.sub(r"\*([^*]+)\*", r"\1", text)  # italic
        text = re.sub(r"\[([^\]]+)\]", r"\1", text)  # brackets
        text = text.replace("`", "")
        text = re.sub(r"^\*\s+", "", text)  # remove leading '* '
        return text.strip()

    prs = Presentation()
    max_lines = 10  # Limit lines per slide for readability
    for title, content in slides:
        lines = content.split("\n")
        for chunk_idx, chunk_start in enumerate(range(0, len(lines), max_lines)):
            chunk = lines[chunk_start : chunk_start + max_lines]
            slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content
            # Add (cont.) to title if this is a continuation slide
            if chunk_idx == 0:
                slide_title = title
            else:
                if title.endswith("(cont.)") or title.endswith("(continued)"):
                    slide_title = title
                else:
                    slide_title = f"{title} (cont.)"
            slide.shapes.title.text = clean_markdown(slide_title)
            # Set title font size smaller if needed
            title_shape = slide.shapes.title
            if title_shape.text_frame and title_shape.text_frame.paragraphs:
                for paragraph in title_shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(28)
                title_shape.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT

            # Set content with smaller font
            content_shape = slide.placeholders[1]
            content_shape.text = ""  # Clear default
            for i, line in enumerate(chunk):
                clean_line = clean_markdown(line)
                if i == 0:
                    p = content_shape.text_frame.paragraphs[0]
                    p.text = clean_line
                else:
                    p = content_shape.text_frame.add_paragraph()
                    p.text = clean_line
                p.font.size = Pt(16)
                p.alignment = PP_ALIGN.LEFT
    prs.save(filename)


@app.get("/", status_code=status.HTTP_200_OK)
async def root():
    start_time = time.monotonic()
    response = {"message": "Welcome to the AI Agent API!"}
    elapsed = time.monotonic() - start_time
    logging.info(f"GET / completed in {elapsed:.3f} seconds")
    return response


@app.post("/upload-file", status_code=status.HTTP_201_CREATED)
async def upload_file(file: UploadFile = File(...)):
    start_time = time.monotonic()
    logging.info(f"Received file upload: {file.filename}")
    os.makedirs(DATA_FOLDER, exist_ok=True)
    for filename in os.listdir(DATA_FOLDER):
        file_path = os.path.join(DATA_FOLDER, filename)
        os.remove(file_path)

    file_location = os.path.join(DATA_FOLDER, file.filename)
    with open(file_location, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)
    logging.info(f"File saved to {file_location}")
    elapsed = time.monotonic() - start_time
    logging.info(f"POST /upload-file completed in {elapsed:.3f} seconds")
    return {"message": "File saved"}


@app.post("/create-vector-database", status_code=status.HTTP_201_CREATED)
async def create_vector_database():
    start_time = time.monotonic()
    logging.info("Resetting vector database and processing uploaded files...")
    vector_space.reset_collection()
    for filename in os.listdir(DATA_FOLDER):
        path = os.path.join(DATA_FOLDER, filename)
        if filename.endswith(".pdf"):
            logging.info(f"Processing PDF: {filename}")
            loader = PyPDFLoader(path)
            docs = loader.load()
            text_splitter = RecursiveCharacterTextSplitter(
                chunk_size=CHUNK_SIZE, chunk_overlap=CHUNK_OVERLAP
            )
            documents = text_splitter.split_documents(docs)
            ids = [str(uuid4()) for _ in range(len(documents))]
            vector_space.add_documents(documents=documents, ids=ids)
    logging.info("Vector database created and populated.")
    elapsed = time.monotonic() - start_time
    logging.info(f"POST /create-vector-database completed in {elapsed:.3f} seconds")
    return {"message": "Vector database created"}


@app.post("/set-job-description", status_code=status.HTTP_200_OK)
async def set_job_description(description: ChatRequest):
    start_time = time.monotonic()
    logging.info("Job description set by user.")
    with open("job_description.txt", "w", encoding="utf-8") as f:
        f.write(description.user_input)
    elapsed = time.monotonic() - start_time
    logging.info(f"POST /set-job-description completed in {elapsed:.3f} seconds")
    return {"message": "Job description set", "job_description": description.user_input}


@app.post("/generate-presentation", status_code=status.HTTP_200_OK)
async def generate_presentation():
    try:
        logging.info(
            "[generate_presentation] Starting presentation generation process."
        )
        query = (
            "Extract the candidate's full name, and all important skills, projects (with both name and any available description, bullet points, or context), and experience (with company, job title, duration, and responsibilities) from this CV. "
            "The CV may use different section names or formats. Return your answer as a JSON object with keys: name, skills, projects, experience. "
            "For projects, use a list of objects with 'name' and 'description' fields. If a description is not available, leave it as an empty string. "
            "If information is missing or ambiguous, do your best to infer and include it."
        )
        logging.info(f"[generate_presentation] Extraction query: {query}")
        prompt = ChatPromptTemplate.from_messages(
            [
                (
                    "system",
                    "You are an expert in analyzing CVs and resumes of all formats. "
                    "Extract and list the candidate's full name, the most important skills, projects (with both name and any available description, bullet points, or context), and experience (with company, job title, duration, and responsibilities) from the following CV content. "
                    "The CV may use different section names (e.g., 'Projects', 'Academic Projects', 'Professional Experience', 'Work History', 'Technical Skills', etc.) or have information in unstructured formats. "
                    "Return your answer as a JSON object with keys: name, skills, projects, experience. "
                    "For projects, use a list of objects with 'name' and 'description' fields. If a description is not available, leave it as an empty string. "
                    "If information is missing or ambiguous, do your best to infer and include it.\n\n"
                    "{context}",
                ),
                ("human", "Question: {input}"),
            ]
        )
        logging.info("[generate_presentation] Created extraction prompt.")
        retriever = vector_space.as_retriever(search_kwargs={"k": 10})
        combine_docs_chain = create_stuff_documents_chain(llm, prompt)
        retrieval_chain = create_retrieval_chain(retriever, combine_docs_chain)
        logging.info(
            "[generate_presentation] Created retrieval chain. Invoking for CV extraction..."
        )
        cv_content = retrieval_chain.invoke({"input": query})
        logging.info(f"[generate_presentation] CV extraction result: {cv_content}")

        prompt = ChatPromptTemplate.from_messages(
            [
                (
                    "system",
                    "You are an expert in creating impactful and well-formatted presentation slides for job interviews. "
                    "Given the candidate's CV content and the job description, generate content for a slide deck with the following structure:\n"
                    "1. Home Slide: All of the following must appear together on a single slide, in this order: candidate's name, the role applied for, and a subtitle (e.g., 'Interview Presentation'). Do NOT split these into separate slides.\n"
                    "2. Introduction: Brief professional summary.\n"
                    "3. Key Skills: List the most relevant skills from the CV that match the job description.\n"
                    "4. Relevant Projects: For each project from the CV that aligns with the job, provide the project name and a concise description.\n"
                    "5. Professional Experience: Highlight work experience that matches the job requirements, focusing on responsibilities and achievements.\n"
                    "6. Why I’m a Good Fit: A summary slide explaining why the candidate is an excellent match for the role.\n"
                    "7. Ending Slide: A conclusion or thank you slide (e.g., 'Thank you for your time!' or 'Questions?'), optionally with contact information.\n\n"
                    "Strict formatting instructions:\n"
                    "- Each slide must start with a bolded title on its own line, using double asterisks (e.g., **Introduction**).\n"
                    "- The title must be followed by bullet points or content, each on a new line.\n"
                    "- For the Home Slide, include all required information (name, role, subtitle) on the same slide, not as bullets.\n"
                    "- Limit each slide to a maximum of 5 bullet points or lines of content.\n"
                    "- Limit each bullet point or line to a maximum of 120 characters.\n"
                    "- If there is more content, summarize or select the most important points.\n"
                    "- Do not include any text, commentary, or explanations outside the slide structure.\n"
                    "- Do not include slide numbers or any extra formatting.\n"
                    "- Only include information that is relevant to the job description.\n\n"
                    "Example output:\n"
                    "**Home Slide**\nMithil Dudam\nAI Engineer Application\nInterview Presentation\n\n**Introduction**\n- Brief summary...\n\n**Key Skills**\n- Skill 1\n- Skill 2\n\n...etc.\n\n"
                    "CV Content: {cv_content}\n\n"
                    "Job Description: {job_description}",
                ),
                (
                    "human",
                    "Generate slide contents strictly following the above formatting instructions.",
                ),
            ]
        )
        logging.info(
            "[generate_presentation] Created slide generation prompt. Invoking LLM for slides..."
        )
        chain = prompt | llm
        with open("job_description.txt", "r", encoding="utf-8") as file:
            job_description = file.read()
        slides_content = chain.invoke(
            {
                "cv_content": cv_content,
                "job_description": job_description,
            }
        )
        logging.info(
            f"[generate_presentation] Slide LLM output: {getattr(slides_content, 'content', slides_content)}"
        )

        slides = slides_from_llm_output(slides_content.content)
        logging.info(f"[generate_presentation] Parsed slides: {slides}")
        save_slides_to_pptx(slides, "generated_slides.pptx")
        logging.info(
            "[generate_presentation] Presentation saved as generated_slides.pptx."
        )
        return {"message": "Presentation generated"}
    except Exception as e:
        logging.exception(f"[generate_presentation] Exception occurred: {e}")
        return {"error": str(e)}


@app.get("/download-pptx", response_class=FileResponse)
async def download_pptx():
    pptx_path = "generated_slides.pptx"
    if not os.path.exists(pptx_path):
        return {"error": "Presentation not found. Please generate it first."}
    return FileResponse(
        pptx_path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename="generated_slides.pptx",
    )
