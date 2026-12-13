import os
import shutil
import subprocess
import tempfile
import uuid
from pathlib import Path
 
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.requests import Request
from starlette.background import BackgroundTask
from pdf2docx import Converter
 
app = FastAPI(title="Word PDF Converter")
 
app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")
 
MAX_SIZE = 30 * 1024 * 1024
 
 
def cleanup(path):
    shutil.rmtree(path, ignore_errors=True)
 
 
@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse(
        "index.html",
        {"request": request}
    )
 
 
@app.post("/convert")
async def convert(
    file: UploadFile = File(...),
    direction: str = Form(...)
):
    filename = Path(file.filename or "").name
    ext = Path(filename).suffix.lower()
 
    allowed = {
        "word_to_pdf": [".docx", ".doc"],
        "pdf_to_word": [".pdf"]
    }
 
    if direction not in allowed:
        raise HTTPException(400, "不支持的转换类型")
 
    if ext not in allowed[direction]:
        raise HTTPException(400, "文件格式不正确")
 
    job_dir = tempfile.mkdtemp(prefix="converter_")
 
    try:
        input_path = os.path.join(job_dir, f"input{ext}")
 
        size = 0
 
        with open(input_path, "wb") as f:
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
 
                size += len(chunk)
 
                if size > MAX_SIZE:
                    raise HTTPException(413, "文件不能超过30MB")
 
                f.write(chunk)
 
        if size == 0:
            raise HTTPException(400, "上传文件为空")
 
        if direction == "word_to_pdf":
            output_dir = os.path.join(job_dir, "output")
            os.makedirs(output_dir)
 
            subprocess.run(
                [
                    "soffice",
                    "--headless",
                    "-env:UserInstallation=file://" +
                    os.path.join(job_dir, "lo_profile"),
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    output_dir,
                    input_path
                ],
                check=True,
                timeout=120,
                capture_output=True
            )
 
            output_path = os.path.join(
                output_dir,
                "input.pdf"
            )
 
            download_name = Path(filename).stem + ".pdf"
 
        else:
            output_path = os.path.join(job_dir, "output.docx")
 
            converter = Converter(input_path)
 
            try:
                converter.convert(output_path)
            finally:
                converter.close()
 
            download_name = Path(filename).stem + ".docx"
 
        if not os.path.isfile(output_path):
            raise RuntimeError("转换失败")
 
        if os.path.getsize(output_path) == 0:
            raise RuntimeError("生成文件为空")
 
        return FileResponse(
            output_path,
            filename=download_name,
            background=BackgroundTask(cleanup, job_dir)
        )
 
    except HTTPException:
        cleanup(job_dir)
        raise
 
    except subprocess.TimeoutExpired:
        cleanup(job_dir)
        raise HTTPException(504, "转换超时，请稍后重试")
 
    except Exception:
        cleanup(job_dir)
        raise HTTPException(500, "文件转换失败，请检查文件是否损坏")
 
    finally:
        await file.close()
