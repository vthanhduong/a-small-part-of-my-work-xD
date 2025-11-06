import asyncio
import tempfile
import os
import shutil
from pathlib import Path
from urllib.parse import quote
from fastapi import BackgroundTasks, FastAPI, File, Response, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import uuid

from app.response_models.response_models import DocumentProcess, DocumentProcessRequest
from .core.database import create_tables, database, documents

from .core.config import settings
from .services.docx_generator import build_docx_from_openai_response
from .services.image_extractor import extract_image_regions_from_pdf
from .services.pdf_utils import (
    PDFConversionError,
    PDFImageBundlingError,
    PDFProcessingError,
    PDFTextDetectionError,
    bundle_images_to_pdf,
    convert_pdf_to_docx,
    get_pdf_page_count,
    is_pdf_text_searchable,
    split_pdf_into_chunks,
)
from .constants.prompt import PROMPT
from openai import OpenAI
import json

from contextlib import asynccontextmanager

@asynccontextmanager
async def lifespan(app: FastAPI):
    # Connect to the database on startup
    await create_tables()
    await database.connect()
    yield
    # Disconnect from the database on shutdown
    await database.disconnect()

app = FastAPI(
    title=settings.app_name,
    debug=settings.debug,
    lifespan=lifespan
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
    allow_credentials=False,
    expose_headers=["Content-Disposition"],
)

# Initialize OpenAI client - will be created when needed
def get_openai_client():
    return OpenAI(api_key=settings.openai_api_key)

GENERATED_DOCS_DIR = Path("generated_documents")
GENERATED_DOCS_DIR.mkdir(exist_ok=True)


async def run_in_thread(func, *args, **kwargs):
    return await asyncio.to_thread(func, *args, **kwargs)


async def process_document_background(doc_id: str, temp_file_path: str, original_filename: str):
    """The actual document processing logic that runs in the background."""
    original_stem = Path(original_filename).stem if original_filename else "document"
    is_pdf = temp_file_path.lower().endswith(".pdf")
    yolo_workspace: Path | None = None
    pdf_chunks_dir: Path | None = None
    uploaded_file_ids: list[str] = []
    client = get_openai_client()

    try:
        query = documents.update().where(documents.c.id == doc_id).values(status="Your document is processing", percentage=10)
        await database.execute(query)

        pdf_is_searchable = False
        if is_pdf:
            try:
                pdf_is_searchable = await run_in_thread(is_pdf_text_searchable, temp_file_path)
            except (PDFTextDetectionError, Exception) as e:
                print(f"[warn] PDF text detection failed for {doc_id}: {e}")

        if is_pdf and pdf_is_searchable:
            try:
                converted_docx_path = await run_in_thread(convert_pdf_to_docx, temp_file_path)
                stored_filename = f"{doc_id}.docx"
                final_docx_path = GENERATED_DOCS_DIR / stored_filename
                shutil.move(str(converted_docx_path), final_docx_path)
                
                update_query = documents.update().where(documents.c.id == doc_id).values(
                    status="Your document is ready",
                    percentage=100,
                    stored_filename=stored_filename
                )
                await database.execute(update_query)
                os.unlink(temp_file_path)
                return
            except (PDFConversionError, Exception) as e:
                print(f"[warn] PDF conversion for {doc_id} failed, falling back to OCR: {e}")

        await database.execute(documents.update().where(documents.c.id == doc_id).values(percentage=25))

        page_count = 0
        if is_pdf:
            try:
                page_count = await run_in_thread(get_pdf_page_count, temp_file_path)
            except PDFProcessingError as e:
                raise RuntimeError(f"Failed to get PDF page count for {doc_id}: {e}")

        final_response_text = ""
        if is_pdf and page_count > 8:
            pdf_chunks_dir = Path(tempfile.mkdtemp(prefix="pdf_chunks_"))
            chunk_paths = await run_in_thread(
                split_pdf_into_chunks,
                temp_file_path,
                chunk_size=8,
                output_dir=pdf_chunks_dir,
            )
            
            all_responses = []
            for i, chunk_path in enumerate(chunk_paths):
                with open(chunk_path, "rb") as f:
                    uploaded_file = await run_in_thread(
                        client.files.create,
                        file=f,
                        purpose="user_data",
                    )
                uploaded_file_ids.append(uploaded_file.id)
                
                response = await run_in_thread(
                    client.responses.create,
                    model=settings.llm_model,
                    reasoning={"effort": "minimal"},
                    input=[
                        {"role": "user", "content": [
                            {"type": "input_file", "file_id": uploaded_file.id},
                            {"type": "input_text", "text": PROMPT}
                        ]}
                    ],
                )
                print(response)
                all_responses.append(response.output_text)
                percentage = 25 + int(50 * (i + 1) / len(chunk_paths))
                await database.execute(documents.update().where(documents.c.id == doc_id).values(percentage=percentage))

            combined_list = []
            for res_text in all_responses:
                try:
                    combined_list.extend(json.loads(res_text))
                except json.JSONDecodeError:
                    print(f"[warn] Could not decode a chunk response for {doc_id}")
            final_response_text = json.dumps(combined_list, ensure_ascii=False)
            print(final_response_text)
        else:
            with open(temp_file_path, "rb") as f:
                uploaded_file = await run_in_thread(
                    client.files.create,
                    file=f,
                    purpose="user_data",
                )
            uploaded_file_ids.append(uploaded_file.id)
            
            response = await run_in_thread(
                client.responses.create,
                model=settings.llm_model,
                reasoning={"effort": "minimal"},
                input=[
                    {"role": "user", "content": [
                        {"type": "input_file", "file_id": uploaded_file.id},
                        {"type": "input_text", "text": PROMPT} # Prompt ommited for brevity
                    ]}
                ]
            )
            final_response_text = response.output_text

        await database.execute(documents.update().where(documents.c.id == doc_id).values(percentage=75))

        image_regions = []
        if is_pdf:
            yolo_workspace = Path(tempfile.mkdtemp(prefix="yolo_regions_"))
            try:
                image_regions = await run_in_thread(
                    extract_image_regions_from_pdf,
                    Path(temp_file_path),
                    workspace=yolo_workspace,
                )
            except Exception as region_error:
                print(f"[warn] Failed to extract image regions for {doc_id}: {region_error}")

        stored_filename = f"{doc_id}.docx"
        final_docx_path = GENERATED_DOCS_DIR / stored_filename
        
        await run_in_thread(
            build_docx_from_openai_response,
            final_response_text,
            final_docx_path,
            images=image_regions,
        )

        await database.execute(documents.update().where(documents.c.id == doc_id).values(
            status="Your document is ready",
            percentage=100,
            stored_filename=stored_filename
        ))

    except Exception as e:
        print(f"[error] Background processing failed for doc {doc_id}: {e}")
        await database.execute(documents.update().where(documents.c.id == doc_id).values(status=f"Error: {str(e)}"))
    finally:
        if os.path.exists(temp_file_path):
            os.unlink(temp_file_path)
        if yolo_workspace and os.path.exists(yolo_workspace):
            shutil.rmtree(yolo_workspace, ignore_errors=True)
        if pdf_chunks_dir and os.path.exists(pdf_chunks_dir):
            shutil.rmtree(pdf_chunks_dir, ignore_errors=True)
        for fid in uploaded_file_ids:
            try:
                await run_in_thread(client.files.delete, fid)
            except Exception:
                pass


@app.get("/")
async def health_check():
    """Health check endpoint"""
    return {"message": "Document Processing API is running"}


# @app.delete("/openai/files/{file_id}")
# async def delete_openai_file(file_id: str):
#     """Delete a specific file stored in OpenAI's file storage."""
#     client = get_openai_client()

#     try:
#         result = client.files.delete(file_id)
#     except Exception as exc:  # pragma: no cover - surfaced via tests
#         raise HTTPException(status_code=500, detail=f"Failed to delete file '{file_id}': {exc}") from exc

#     deleted_flag = False
#     if isinstance(result, dict):
#         deleted_flag = bool(result.get("deleted", False))
#     else:
#         deleted_flag = bool(getattr(result, "deleted", False))

#     return {"file_id": file_id, "deleted": deleted_flag}


# @app.delete("/openai/files")
# async def purge_openai_files():
#     """Delete every file stored in OpenAI's file storage."""
#     client = get_openai_client()

#     try:
#         listing = client.files.list()
#     except Exception as exc:  # pragma: no cover - surfaced via tests
#         raise HTTPException(status_code=500, detail=f"Failed to list OpenAI files: {exc}") from exc

#     raw_items = []
#     if isinstance(listing, dict):
#         raw_items = list(listing.get("data", []))
#     else:
#         raw_items = list(getattr(listing, "data", []) or [])

#     file_ids: list[str] = []
#     for item in raw_items:
#         if isinstance(item, dict):
#             file_id = item.get("id")
#         else:
#             file_id = getattr(item, "id", None)
#         if file_id:
#             file_ids.append(str(file_id))

#     deleted: list[str] = []
#     failed: dict[str, str] = {}

#     for file_id in file_ids:
#         try:
#             response = client.files.delete(file_id)
#             flag = bool(response.get("deleted", False)) if isinstance(response, dict) else bool(getattr(response, "deleted", False))
#             if flag:
#                 deleted.append(file_id)
#             else:
#                 failed[file_id] = "Deletion not confirmed"
#         except Exception as exc:  # pragma: no cover - surfaced via tests
#             failed[file_id] = str(exc)

#     return {
#         "requested": file_ids,
#         "deleted": deleted,
#         "failed": failed,
#     }


@app.post("/process-document")
async def process_document(background_tasks: BackgroundTasks, files: list[UploadFile] = File(...)) -> DocumentProcessRequest:
    if not files:
        raise HTTPException(status_code=400, detail="No files uploaded")

    primary_file = files[0]
    original_filename = primary_file.filename or "document"
    primary_suffix = Path(original_filename).suffix.lower()
    image_extensions = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff"}

    temp_file_path: str | None = None

    # Handle PDF uploads directly
    if primary_suffix == ".pdf":
        file_content = await primary_file.read()
        if not file_content:
            raise HTTPException(status_code=400, detail="Empty file uploaded")

        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_file:
            temp_file.write(file_content)
            temp_file_path = temp_file.name

        # Close all uploaded files
        for upload in files:
            try:
                await upload.close()
            except Exception:
                continue

    # Bundle multiple images into a temporary PDF
    elif primary_suffix in image_extensions:
        image_payloads: list[tuple[str, bytes]] = []

        for index, upload in enumerate(files):
            filename = upload.filename or f"image_{index + 1}"
            suffix = Path(filename).suffix.lower()
            if suffix not in image_extensions:
                raise HTTPException(
                    status_code=400,
                    detail="When the first file is an image, every uploaded file must also be an image.",
                )

            content = await upload.read()
            if not content:
                raise HTTPException(status_code=400, detail=f"Empty file uploaded: {filename}")

            image_payloads.append((filename, content))

        try:
            bundled_pdf_path = bundle_images_to_pdf(image_payloads)
        except PDFImageBundlingError as bundling_error:
            raise HTTPException(
                status_code=500,
                detail=f"Failed to combine images into PDF: {bundling_error}",
            ) from bundling_error

        temp_file_path = str(bundled_pdf_path)

        # Close all uploaded files
        for upload in files:
            try:
                await upload.close()
            except Exception:
                continue

    else:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type. Upload a PDF or image files.",
        )

    if not temp_file_path:
        raise HTTPException(status_code=500, detail="Failed to prepare uploaded file for processing")
    
    # Create a document record for update via its background process
    doc_id = str(uuid.uuid4())
    query = documents.insert().values(
        id=doc_id,
        original_filename=original_filename,
        stored_filename="",  # Will be updated when processing is done
        status="Your document is processing",
        percentage=0,
    )
    await database.execute(query)

    # Add the processing to a background task
    background_tasks.add_task(process_document_background, doc_id, temp_file_path, original_filename)

    return {"message": "Your request has been accepted.", "document_id": doc_id}


@app.get("/documents/{document_id}")
async def get_document_status(document_id: str) -> DocumentProcess:
    """Get the processing status of a document."""
    query = documents.select().where(documents.c.id == document_id)
    result = await database.fetch_one(query)
    if result is None:
        raise HTTPException(status_code=404, detail="Document not found")
    return result


@app.get("/documents/{document_id}/download")
async def download_document(document_id: str):
    query = documents.select().where(documents.c.id == document_id)
    result = await database.fetch_one(query)
    if result is None:
        raise HTTPException(status_code=404, detail="Document not found")

    if result["status"] != "Your document is ready":
        raise HTTPException(status_code=400, detail=f"Document is not ready for download. Current status: {result['status']}")

    stored_filename = result["stored_filename"]
    original_filename = result["original_filename"]
    file_path = GENERATED_DOCS_DIR / stored_filename

    if not file_path.exists():
        raise HTTPException(status_code=404, detail="Processed file not found on server.")

    filename = f"{Path(original_filename).stem}_ama_converted_document.docx"
    encoded_name = quote(filename)

    with open(file_path, "rb") as f:
        file_data = f.read()

    headers = {
        "Content-Disposition": f"attachment; filename*=UTF-8''{encoded_name}"
    }

    return Response(
        content=file_data,
        media_type="application/octet-stream",
        headers=headers,
    )