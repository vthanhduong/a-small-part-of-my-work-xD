import tempfile
import os
import shutil
from pathlib import Path
from fastapi import BackgroundTasks, FastAPI, File, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from openai import OpenAI

from .core.config import settings
from .services.docx_generator import build_docx_from_openai_response
from .services.image_extractor import extract_image_regions_from_pdf
from .services.pdf_utils import (
    PDFConversionError,
    PDFImageBundlingError,
    PDFTextDetectionError,
    bundle_images_to_pdf,
    convert_pdf_to_docx,
    is_pdf_text_searchable,
)

app = FastAPI(
    title=settings.app_name,
    debug=settings.debug
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
    allow_credentials=False,
)

# Initialize OpenAI client - will be created when needed
def get_openai_client():
    return OpenAI(api_key=settings.openai_api_key)


@app.get("/")
async def health_check():
    """Health check endpoint"""
    return {"message": "Document Processing API is running"}


@app.delete("/openai/files/{file_id}")
async def delete_openai_file(file_id: str):
    """Delete a specific file stored in OpenAI's file storage."""
    client = get_openai_client()

    try:
        result = client.files.delete(file_id)
    except Exception as exc:  # pragma: no cover - surfaced via tests
        raise HTTPException(status_code=500, detail=f"Failed to delete file '{file_id}': {exc}") from exc

    deleted_flag = False
    if isinstance(result, dict):
        deleted_flag = bool(result.get("deleted", False))
    else:
        deleted_flag = bool(getattr(result, "deleted", False))

    return {"file_id": file_id, "deleted": deleted_flag}


@app.delete("/openai/files")
async def purge_openai_files():
    """Delete every file stored in OpenAI's file storage."""
    client = get_openai_client()

    try:
        listing = client.files.list()
    except Exception as exc:  # pragma: no cover - surfaced via tests
        raise HTTPException(status_code=500, detail=f"Failed to list OpenAI files: {exc}") from exc

    raw_items = []
    if isinstance(listing, dict):
        raw_items = list(listing.get("data", []))
    else:
        raw_items = list(getattr(listing, "data", []) or [])

    file_ids: list[str] = []
    for item in raw_items:
        if isinstance(item, dict):
            file_id = item.get("id")
        else:
            file_id = getattr(item, "id", None)
        if file_id:
            file_ids.append(str(file_id))

    deleted: list[str] = []
    failed: dict[str, str] = {}

    for file_id in file_ids:
        try:
            response = client.files.delete(file_id)
            flag = bool(response.get("deleted", False)) if isinstance(response, dict) else bool(getattr(response, "deleted", False))
            if flag:
                deleted.append(file_id)
            else:
                failed[file_id] = "Deletion not confirmed"
        except Exception as exc:  # pragma: no cover - surfaced via tests
            failed[file_id] = str(exc)

    return {
        "requested": file_ids,
        "deleted": deleted,
        "failed": failed,
    }


@app.post("/process-document")
async def process_document(background_tasks: BackgroundTasks, files: list[UploadFile] = File(...)):
    """
    Process uploaded document using OpenAI's new file API
    Supports all file types that OpenAI accepts
    """
    try:
        temp_file_path: str | None = None
        docx_path: str | None = None
        uploaded_file_id: str | None = None
        yolo_workspace: Path | None = None
        image_regions: list[Path] = []

        if not files:
            raise HTTPException(status_code=400, detail="No files uploaded")

        primary_file = files[0]
        original_filename = primary_file.filename or "document"
        original_stem = Path(original_filename).stem if original_filename else "document"

        primary_extension = ""
        if "." in original_filename:
            primary_extension = original_filename.rsplit(".", 1)[-1].lower()

        image_extensions = {"jpg", "jpeg", "png", "gif", "bmp", "webp", "tif", "tiff"}
        is_pdf = primary_extension == "pdf"
        is_image = primary_extension in image_extensions

        if not is_pdf and not is_image:
            raise HTTPException(
                status_code=400,
                detail="Unsupported file type. Upload at least one PDF or image file.",
            )

        if is_pdf:
            file_content = await primary_file.read()
            if not file_content:
                raise HTTPException(status_code=400, detail="Empty file uploaded")
            suffix = f".{primary_extension}" if primary_extension else ".pdf"
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as temp_file:
                temp_file.write(file_content)
                temp_file_path = temp_file.name
            await primary_file.close()
            for extra_file in files[1:]:
                try:
                    await extra_file.close()
                except Exception:
                    continue
        else:
            image_payloads: list[tuple[str, bytes]] = []
            for index, upload in enumerate(files):
                filename = upload.filename or f"image_{index + 1}"
                image_ext = ""
                if "." in filename:
                    image_ext = filename.rsplit(".", 1)[-1].lower()
                if image_ext not in image_extensions:
                    raise HTTPException(
                        status_code=400,
                        detail="When the first file is an image, every uploaded file must also be an image.",
                    )
                content = await upload.read()
                if not content:
                    raise HTTPException(
                        status_code=400,
                        detail=f"Empty file uploaded: {filename}",
                    )
                image_payloads.append((filename, content))
                try:
                    await upload.close()
                except Exception:
                    continue

            try:
                bundled_pdf_path = bundle_images_to_pdf(image_payloads)
                print('[step] images bundled')
            except PDFImageBundlingError as bundling_error:
                raise HTTPException(
                    status_code=500,
                    detail=f"Failed to combine images into PDF: {bundling_error}",
                ) from bundling_error

            temp_file_path = str(bundled_pdf_path)
            primary_extension = "pdf"
            is_pdf = True

        if not temp_file_path:
            raise HTTPException(status_code=500, detail="Failed to prepare uploaded file for processing")

        pdf_is_searchable = False
        if is_pdf:
            try:
                pdf_is_searchable = is_pdf_text_searchable(temp_file_path)
            except PDFTextDetectionError as detection_error:
                print(f"[warn] PDF text detection failed: {detection_error}")
            except Exception as unexpected_detection_error:
                print(f"[warn] Unexpected PDF text detection error: {unexpected_detection_error}")

        if is_pdf and pdf_is_searchable:
            try:
                converted_docx_path = convert_pdf_to_docx(temp_file_path)
            except PDFConversionError as conversion_error:
                print(f"[warn] PDF conversion failed, falling back to OCR: {conversion_error}")
            except Exception as unexpected_conversion_error:
                print(f"[warn] Unexpected PDF conversion error, falling back to OCR: {unexpected_conversion_error}")
            else:
                docx_path = str(converted_docx_path)
                download_name = f"{original_stem}_converted.docx"
                if temp_file_path and os.path.exists(temp_file_path):
                    os.unlink(temp_file_path)
                    temp_file_path = None
                background_tasks.add_task(os.remove, docx_path)
                return FileResponse(
                    path=docx_path,
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    filename=download_name,
                    background=background_tasks,
                )

        try:
            # Upload file to OpenAI
            print('[step] uploading file to OpenAI file API')
            client = get_openai_client()
            with open(temp_file_path, "rb") as f:
                uploaded_file = client.files.create(
                    file=f,
                    purpose="user_data"
                )
            uploaded_file_id = uploaded_file.id
            
            if is_pdf:
                yolo_workspace = Path(tempfile.mkdtemp(prefix="yolo_regions_"))
                try:
                    image_regions = extract_image_regions_from_pdf(
                        Path(temp_file_path),
                        workspace=yolo_workspace,
                    )
                except Exception as region_error:
                    print(f"[warn] Failed to extract image regions: {region_error}")
                    image_regions = []
            
            file_content_item = {
                "type": "input_file",
                "file_id": uploaded_file.id,
            }
            print('[step] generating response')
            # Create response using the new OpenAI API
            response = client.responses.create(
                model=settings.llm_model,
                reasoning={ "effort": "minimal" },
                # instruction
                input=[
                    {
                        "role": "user",
                        "content": [
                            file_content_item,
                            {
                                "type": "input_text",
                                "text": 
                                """
                                Bạn là một chuyên gia trích xuất dữ liệu OCR, đặc biệt là văn bản word, pdf, văn bản, mẫu đơn hành chính Việt Nam.
                                Dựa trên cấu trúc json dưới đấy, hãy trả về kết quả là json response mà không giải thích hoặc thông tin gì thêm.
                                {
                                type: "national_header" // (eg: "Cộng hòa xã hội chủ nghĩa Việt Nam, độc lập tự do hạnh phúc)
                                },
                                {
                                type: "image",
                                align: "left" || "right || "center",
                                image_type: IMAGE_TYPES
                                },
                                { 
                                type: "title",
                                text: "value",
                                additional: ADDITIONAL_VALUES | null
                                },
                                { 
                                type: "paragraphs" // "paragraphs" or "table" or "title"
                                text: ["paragraph_1", "paragraph_2",..."],
                                additional: ADDITIONAL_VALUES | null
                                },
                                {
                                type: "table",
                                title: "table_title",
                                border: "solid", // "solid" or "none",
                                columns: ["col_1", "col_2",...],
                                rows: [
                                    ["cell_1", "cell_2", ...],
                                    ["cell_4", "cell_5",...], 
                                    ...
                                ],
                                additional: ADDITIONAL_VALUES | null
                                },
                                {
                                type: "tree_graph",
                                orientation: "horizontal" || "vertical" 
                                title: "graph-title" | empty,
                                "nodes": [
                                {
                                "index": 0,
                                "text": "Cấp 1",
                                    "connected": [1,2,3],
                                },
                                {
                                "index": 1,
                                "text": "Cấp 2",
                                    "connected": [],
                                },
                                {
                                "index": 2,
                                "text": "Cấp 3.1",
                                    "connected": [],
                                },
                                {
                                "index": 3,
                                "text": "Cấp 3.2",
                                    "connected": [],
                                },
                                ...
                                }
                                Enum ADDITIONAL_VALUES: {
                                "document title",
                                "section or subsection"
                                "signing section",
                                "signing with location and date",
                                "location and date",
                                "contact and information",
                                }
                                Enum IMAGE_TYPES: {
                                    "normal",
                                    "logo",
                                    "face",
                                }
                                Rules:
                                - Kết quả trả về dù chỉ 1 có đối tượng thì nó vẫn luôn phải nằm trong một list! Tức kết quả trả về luôn luôn là 1 list!
                                - CẦN APPEND chính xác từng đoạn văn bản hoặc chữ nghĩa có trong tài liệu được cung cấp, không bỏ sót hay bỏ qua bất kỳ chi tiết nào, dù có thể đoạn văn bản đó không cấu thành một đoạn hoàn chỉnh!
                                - Danh sách kết quả trả về chỉ nên có 1 đối tượng national_header (thường nằm ở đầu danh sách) hoặc không có, không thể có 2 đối tượng này trong cùng 1 danh sách!
                                - Nếu văn bản, đối tượng không rõ để nhận diện, hãy bỏ qua, tuyệt đối không được chú thích hoặc bịa thông tin, không được tự ý thêm thông tin không liên quan vào!
                                - Các nội dung trong một table thì nằm trong một đối tượng table, không được quy thành paragraph hoặc đối tượng khác!
                                - Các đối tượng cần phải tuần tự từ trên xuống dưới, trái sang phải
                                - Nếu phát hiện đoạn cần nhập CCCD/Số định danh cá nhân nếu có các ô dạng table,box thì bỏ qua, chỉ cần append dots (......) như fill field văn bản bình thường
                                - Bỏ qua các picture, figure hoặc shape (table KHÔNG PHẢI LÀ shape)
                                - Bỏ qua các đoạn liên quan tới 'mẫu', 'form' thường nằm ở góc trái, phải đầu văn bản
                                - Bỏ qua các văn bản mang tính chất chữ ký, đóng dấu, con dấu, document e-Signing
                                - Cấu trúc "table" border = none, áp dụng trong trường hợp có xuất hiện văn bản column (có khoảng cách giữa chúng) hoặc các phần chữ ký, ngày tháng nằm, địa điểm,... cùng hàng
                                - Hãy linh hoạt trong cấu trúc columns và thiết kế nó thành table một cách hợp lý, các table dạng này sẽ có các columns header = empty string và border = none
                                - title của đối tượng `tree-graph` chỉ tồn tại khi có một text nằm ngoài graph mang ý nghĩa đại diện cho `tree-graph` đó, nếu không có thì title = empty string, không được tự ý 'tạo' title!
                                - orientation của đối tượng `tree-graph` là hướng của graph
                                """,
                            },
                        ]
                    }
                ]
            )
            with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as docx_temp:
                docx_path = docx_temp.name

            try:
                print('[step] document building')
                build_docx_from_openai_response(
                    response.output_text,
                    Path(docx_path),
                    images=image_regions,
                )
            except Exception as docx_error:
                print(docx_error)
                if os.path.exists(docx_path):
                    os.unlink(docx_path)
                raise HTTPException(status_code=500, detail=f"DOCX generation error: {str(docx_error)}")

            # Clean up temporary file
            os.unlink(temp_file_path)
            temp_file_path = None
            if yolo_workspace:
                shutil.rmtree(yolo_workspace, ignore_errors=True)
                yolo_workspace = None
            # Prepare DOCX file response
            download_name = f"{original_stem}_processed.docx"
            background_tasks.add_task(os.remove, docx_path)
            print('[finish] returning streaming file')
            headers = {}
            if uploaded_file_id:
                headers["X-OpenAI-File-ID"] = uploaded_file_id
                
            return FileResponse(
                path=docx_path,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                filename=download_name,
                background=background_tasks,
                headers=headers
            )
            
        except Exception as openai_error:
            # Clean up temporary file in case of error
            if os.path.exists(temp_file_path):
                os.unlink(temp_file_path)
            if yolo_workspace:
                shutil.rmtree(yolo_workspace, ignore_errors=True)
                yolo_workspace = None
            if docx_path and os.path.exists(docx_path):
                os.unlink(docx_path)
            raise HTTPException(
                status_code=500, 
                detail=f"OpenAI API error: {str(openai_error)}"
            )
        
    except HTTPException:
        raise
    except Exception as e:
        if temp_file_path and os.path.exists(temp_file_path):
            os.unlink(temp_file_path)
        if yolo_workspace:
            shutil.rmtree(yolo_workspace, ignore_errors=True)
        if docx_path and os.path.exists(docx_path):
            os.unlink(docx_path)
        raise HTTPException(status_code=500, detail=f"Internal server error: {str(e)}")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "app.main:app",
        host=settings.host,
        port=settings.port,
        reload=settings.debug
    )
