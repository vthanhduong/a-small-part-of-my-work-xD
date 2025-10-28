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
    PDFTextDetectionError,
    convert_pdf_to_docx,
    is_pdf_text_searchable,
)
from PIL import Image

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
async def root():
    """Health check endpoint"""
    return {"message": "Document Processing API is running"}


@app.post("/process-document")
async def process_document(background_tasks: BackgroundTasks, file: UploadFile = File(...)):
    """
    Process uploaded document using OpenAI's new file API
    Supports all file types that OpenAI accepts
    """
    try:
        temp_file_path = None
        docx_path = None
        uploaded_file_id = None
        yolo_workspace: Path | None = None
        image_regions = []
        # Read file content
        file_content = await file.read()
        
        if not file_content:
            raise HTTPException(status_code=400, detail="Empty file uploaded")
        
        # Get file extension
        file_extension = file.filename.lower().split('.')[-1] if file.filename else ""
        original_stem = Path(file.filename).stem if file.filename else "document"
        
        # Create a temporary file to upload to OpenAI
        with tempfile.NamedTemporaryFile(delete=False, suffix=f".{file_extension}") as temp_file:
            temp_file.write(file_content)
            temp_file_path = temp_file.name

        lower_ext = file_extension.lower()
        is_image = lower_ext in ['jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp']
        is_pdf = lower_ext == 'pdf'

        if is_image:
            try:
                with Image.open(temp_file_path) as img:
                    rgb_image = img.convert("RGB")
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as converted_file:
                        rgb_image.save(converted_file, format="PDF")
                        converted_pdf_path = converted_file.name
                os.unlink(temp_file_path)
                temp_file_path = converted_pdf_path
                file_extension = "pdf"
                lower_ext = "pdf"
                is_pdf = True
            except Exception as conversion_error:
                if os.path.exists(temp_file_path):
                    os.unlink(temp_file_path)
                raise HTTPException(status_code=500, detail=f"Failed to convert image to PDF: {conversion_error}")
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
                                orientation: "vertical" | "horizontal"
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
                                - Các nội dung trong một table thì nằm trong một đối tượng table, không được quy thành paragraph hoặc đối tượng khác!
                                - Kết quả trả về dù chỉ 1 có đối tượng thì nó vẫn luôn phải nằm trong một list! Tức kết quả trả về luôn luôn là 1 list!
                                - Các đối tượng cần phải tuần tự từ trên xuống dưới, trái sang phải
                                - Nếu phát hiện đoạn cần nhập CCCD/Số định danh cá nhân nếu có các ô dạng table,box thì bỏ qua, chỉ cần append dots (......) như fill field văn bản bình thường
                                - Bỏ qua các picture, figure hoặc shape (table KHÔNG PHẢI LÀ shape)
                                - Bỏ qua các đoạn liên quan tới 'mẫu', 'form' thường nằm ở góc trái, phải đầu văn bản
                                - Bỏ qua các văn bản mang tính chất chữ ký, đóng dấu, con dấu, document e-Signing
                                - Cấu trúc "table" border = none, áp dụng trong trường hợp có xuất hiện văn bản column (có khoảng cách giữa chúng) hoặc các phần chữ ký, ngày tháng nằm, địa điểm,... cùng hàng
                                - Hãy linh hoạt trong cấu trúc columns và thiết kế nó thành table một cách hợp lý, các table dạng này sẽ có các columns header = empty string và border = none
                                - title của đối tượng `tree-graph` chỉ tồn tại khi có một text nằm ngoài graph mang ý nghĩa đại diện cho `tree-graph` đó, nếu không có thì title = empty string, không được tự ý 'tạo' title!
                                - orientation của đối tượng `tree-graph` là hướng của graph, trường hợp KHÔNG THỂ phân biệt hoặc cấu trúc quá phức tạp không có hướng rõ ràng thì mặc định là vertical
                                """,
                            },
                        ]
                    }
                ]
            )
            print(response.output_text)
            with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as docx_temp:
                docx_path = docx_temp.name

            try:
                print('Document building')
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
            original_stem = Path(file.filename).stem if file.filename else "document"
            download_name = f"{original_stem}_processed.docx"
            print(response.output_text)
            background_tasks.add_task(os.remove, docx_path)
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
