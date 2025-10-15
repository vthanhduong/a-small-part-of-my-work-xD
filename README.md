# Document Processing API

A FastAPI application that sends uploaded documents (PDF, DOCX, images) directly to OpenAI's gpt-5-mini model for analysis.

## Features

- Upload and send PDF files directly to OpenAI
- Upload and send DOCX files directly to OpenAI  
- Upload and send image files directly to OpenAI (PNG, JPG, JPEG, GIF, WebP, BMP)
- Integration with OpenAI gpt-5-mini model
- Customizable prompts (default: "Sample prompt here")
- Docker support with hot-reload for development

## Requirements

- Python 3.8+
- OpenAI API key with access to gpt-5-mini model

## Installation

1. Clone the repository
2. Copy `.env.example` to `.env` and add your OpenAI API key:
   ```
   OPENAI_API_KEY=your_openai_api_key_here
   ```

3. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Running the Application

### Development Mode (with hot-reload)

```bash
python run.py
```

Or:

```bash
uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
```

### Using Docker

```bash
docker-compose up --build
```

## API Endpoints

### `GET /`
Health check endpoint

### `POST /process-document`
Upload and send document directly to OpenAI gpt-5-mini

**Parameters:**
- `file` (multipart/form-data): Document file to process

**Response:**
```json
{
    "status": "success",
    "filename": "document.pdf",
    "file_type": "pdf",
    "content_type": "application/pdf",
    "file_size": 12345,
    "openai_response": "AI analysis of the document...",
    "usage": {
        "prompt_tokens": 100,
        "completion_tokens": 200,
        "total_tokens": 300
    }
}
```

## Supported File Types

- **PDF**: `.pdf`
- **Word Documents**: `.docx`
- **Images**: `.jpg`, `.jpeg`, `.png`, `.gif`, `.bmp`, `.webp`

## Configuration

The application uses Pydantic Settings to load configuration from environment variables:

- `OPENAI_API_KEY`: Your OpenAI API key (required)
- `APP_NAME`: Application name (default: "Document Processing API")
- `DEBUG`: Debug mode (default: True)
- `HOST`: Server host (default: "0.0.0.0")
- `PORT`: Server port (default: 8000)

## Customization

To customize the prompt sent to OpenAI, modify the text "Sample prompt here" in `app/main.py`.

## Docker

The application includes Docker support with:
- Multi-stage build for optimized production images
- Hot-reload enabled for development
- Environment variable configuration

To run with Docker:
```bash
docker-compose up --build
```

## Development

The project structure:
```
├── app/
│   ├── __init__.py
│   ├── main.py          # FastAPI application
│   └── config.py        # Configuration settings
├── docker-compose.yml   # Docker compose configuration
├── Dockerfile          # Docker image definition
├── requirements.txt    # Python dependencies  
├── run.py             # Development server script
├── .env               # Environment variables
└── README.md          # This file
```

## Note

This implementation sends files directly to OpenAI API. For document files (PDF, DOCX), the current OpenAI API may require text extraction first. If you encounter issues with direct file sending, you may need to implement text extraction as a preprocessing step.
