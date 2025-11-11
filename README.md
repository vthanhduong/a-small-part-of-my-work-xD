# Document Processing API

A FastAPI application that sends uploaded documents (PDF, DOCX, images) directly to OpenAI's models for analysis.

Due to the laziness of dis repo owner, this document is probably outdated :(

## Features

- Upload and send PDF files directly to OpenAI
- Upload and send image files directly to OpenAI (PNG, JPG, JPEG, GIF, WebP, BMP)
- Receive converted DOCX file
- Integration with OpenAI model

## Requirements

- Python 3.8+
- OpenAI API key with access to OpenAI model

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

Development

```bash
docker-compose -f docker-compose.yml -f docker-compose.dev.yml up -d --build
```

Production

```bash
docker-compose -f docker-compose.yml -f up -d --build
```

## API Endpoints

### `GET /`
Health check endpoint

### `POST /process-document`
Upload and send document directly to OpenAI models

**Parameters:**
- `file` (multipart/form-data): Document file to process

**Response:**
- `file` (Office Open XML documents - docx): Processed document file
```

## Supported File Types

- **PDF**: `.pdf`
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
│   ├── core/
│   │   └── config.py            # Configuration settings
│   ├── services/
│   │   ├── docx_generator.py    # Document (docx) generator
│   │   ├── image_extractor.py   # Input image extractor
│   │   ├── pdf_utils.py         # Pdf converter, regconizer
│   │   └── yolo-doclaynet.pt    # YOLO pre-trained image extractor model
│   └── main.py                 # FastAPI application implementation
├── tests/
│   ├── test_image_extractor.py # Image extraction tests
│   ├── test_pdf_utils.py       # Pdf conversion, recognition tests
│   └── test_tree_graphs.py     # Tree graph generation tests
├── docker-compose.yml          # Docker compose default configuration for production
├── docker-compose.dev.yml      # Docker compose default configuration for development
├── Dockerfile                  # Docker image definition
├── requirements.txt            # Python dependencies  
├── .env                        # Environment variables
└── README.md                   # This file
```