from pydantic_settings import BaseSettings
from pydantic import Field


class Settings(BaseSettings):
    openai_api_key: str = Field(..., env="OPENAI_API_KEY")
    app_name: str = Field("Document Processing API", env="APP_NAME")
    debug: bool = Field(True, env="DEBUG")
    host: str = Field("0.0.0.0", env="HOST")
    port: int = Field(8000, env="PORT")
    llm_model: str = Field("gpt-5-mini", env="LLM_MODEL")
    graphviz_bin_path: str | None = Field(None, env="GRAPHVIZ_BIN_PATH")
    database_url: str = Field("", env="DATABASE_URL")
    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"


settings = Settings()
