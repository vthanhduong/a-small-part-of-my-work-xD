import datetime
from pydantic import BaseModel


class DocumentProcessRequest(BaseModel):
  document_id: str
  message: str
  
class DocumentProcess(BaseModel):
  id: str
  original_filename: str
  stored_filename: str
  status: str
  percentage: int
  created_at: datetime.datetime
  updated_at: datetime.datetime