import os
from pathlib import Path
from pydantic import BaseModel
from typing import Any, Optional
from dotenv import load_dotenv


class Settings(BaseModel):
    """Application settings and configuration."""
    
    openai_api_key: Optional[str] = None

    def __init__(self, **data: Any):
        # Load environment variables from .env file
        load_dotenv()
        
        # Set the API key from environment
        data.setdefault('openai_api_key', os.getenv('OPENAI_API_KEY'))
        
        super().__init__(**data)
        self.data_folder.mkdir(parents=True, exist_ok=True)

    @property
    def project_root(self) -> Path:
        """Get the project root directory (apps/backend)."""
        # Get the current file path and go 2 parents up to reach apps/backend
        # __file__ points to app/core/config.py
        # Parent 1: app/core -> app
        # Parent 2: app -> apps/backend
        return Path(__file__).parent.parent.parent
    
    @property
    def data_folder(self) -> Path:
        """Get the data folder path (apps/backend/data)."""
        return self.project_root / "data"

# Global settings instance
settings = Settings()