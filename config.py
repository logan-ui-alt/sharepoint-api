import os
from dotenv import load_dotenv

load_dotenv()

class Config:
    SHAREPOINT_SITE_URL = os.getenv("SHAREPOINT_SITE_URL")
    USERNAME = os.getenv("SHAREPOINT_USERNAME")
    PASSWORD = os.getenv("SHAREPOINT_PASSWORD")
    DOCUMENT_LIBRARY = os.getenv("DOCUMENT_LIBRARY")