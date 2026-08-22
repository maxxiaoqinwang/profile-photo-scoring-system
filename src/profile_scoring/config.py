from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DATA_DIR = ROOT / "data"
SOURCE_WORKBOOK = DATA_DIR / "打分表800张图片-V2.xlsx"
APP_DATA_DIR = ROOT / "app_data"
IMAGE_DIR = APP_DATA_DIR / "images"
MANIFEST_PATH = APP_DATA_DIR / "manifest.json"
PROGRESS_PATH = APP_DATA_DIR / "progress.json"
OUTPUT_DIR = ROOT / "outputs"
WEB_DIR = ROOT / "web"

SHEET_NAME = "Sample1"
IMAGE_NAME_COLUMN = "Image Name"
IMAGE_ID_COLUMN = "Image Id"
IMAGE_COLUMN = "Image"
ANSWER_COLUMN = "Please Enter Your Answer (1-10)"
EXAMPLE_IMAGE_ID = "Example"
