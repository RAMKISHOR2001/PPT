import asyncio
import json
from models.pptx_models import PptxPresentationModel
from services.pptx_presentation_creator import PptxPresentationCreator
from services.temp_file_service import TEMP_FILE_SERVICE


async def json_to_pptx(json_path: str, out_path: str):
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 🔑 THIS is the key line
    # Extract the slides from the nested structure
    pptx_model = PptxPresentationModel(**data if "slides" in data else {"slides": data})

    temp_dir = TEMP_FILE_SERVICE.create_temp_dir()
    creator = PptxPresentationCreator(pptx_model, temp_dir)

    await creator.create_ppt()
    creator.save(out_path)


if __name__ == "__main__":
    asyncio.run(
        json_to_pptx(
            "slides.json",
            "output.pptx"
        )
    )
