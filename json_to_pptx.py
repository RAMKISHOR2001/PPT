from models.pptx_models import (
    PptxPresentationModel,
    PptxSlideModel,
    PptxTextBoxModel,
    PptxParagraphModel,
    PptxFontModel,
    PptxPositionModel,
    PptxFillModel,
)

def json_to_pptx_model(data: dict) -> PptxPresentationModel:
    slides = []

    for slide in data["slides"]:
        shapes = []

        for shape in slide["shapes"]:
            if shape["shape_type"] == "textbox":
                paragraphs = []
                for p in shape["paragraphs"]:
                    paragraphs.append(
                        PptxParagraphModel(
                            text=p.get("text"),
                            font=PptxFontModel(**p.get("font", {})),
                            alignment=p.get("alignment"),
                            line_height=p.get("line_height"),
                        )
                    )

                shapes.append(
                    PptxTextBoxModel(
                        position=PptxPositionModel(**shape["position"]),
                        text_wrap=shape.get("text_wrap", True),
                        paragraphs=paragraphs,
                    )
                )

        slides.append(
            PptxSlideModel(
                background=PptxFillModel(**slide["background"])
                if slide.get("background")
                else None,
                note=slide.get("note"),
                shapes=shapes,
            )
        )

    return PptxPresentationModel(slides=slides)
