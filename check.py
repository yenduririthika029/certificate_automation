from pptx import Presentation
from certificate_automation import OUTPUT_DIR, TEMPLATE_FILE

for path in [TEMPLATE_FILE, next(OUTPUT_DIR.glob("*.pptx"))]:
    print("\nFILE:", path.name)
    for slide in Presentation(path).slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                print("BOX:", repr(shape.text))
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        print("   piece:", repr(r.text), "size:", r.font.size)