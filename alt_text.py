import os
import re
from openpyxl import load_workbook  # type: ignore
from transformers import BlipProcessor, BlipForConditionalGeneration, pipeline  # type: ignore
from PIL import Image  # type: ignore
import torch  # type: ignore

# Load BLIP model
processor = BlipProcessor.from_pretrained("Salesforce/blip-image-captioning-base")
model = BlipForConditionalGeneration.from_pretrained("Salesforce/blip-image-captioning-base")
device = "cuda" if torch.cuda.is_available() else "cpu"
model.to(device)

# Load BART model for paraphrasing
refiner = pipeline("summarization", model="facebook/bart-large-cnn")

# Remove repeated words
def clean_repetitions(text):
    if not text:
        return text
    text = re.sub(r'\b(\w+)( \1\b)+', r'\1', text)
    text = re.sub(r'(\b\w+\b(?: \b\w+\b){1,3})( \1)+', r'\1', text)
    return text.strip()

# Check for repeated words
def has_repeated_words_or_phrases(text):
    if not text:
        return False
    basic_pattern = r'\b(\w+)( \1\b)+'
    phrase_pattern = r'(\b\w+\b(?: \b\w+\b){1,3})( \1)+'
    return bool(re.search(basic_pattern, text.lower())) or bool(re.search(phrase_pattern, text.lower()))


def generate_alt_text(image_path):
    try:
        image = Image.open(image_path).convert("RGB")
        if image.size[0] < 50 or image.size[1] < 50:
            return "Decorative icon"

        inputs = processor(images=image, return_tensors="pt").to(device)
        out = model.generate(**inputs, max_length=20, num_beams=5)
        caption = processor.decode(out[0], skip_special_tokens=True)

        if len(caption.split()) < 3 or any(word in caption.lower() for word in ["image", "photo", "picture"]):
            return "Generic image"

        return caption
    except Exception as e:
        print(f"Error generating alt text for {image_path}: {e}")
        return "Alt text unavailable"

# Paraphrase using BART
def refine_with_bart(caption):
    if not caption:
        return ""
    try:
        result = refiner(caption, max_length=20, min_length=5, do_sample=False)[0]["summary_text"]
        return result.strip()
    except Exception as e:
        print(f"Refinement failed: {e}")
        return caption

# Update Excel with alt texts
def update_excel_with_alt_text(excel_file, images_root_folder):
    wb = load_workbook(excel_file)
    sheet = wb.active

    for row in sheet.iter_rows(min_row=2):  # Skip header
        image_url_cell = row[0].value
        alt_text_cell = row[1]
        page_url_cell = row[2].value

        try:
            if not image_url_cell or not page_url_cell:
                continue

            filename = image_url_cell.split("/")[-1].split("?")[0]
            folder = page_url_cell.rstrip("/").split("/")[-1] or "home"
            folder = folder.replace("?", "").replace("/", "-")
            local_path = os.path.join(images_root_folder, folder, filename)

            if os.path.exists(local_path):
                caption = generate_alt_text(local_path)
                cleaned_caption = clean_repetitions(caption)

                if has_repeated_words_or_phrases(caption):
                    refined_caption =  refine_with_bart(cleaned_caption)
                else:
                    refined_caption = cleaned_caption

                alt_text_cell.value = refined_caption
                print(f"Updated alt text for {filename}: {refined_caption}")
            else:
                print(f"Image not found: {local_path}")
        except Exception as e:
            print(f"Error processing row: {e}")

    wb.save(excel_file)
    print("Excel updated with refined alt texts.")

if __name__ == "__main__":
    update_excel_with_alt_text("image_data.xlsx", "images")
