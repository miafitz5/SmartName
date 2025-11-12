import argparse
import requests
from pypdf import PdfReader
import sys
from pathlib import Path
from docx import Document
from pptx import Presentation
import base64
from pdf2image import convert_from_path
from io import BytesIO
import re



def apply_casing(suggested, casingSelection):
    match casingSelection:
        case 1:
            return "".join(c if c.isalnum() or c == "_" else "_" for c in suggested.lower()).strip("_") or "rename_me"
        case 2:
            return "".join(c if c.isalnum() or c == "-" else "-" for c in suggested.lower()).strip("-") or "rename-me"
        case 3:
            return "".join(w.capitalize() if i != 0 else w.lower() for i, w in enumerate(re.split(r'[^a-zA-Z0-9]+', suggested.strip())) if w) or "renameMe"
        case 4:
            return "".join(w.capitalize() for w in re.split(r'[^a-zA-Z0-9]+', suggested.strip()) if w) or "RenameMe"
        case 5:
            return re.sub(r'\s+', ' ', re.sub(r'[^a-zA-Z0-9]+', ' ', suggested.lower())).strip() or "rename me"
        case 6:
            return " ".join(w.capitalize() for w in re.split(r'[^a-zA-Z0-9]+', suggested.strip()) if w) or "Rename Me"
        case _:
            while True:
                casingSelection = int(input("Choose 1–6: "))
                if 1 <= casingSelection <= 6:
                    break
                print("Invalid choice, try again.")


def sanitize_filename(response, file, casingSelection):
    data = response.json() 
    suggested = response.json().get('response', 'rename-me').strip()
    safe = apply_casing(suggested, casingSelection)
    new_name = safe + str(file.suffix)

    return new_name



def call_ollama_vision(file, model, execute, imageData, casingSelection, isDir):
    prompt = f"Generate ONE descriptive filename (2-5 words, snake_case, no extension) for the image provided"
    response = requests.post(
        'http://localhost:11434/api/generate',
        json={'model': model, 'prompt': prompt, 'images':imageData, 'stream':False},
        #timeout = 15
    )

    new_name = sanitize_filename(response, file, casingSelection)

    if isDir:
        if execute:
            file.rename(file.with_name(new_name))
            print(f"Renamed to {new_name}")
        else: # dry-run part
            print(f'DRY RUN: would rename "{file.name}" to "{new_name}"')
    else:
        if execute:
            file.rename(file.with_name(new_name))
            print(f"Renamed to {new_name}")
        else: # dry-run part
            print(f'DRY RUN: would rename "{file.name}" to "{new_name}"')
            print('Add --execute to apply')
        



def call_ollama_text(file, model, execute, text, casingSelection, isDir):
    prompt = f"Generate ONE descriptive filename (2-5 words, snake_case, no extension) for\n\n{text}"
    response = requests.post(
        'http://localhost:11434/api/generate',
        json={'model': model, 'prompt': prompt, 'stream':False},
        #timeout = 15
    )

    new_name = sanitize_filename(response, file, casingSelection)

    if isDir:
        if execute:
            file.rename(file.with_name(new_name))
            print(f"Renamed to {new_name}")
        else: # dry-run part
            print(f'DRY RUN: would rename "{file.name}" to "{new_name}"')
    else:
        if execute:
            file.rename(file.with_name(new_name))
            print(f"Renamed to {new_name}")
        else: # dry-run part
            print(f'DRY RUN: would rename "{file.name}" to "{new_name}"')
            print('Add --execute to apply')



def pdf_type(file):
    reader = PdfReader(file)
    for page in reader.pages:
        text = page.extract_text()
        if text and text.strip():
            return True
    return False



def extract_pdf_text(file):
    text = PdfReader(file).pages[0].extract_text()[:2000]

    return text



def extract_pdf_images(file):
    images = convert_from_path(file, first_page=1, last_page=1)
    image = images[0]
    buffered = BytesIO()
    image.save(buffered, format='PNG')
    imageBytes = buffered.getvalue()
    return [base64.b64encode(imageBytes).decode("utf-8")]



def extract_docx_content(file):
    doc = Document(file)
    text = []

    for par in doc.paragraphs:
        text.append(par.text)
    
    fullText = "\n".join(text)

    return fullText



def extract_pptx_content(file):
    pres = Presentation(file)
    text = []

    for slide in pres.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    text.append(paragraph.text)

    fullText = "\n".join(text)

    return fullText



def extract_image(file):
    imageData = []
    with open(file, "rb") as f:
        imageData.append(base64.b64encode(f.read()).decode("utf-8"))
    
    return imageData



def extract_video_frame():
    print()



def extract_text_snippet(file):
    with open(file, 'r', encoding='utf-8', errors='ignore') as f:
        text = f.read(2000)
    
    return text



def main():
    parser = argparse.ArgumentParser(description='Rename a file with Ollama.')
    parser.add_argument('path', help='Path to file or directory')
    parser.add_argument('--model', default='gemma3:4b', help='Ollama model')
    parser.add_argument('--execute', action='store_true', help='Actually rename the file')
    parser.add_argument('--case', default='snake_case', help='File name casing')

    args = parser.parse_args()

    path = Path(args.path)

    if not path.exists():
        print(f"Error: Path '{path}' does not exist.", file=sys.stderr)
        sys.exit(1)
    
    while True:
        try: 
            casingSelection = int(input("----------------------\nWelcome to AI Renamer!\nThis tool can help you rename any file or directory through the CLI!\nStart by choosing one of 6 casing options for your file(s):\n1. snake_case\n2. kebab-case\n3. camelCase\n4. PascalCase\n5. lower case with spaces\n6. Title Case With Spaces\nSelection Number (1-6): "
            ))
            if 1 <= casingSelection <= 6:
                break  # valid number, exit loop
            print("Invalid choice, please enter a number from 1 to 6.")
        except ValueError:
            print("Invalid input, please enter a number from 1 to 6.")
    
    isDir = path.is_dir()

    if path.is_file():

        fileExtension = str(path.suffix).lower()

        match fileExtension:
            case '.jpg' | '.png':
                call_ollama_vision(path, 'gemma3:4b', args.execute, extract_image(path), casingSelection, isDir)
            case '.pdf':
                if pdf_type(path):
                    call_ollama_text(path, args.model, args.execute, extract_pdf_text(path), casingSelection, isDir)
                else:
                    call_ollama_vision(path, 'gemma3:4b', args.execute, extract_pdf_images(path), casingSelection, isDir)
            case '.docx':
                call_ollama_text(path, args.model, args.execute, extract_docx_content(path), casingSelection, isDir)
            case '.pptx':
                call_ollama_text(path, args.model, args.execute, extract_pptx_content(path), casingSelection, isDir)
            case '.py' | '.js' | '.md' | '.ipynb':
                call_ollama_text(path, args.model, args.execute, extract_text_snippet(path), casingSelection, isDir)            
            case '.mp4' | '.mov':
                print("bonus")
            case _:
                print("Unsupported file type")

    elif path.is_dir():

        if not args.execute:
            print('Add --execute to apply after seeing the directory file suggestions')

        for file in path.iterdir():

            if file.is_file():

                fileExtension = str(file.suffix).lower()

                match fileExtension:
                    case '.jpg' | '.png':
                        call_ollama_vision(file, 'gemma3:4b', args.execute, extract_image(file), casingSelection, isDir)
                    case '.pdf':
                        if pdf_type(file):
                            call_ollama_text(file, args.model, args.execute, extract_pdf_text(file), casingSelection, isDir)
                        else:
                            call_ollama_vision(file, 'gemma3:4b', args.execute, extract_pdf_images(file), casingSelection, isDir)
                    case '.docx':
                        call_ollama_text(file, args.model, args.execute, extract_docx_content(file), casingSelection, isDir)
                    case '.pptx':
                        call_ollama_text(file, args.model, args.execute, extract_pptx_content(file), casingSelection, isDir)
                    case '.py' | '.js' | '.md' | '.ipynb':
                        call_ollama_text(file, args.model, args.execute, extract_text_snippet(file), casingSelection, isDir)   
                    case '.mp4' | '.mov':
                        print("bonus")
                    case _:
                        print("Unsupported file type")



if __name__ == "__main__":
    main()