from docx import Document
from PIL import Image
import io

def compress_image(image_data, quality=85):
    """Compress an image using Pillow."""
    image = Image.open(io.BytesIO(image_data))
    
    # Convert image to RGB mode if it's not already
    if image.mode != 'RGB':
        image = image.convert('RGB')
    
    output_buffer = io.BytesIO()
    # Save the image in JPEG format with the specified quality
    image.save(output_buffer, format='JPEG', quality=quality)
    return output_buffer.getvalue()

def compress_images_in_docx(doc_path, output_path, quality=85):
    """Compress all images in a Word document and save it to a new file."""
    doc = Document(doc_path)
    
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            img_part = rel._target
            new_image_bytes = compress_image(img_part.blob, quality)
            img_part._blob = new_image_bytes
    
    doc.save(output_path)


if __name__ == "__main__":
    input_word_file = '1.docx'  # Path to your input Word document
    output_word_file = '2.docx'  # Path where you want to save the compressed Word document
    quality = 96  # Quality setting for compression (1-100)
    
    try:
        compress_images_in_docx(input_word_file, output_word_file, quality)
        print(f"Images compressed successfully. Output saved to {output_word_file}")
    except Exception as e:
        print(f"An error occurred: {e}")