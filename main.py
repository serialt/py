from docx import Document
from PIL import Image
import io
import argparse
import sys
import os

def compress_image(image_data, quality=85):
    """Compress an image using Pillow."""
    try:
        image = Image.open(io.BytesIO(image_data))
        
        # Convert to RGB if needed (e.g., for PNG with alpha)
        if image.mode not in ('RGB', 'RGBA'):
            image = image.convert('RGB')
        elif image.mode == 'RGBA':
            # Create white background for transparent images
            bg = Image.new('RGB', image.size, (255, 255, 255))
            bg.paste(image, mask=image.split()[-1])  # Use alpha channel as mask
            image = bg
        elif image.mode == 'RGB':
            pass  # Already good

        output_buffer = io.BytesIO()
        image.save(output_buffer, format='JPEG', quality=quality, optimize=True)
        return output_buffer.getvalue()
    except Exception as e:
        print(f"Error compressing image: {e}")
        # Return original if compression fails
        return image_data


def compress_images_in_docx(doc_path, output_path, quality=85):
    """Compress all images in a Word document and save it to a new file."""
    if not os.path.exists(doc_path):
        raise FileNotFoundError(f"Input file not found: {doc_path}")

    doc = Document(doc_path)
    
    # Traverse all relationships to find images
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            img_part = rel._target
            print(f"Compressing image: {img_part.partname}...")
            new_image_bytes = compress_image(img_part.blob, quality)
            img_part._blob = new_image_bytes  # Replace blob with compressed data
    
    doc.save(output_path)
    print(f"Document saved to: {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Compress images in a Word (.docx) document to reduce file size.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter
    )
    
    parser.add_argument(
        'input', 
        help='Path to the input Word document (.docx)'
    )
    
    parser.add_argument(
        '-o', '--output', 
        help='Path to save the compressed Word document (default: adds _compressed suffix)'
    )
    
    parser.add_argument(
        '-q', '--quality', 
        type=int, 
        default=85, 
        choices=range(1, 101),
        metavar="[1-100]",
        help='JPEG quality for compressed images (higher = better quality, larger size)'
    )

    parser.add_argument(
        '--verbose', '-v',
        action='store_true',
        help='Enable verbose output'
    )

    args = parser.parse_args()

    # 自动设置输出路径
    if args.output is None:
        name, ext = os.path.splitext(args.input)
        args.output = f"{name}_compressed{ext}"

    # 检查输入输出是否相同
    if os.path.abspath(args.input) == os.path.abspath(args.output):
        print("Error: Input and output files cannot be the same.", file=sys.stderr)
        sys.exit(1)

    try:
        print(f"Compressing images in '{args.input}'...")
        print(f"Quality: {args.quality}")
        print(f"Output: {args.output}")
        
        compress_images_in_docx(args.input, args.output, args.quality)
        
        # 获取文件大小对比
        orig_size = os.path.getsize(args.input)
        new_size = os.path.getsize(args.output)
        print(f"✅ Success!")
        print(f"   Original size: {orig_size:,} bytes")
        print(f"   New size:      {new_size:,} bytes")
        print(f"   Reduced by:    {((orig_size - new_size) / orig_size * 100):.1f}%")
        
    except FileNotFoundError as e:
        print(f"❌ File not found: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"❌ An error occurred: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()