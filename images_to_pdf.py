from PIL import Image
import sys


def main() -> int:
    image_paths = sys.argv[1:-1]
    pdf_path = sys.argv[-1] if len(sys.argv) > 1 else None

    if not image_paths or not pdf_path:
        raise SystemExit("Usage: python images_to_pdf.py <image1> <image2> ... <output.pdf>")

    opened = []
    converted = []

    try:
        for image_path in image_paths:
            image = Image.open(image_path)
            opened.append(image)

            if "A" in image.getbands():
                rgb = Image.new("RGB", image.size, "white")
                rgb.paste(image, mask=image.getchannel("A"))
                converted.append(rgb)
            else:
                converted.append(image.convert("RGB"))

        first, rest = converted[0], converted[1:]
        first.save(pdf_path, save_all=True, append_images=rest, resolution=150.0)
        return 0
    finally:
        for image in opened:
            image.close()
        for image in converted:
            image.close()


if __name__ == "__main__":
    raise SystemExit(main())
