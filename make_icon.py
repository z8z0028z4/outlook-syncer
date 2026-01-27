from PIL import Image, ImageDraw

def create_icon_file(path):
    size = (64, 64)
    image = Image.new('RGBA', size, (255, 255, 255, 0))
    draw = ImageDraw.Draw(image)
    
    # Draw Blue Circle background
    draw.ellipse((2, 2, 62, 62), fill="#0078D4", outline=None)
    
    # Draw Sync Arrows (White)
    # Arrow 1 (Top arc)
    draw.arc((14, 14, 50, 50), start=30, end=150, fill="white", width=4)
    # Arrow head 1
    draw.polygon([(46, 26), (54, 26), (50, 36)], fill="white")

    # Arrow 2 (Bottom arc)
    draw.arc((14, 14, 50, 50), start=210, end=330, fill="white", width=4)
    # Arrow head 2
    draw.polygon([(18, 38), (10, 38), (14, 28)], fill="white")
    
    # Envelope suggestion (simplified) in center
    # draw.rectangle((24, 28, 40, 36), outline="white", width=2)
    # draw.line((24, 28, 32, 34), fill="white", width=2)
    # draw.line((32, 34, 40, 28), fill="white", width=2)

    image.save(path)
    print(f"Icon saved to {path}")
    
    ico_path = path.replace(".png", ".ico")
    image.save(ico_path, format='ICO', sizes=[(64, 64)])
    print(f"Icon saved to {ico_path}")

if __name__ == "__main__":
    create_icon_file("icon.png")
