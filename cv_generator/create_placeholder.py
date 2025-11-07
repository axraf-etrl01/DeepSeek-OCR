"""
Create placeholder images for the CV
"""
from PIL import Image, ImageDraw, ImageFont

def create_profile_photo():
    """Create a placeholder profile photo"""
    # Create a 400x600 pixel image (4x6 cm at 96 DPI)
    width, height = 400, 600
    img = Image.new('RGB', (width, height), color='#4A90E2')
    
    draw = ImageDraw.Draw(img)
    
    # Draw a circle for the face
    circle_radius = 120
    circle_center = (width // 2, height // 2 - 50)
    draw.ellipse(
        [circle_center[0] - circle_radius, circle_center[1] - circle_radius,
         circle_center[0] + circle_radius, circle_center[1] + circle_radius],
        fill='#FFFFFF'
    )
    
    # Draw text
    try:
        # Try to use a default font, fallback to default if not available
        font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 40)
    except:
        font = ImageFont.load_default()
    
    text = "PHOTO"
    # Get text bounding box
    bbox = draw.textbbox((0, 0), text, font=font)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]
    text_position = ((width - text_width) // 2, height - 100)
    
    draw.text(text_position, text, fill='#FFFFFF', font=font)
    
    # Save the image
    img.save('/vercel/sandbox/cv_generator/assets/profile_photo.png')
    print("Profile photo created successfully!")

def create_logo():
    """Create a placeholder company logo"""
    width, height = 300, 300
    img = Image.new('RGB', (width, height), color='#FFFFFF')
    
    draw = ImageDraw.Draw(img)
    
    # Draw a simple logo design
    # Outer circle
    draw.ellipse([50, 50, 250, 250], outline='#2C3E50', width=8)
    
    # Inner design
    draw.rectangle([120, 80, 180, 220], fill='#3498DB')
    draw.ellipse([100, 100, 200, 200], outline='#E74C3C', width=6)
    
    # Save the image
    img.save('/vercel/sandbox/cv_generator/assets/logo.png')
    print("Logo created successfully!")

if __name__ == "__main__":
    create_profile_photo()
    create_logo()
