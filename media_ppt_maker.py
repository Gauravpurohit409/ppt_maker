"""
Media PPT Maker - Create PowerPoint presentations for media/billboard locations
Matches the format of demo.pptx with image on left, info panel on right, and bottom bar.
"""

import os
from pathlib import Path
from typing import Optional, List, Dict, Any
from dataclasses import dataclass, field

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


@dataclass
class MediaSlideData:
    """Data for a single media location slide"""
    image_path: str
    location_description: str = ""
    visibility_category: str = ""
    target_group: str = ""
    media_location_url: str = ""
    availability: str = "Imm"  # "Imm" for immediate, or date like "15th Dec."
    notes: str = ""


@dataclass
class MediaPPTConfig:
    """Configuration for the media presentation"""
    # Slide dimensions (16:9 widescreen)
    slide_width: float = 13.333
    slide_height: float = 7.5
    
    # Main image area
    image_left: float = 0.0
    image_top: float = 0.0
    image_width: float = 10.22
    image_height: float = 7.03
    
    # Logo (top right)
    logo_path: Optional[str] = None
    logo_left: float = 10.94
    logo_top: float = 0.35
    logo_width: float = 1.67
    logo_height: float = 0.59
    
    # Info panel (right side)
    info_left: float = 10.22
    info_top: float = 1.58
    info_width: float = 3.12
    info_height: float = 2.83
    
    # Availability badge (above image)
    avail_left: float = 8.29
    avail_top: float = 0.20
    avail_width: float = 1.71
    avail_height: float = 0.48
    
    # Bottom bar
    bottom_bar_left: float = 0.0
    bottom_bar_top: float = 7.03
    bottom_bar_width: float = 13.34
    bottom_bar_height: float = 0.47
    
    # Colors
    bottom_bar_color: str = "#1F4E79"  # Dark blue
    avail_badge_color: str = "#70AD47"  # Green for immediate
    info_panel_color: str = "#FFFFFF"  # White background
    text_color: str = "#000000"
    
    # Fonts
    font_name: str = "Arial"
    info_font_size: int = 10
    bottom_bar_font_size: int = 12
    avail_font_size: int = 11
    
    # Cover slide
    cover_image_path: Optional[str] = None
    
    # Thank you slide
    add_thank_you_slide: bool = True
    thank_you_image_path: Optional[str] = None
    thank_you_text: str = "Thank You"


class MediaPPTMaker:
    """Create PowerPoint presentations for media/billboard locations"""
    
    SUPPORTED_FORMATS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif', '.webp'}
    
    def __init__(self, config: Optional[MediaPPTConfig] = None):
        self.config = config or MediaPPTConfig()
        self.prs = None
        self._initialize_presentation()
    
    def _initialize_presentation(self):
        """Initialize a new presentation"""
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.config.slide_width)
        self.prs.slide_height = Inches(self.config.slide_height)
    
    def _hex_to_rgb(self, hex_color: str) -> RGBColor:
        """Convert hex color to RGBColor"""
        hex_color = hex_color.lstrip('#')
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return RGBColor(r, g, b)
    
    def _add_rectangle(self, slide, left: float, top: float, width: float, height: float,
                       fill_color: Optional[str] = None, text: str = "",
                       font_size: int = 12, font_color: str = "#FFFFFF",
                       bold: bool = False, align: PP_ALIGN = PP_ALIGN.LEFT):
        """Add a rectangle shape with optional text"""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(left), Inches(top),
            Inches(width), Inches(height)
        )
        
        if fill_color:
            shape.fill.solid()
            shape.fill.fore_color.rgb = self._hex_to_rgb(fill_color)
        else:
            shape.fill.background()
        
        shape.line.fill.background()  # No border
        
        if text:
            tf = shape.text_frame
            tf.word_wrap = True
            tf.auto_size = None
            
            # Clear default paragraph
            p = tf.paragraphs[0]
            p.text = text
            p.font.size = Pt(font_size)
            p.font.name = self.config.font_name
            p.font.color.rgb = self._hex_to_rgb(font_color)
            p.font.bold = bold
            p.alignment = align
        
        return shape
    
    def _add_info_panel(self, slide, data: MediaSlideData):
        """Add the info panel with visibility, target group, and media location"""
        # Calculate height based on content
        base_height = 2.5
        if data.notes:
            base_height += 1.5
        
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(self.config.info_left),
            Inches(self.config.info_top),
            Inches(self.config.info_width),
            Inches(base_height)
        )
        
        shape.fill.solid()
        shape.fill.fore_color.rgb = self._hex_to_rgb(self.config.info_panel_color)
        shape.line.fill.background()
        
        tf = shape.text_frame
        tf.word_wrap = True
        tf.auto_size = None
        
        # Visibility Category
        p = tf.paragraphs[0]
        p.text = f"Visibility Category:- {data.visibility_category}"
        p.font.size = Pt(self.config.info_font_size)
        p.font.name = self.config.font_name
        p.font.color.rgb = self._hex_to_rgb(self.config.text_color)
        p.font.bold = True
        
        # Target Group
        p = tf.add_paragraph()
        p.text = f"Target Group:- {data.target_group}"
        p.font.size = Pt(self.config.info_font_size)
        p.font.name = self.config.font_name
        p.font.color.rgb = self._hex_to_rgb(self.config.text_color)
        p.font.bold = False
        
        # Media Location
        p = tf.add_paragraph()
        p.text = f"Media Location:- {data.media_location_url}"
        p.font.size = Pt(self.config.info_font_size - 1)
        p.font.name = self.config.font_name
        p.font.color.rgb = self._hex_to_rgb("#0066CC")  # Blue for link
        p.font.bold = False
        
        # Notes if present
        if data.notes:
            p = tf.add_paragraph()
            p.text = f"Note:- {data.notes}"
            p.font.size = Pt(self.config.info_font_size - 1)
            p.font.name = self.config.font_name
            p.font.color.rgb = self._hex_to_rgb(self.config.text_color)
            p.font.bold = False
    
    def add_cover_slide(self, image_path: str):
        """Add a full-slide cover image"""
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Cover image not found: {image_path}")
        
        slide_layout = self.prs.slide_layouts[6]  # Blank
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Full slide image
        slide.shapes.add_picture(
            image_path,
            Inches(0), Inches(0),
            Inches(self.config.slide_width),
            Inches(self.config.slide_height)
        )
        
        return slide
    
    def add_media_slide(self, data: MediaSlideData):
        """Add a media location slide"""
        if not os.path.exists(data.image_path):
            raise FileNotFoundError(f"Image not found: {data.image_path}")
        
        slide_layout = self.prs.slide_layouts[6]  # Blank
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Main image (left side)
        slide.shapes.add_picture(
            data.image_path,
            Inches(self.config.image_left),
            Inches(self.config.image_top),
            Inches(self.config.image_width),
            Inches(self.config.image_height)
        )
        
        # Logo (top right) if configured
        if self.config.logo_path and os.path.exists(self.config.logo_path):
            slide.shapes.add_picture(
                self.config.logo_path,
                Inches(self.config.logo_left),
                Inches(self.config.logo_top),
                Inches(self.config.logo_width),
                Inches(self.config.logo_height)
            )
        
        # Availability badge
        avail_color = self.config.avail_badge_color if data.availability.lower() == "imm" else "#FFC000"
        self._add_rectangle(
            slide,
            self.config.avail_left, self.config.avail_top,
            self.config.avail_width, self.config.avail_height,
            fill_color=avail_color,
            text=data.availability,
            font_size=self.config.avail_font_size,
            font_color="#FFFFFF",
            bold=True,
            align=PP_ALIGN.CENTER
        )
        
        # Info panel
        self._add_info_panel(slide, data)
        
        # Bottom bar with location description
        self._add_rectangle(
            slide,
            self.config.bottom_bar_left, self.config.bottom_bar_top,
            self.config.bottom_bar_width, self.config.bottom_bar_height,
            fill_color=self.config.bottom_bar_color,
            text=data.location_description,
            font_size=self.config.bottom_bar_font_size,
            font_color="#FFFFFF",
            bold=False,
            align=PP_ALIGN.CENTER
        )
        
        return slide
    
    def add_thank_you_slide(self, image_path: Optional[str] = None, text: str = "Thank You"):
        """Add a thank you slide"""
        slide_layout = self.prs.slide_layouts[6]  # Blank
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Background image if provided
        if image_path and os.path.exists(image_path):
            slide.shapes.add_picture(
                image_path,
                Inches(0.3), Inches(0.26),
                Inches(12.70), Inches(6.98)
            )
        
        # Thank you text
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.32), Inches(3.12),
            Inches(12.70), Inches(1.25)
        )
        shape.fill.background()
        shape.line.fill.background()
        
        tf = shape.text_frame
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(60)
        p.font.name = self.config.font_name
        p.font.color.rgb = self._hex_to_rgb("#1F4E79")
        p.font.bold = True
        p.alignment = PP_ALIGN.CENTER
        
        return slide
    
    def create_from_data(self, slides_data: List[MediaSlideData], output_path: str = "output.pptx",
                         cover_image: Optional[str] = None) -> str:
        """
        Create presentation from a list of MediaSlideData objects.
        
        Args:
            slides_data: List of MediaSlideData with image paths and info
            output_path: Output file path
            cover_image: Optional cover slide image
            
        Returns:
            Path to created presentation
        """
        self._initialize_presentation()
        
        # Add cover slide
        if cover_image:
            self.add_cover_slide(cover_image)
        elif self.config.cover_image_path:
            self.add_cover_slide(self.config.cover_image_path)
        
        # Add media slides
        for data in slides_data:
            try:
                self.add_media_slide(data)
            except FileNotFoundError as e:
                print(f"Warning: Skipping slide - {e}")
        
        # Add thank you slide
        if self.config.add_thank_you_slide:
            self.add_thank_you_slide(
                self.config.thank_you_image_path,
                self.config.thank_you_text
            )
        
        self.prs.save(output_path)
        return output_path
    
    def create_from_file(self, file_path: str, output_path: str = "output.pptx") -> str:
        """
        Create presentation from a CSV or text file.
        
        CSV format:
        image_path,location_description,visibility_category,target_group,media_location_url,availability,notes
        
        Text format (pipe-separated):
        image_path | location_description | visibility_category | target_group | media_url | availability
        
        Args:
            file_path: Path to input file
            output_path: Output file path
            
        Returns:
            Path to created presentation
        """
        import csv
        
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Input file not found: {file_path}")
        
        slides_data = []
        
        with open(file_path, 'r') as f:
            # Detect format
            first_line = f.readline().strip()
            f.seek(0)
            
            if ',' in first_line and '|' not in first_line:
                # CSV format
                reader = csv.DictReader(f)
                for row in reader:
                    slides_data.append(MediaSlideData(
                        image_path=row.get('image_path', ''),
                        location_description=row.get('location_description', ''),
                        visibility_category=row.get('visibility_category', ''),
                        target_group=row.get('target_group', ''),
                        media_location_url=row.get('media_location_url', ''),
                        availability=row.get('availability', 'Imm'),
                        notes=row.get('notes', '')
                    ))
            else:
                # Pipe-separated format
                for line in f:
                    line = line.strip()
                    if not line or line.startswith('#'):
                        continue
                    
                    parts = [p.strip() for p in line.split('|')]
                    if len(parts) >= 1:
                        data = MediaSlideData(image_path=parts[0])
                        if len(parts) > 1:
                            data.location_description = parts[1]
                        if len(parts) > 2:
                            data.visibility_category = parts[2]
                        if len(parts) > 3:
                            data.target_group = parts[3]
                        if len(parts) > 4:
                            data.media_location_url = parts[4]
                        if len(parts) > 5:
                            data.availability = parts[5]
                        if len(parts) > 6:
                            data.notes = parts[6]
                        slides_data.append(data)
        
        return self.create_from_data(slides_data, output_path)
    
    def save(self, output_path: str = "output.pptx") -> str:
        """Save the current presentation"""
        self.prs.save(output_path)
        return output_path


def create_sample_input_file():
    """Create a sample input file for testing"""
    sample_content = """# Media Location PPT Input File
# Format: image_path | location_description | visibility_category | target_group | media_url | availability | notes
#
# Example entries:

# /path/to/image1.jpg | Marine Drive At Junction, 20x20, ET, F-Lit | A+ | HNI Young Families | https://maps.app.goo.gl/xxx | Imm
# /path/to/image2.jpg | Pedder Road, before Kemps Corner, 20x20, MT | B | Investing Professionals | https://maps.app.goo.gl/yyy | 15th Dec.
"""
    
    with open("media_slides.txt", "w") as f:
        f.write(sample_content)
    
    print("Created sample input file: media_slides.txt")


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="Create Media Location PowerPoint")
    parser.add_argument("input", nargs="?", help="Input file (CSV or pipe-separated)")
    parser.add_argument("-o", "--output", default="media_output.pptx", help="Output file path")
    parser.add_argument("--cover", help="Cover slide image path")
    parser.add_argument("--logo", help="Logo image path for slides")
    parser.add_argument("--no-thank-you", action="store_true", help="Skip thank you slide")
    parser.add_argument("--sample", action="store_true", help="Create sample input file")
    
    args = parser.parse_args()
    
    if args.sample:
        create_sample_input_file()
    elif args.input:
        config = MediaPPTConfig(
            logo_path=args.logo,
            add_thank_you_slide=not args.no_thank_you
        )
        
        maker = MediaPPTMaker(config)
        
        if args.cover:
            config.cover_image_path = args.cover
        
        result = maker.create_from_file(args.input, args.output)
        print(f"Presentation created: {result}")
    else:
        parser.print_help()
