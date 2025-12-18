"""
PPT Maker - Create PowerPoint presentations from images
A fully customizable solution for generating presentations from image files.
"""

import os
from pathlib import Path
from typing import Optional, List, Dict, Any, Union
from dataclasses import dataclass, field
from enum import Enum

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


class ImagePosition(Enum):
    """Predefined image positions on slide"""
    CENTER = "center"
    TOP_LEFT = "top_left"
    TOP_RIGHT = "top_right"
    BOTTOM_LEFT = "bottom_left"
    BOTTOM_RIGHT = "bottom_right"
    FULL_SLIDE = "full_slide"
    CUSTOM = "custom"


class SlideLayout(Enum):
    """Slide layout options"""
    BLANK = 6
    TITLE_ONLY = 5
    TITLE_AND_CONTENT = 1


@dataclass
class SlideConfig:
    """Configuration for individual slide"""
    title: Optional[str] = None
    subtitle: Optional[str] = None
    image_position: ImagePosition = ImagePosition.CENTER
    custom_position: Optional[Dict[str, float]] = None  # {"left": 1, "top": 1, "width": 8, "height": 6}
    background_color: Optional[str] = None  # Hex color like "#FFFFFF"
    title_font_size: int = 32
    title_font_color: Optional[str] = None
    title_bold: bool = True
    maintain_aspect_ratio: bool = True
    add_border: bool = False
    border_color: str = "#000000"
    border_width: float = 1.0


@dataclass
class PresentationConfig:
    """Global presentation configuration"""
    # Slide dimensions (default: widescreen 16:9)
    slide_width: float = 13.333  # inches
    slide_height: float = 7.5    # inches
    
    # Default image settings
    default_image_width: float = 10.0   # inches
    default_image_height: float = 6.0   # inches
    default_position: ImagePosition = ImagePosition.CENTER
    
    # Margins
    margin_left: float = 0.5
    margin_top: float = 0.5
    margin_right: float = 0.5
    margin_bottom: float = 0.5
    
    # Title settings
    default_title_font: str = "Arial"
    default_title_size: int = 32
    default_title_color: str = "#000000"
    default_title_bold: bool = True
    
    # Background
    default_background_color: Optional[str] = None
    
    # Add title slide
    add_title_slide: bool = False
    presentation_title: str = "Image Presentation"
    presentation_subtitle: str = ""
    
    # Transition (note: python-pptx has limited transition support)
    # Image quality
    maintain_aspect_ratio: bool = True
    
    # Per-slide configurations (index -> SlideConfig)
    slide_configs: Dict[int, SlideConfig] = field(default_factory=dict)


class PPTMaker:
    """Main class for creating PowerPoint presentations from images"""
    
    SUPPORTED_FORMATS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif', '.webp'}
    
    def __init__(self, config: Optional[PresentationConfig] = None):
        """
        Initialize PPT Maker with configuration.
        
        Args:
            config: PresentationConfig object with customization options
        """
        self.config = config or PresentationConfig()
        self.prs = None
        self._initialize_presentation()
    
    def _initialize_presentation(self):
        """Initialize a new presentation with configured dimensions"""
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
    
    def _get_image_dimensions(self, image_path: str, max_width: float, max_height: float, 
                               maintain_aspect: bool = True) -> tuple:
        """
        Calculate image dimensions maintaining aspect ratio if needed.
        
        Returns:
            Tuple of (width, height) in inches
        """
        from PIL import Image
        
        with Image.open(image_path) as img:
            img_width, img_height = img.size
        
        if not maintain_aspect:
            return max_width, max_height
        
        # Calculate aspect ratio
        aspect_ratio = img_width / img_height
        
        # Fit within bounds while maintaining aspect ratio
        if max_width / max_height > aspect_ratio:
            # Height is the limiting factor
            height = max_height
            width = height * aspect_ratio
        else:
            # Width is the limiting factor
            width = max_width
            height = width / aspect_ratio
        
        return width, height
    
    def _calculate_position(self, image_width: float, image_height: float,
                           position: ImagePosition, custom_pos: Optional[Dict] = None) -> tuple:
        """
        Calculate image position on slide.
        
        Returns:
            Tuple of (left, top) in inches
        """
        slide_w = self.config.slide_width
        slide_h = self.config.slide_height
        
        if position == ImagePosition.CUSTOM and custom_pos:
            return custom_pos.get('left', 0), custom_pos.get('top', 0)
        
        if position == ImagePosition.FULL_SLIDE:
            return 0, 0
        
        if position == ImagePosition.CENTER:
            left = (slide_w - image_width) / 2
            top = (slide_h - image_height) / 2
        elif position == ImagePosition.TOP_LEFT:
            left = self.config.margin_left
            top = self.config.margin_top
        elif position == ImagePosition.TOP_RIGHT:
            left = slide_w - image_width - self.config.margin_right
            top = self.config.margin_top
        elif position == ImagePosition.BOTTOM_LEFT:
            left = self.config.margin_left
            top = slide_h - image_height - self.config.margin_bottom
        elif position == ImagePosition.BOTTOM_RIGHT:
            left = slide_w - image_width - self.config.margin_right
            top = slide_h - image_height - self.config.margin_bottom
        else:
            left = (slide_w - image_width) / 2
            top = (slide_h - image_height) / 2
        
        return left, top
    
    def _add_background(self, slide, color: str):
        """Add background color to slide"""
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = self._hex_to_rgb(color)
    
    def _add_title(self, slide, title: str, slide_config: SlideConfig):
        """Add title to slide"""
        # Add a text box for title at top
        left = Inches(self.config.margin_left)
        top = Inches(0.2)
        width = Inches(self.config.slide_width - self.config.margin_left - self.config.margin_right)
        height = Inches(0.8)
        
        textbox = slide.shapes.add_textbox(left, top, width, height)
        tf = textbox.text_frame
        tf.word_wrap = True
        
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(slide_config.title_font_size)
        p.font.bold = slide_config.title_bold
        p.font.name = self.config.default_title_font
        p.alignment = PP_ALIGN.CENTER
        
        if slide_config.title_font_color:
            p.font.color.rgb = self._hex_to_rgb(slide_config.title_font_color)
        else:
            p.font.color.rgb = self._hex_to_rgb(self.config.default_title_color)
    
    def _add_title_slide(self):
        """Add a title slide at the beginning"""
        slide_layout = self.prs.slide_layouts[0]  # Title slide layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        if slide.shapes.title:
            slide.shapes.title.text = self.config.presentation_title
        
        # Find subtitle placeholder
        for shape in slide.placeholders:
            if shape.placeholder_format.idx == 1:  # Subtitle placeholder
                shape.text = self.config.presentation_subtitle
                break
    
    def add_image_slide(self, image_path: str, slide_index: int = -1, 
                        slide_config: Optional[SlideConfig] = None):
        """
        Add a single image slide to the presentation.
        
        Args:
            image_path: Path to the image file
            slide_index: Index of the slide (for config lookup)
            slide_config: Optional per-slide configuration
        """
        # Validate image exists
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Image not found: {image_path}")
        
        # Check supported format
        ext = Path(image_path).suffix.lower()
        if ext not in self.SUPPORTED_FORMATS:
            raise ValueError(f"Unsupported image format: {ext}")
        
        # Get slide config
        config = slide_config or self.config.slide_configs.get(slide_index, SlideConfig())
        
        # Create slide
        slide_layout = self.prs.slide_layouts[SlideLayout.BLANK.value]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background if specified
        bg_color = config.background_color or self.config.default_background_color
        if bg_color:
            self._add_background(slide, bg_color)
        
        # Calculate image dimensions
        position = config.image_position
        
        if position == ImagePosition.FULL_SLIDE:
            img_width = self.config.slide_width
            img_height = self.config.slide_height
        elif position == ImagePosition.CUSTOM and config.custom_position:
            img_width = config.custom_position.get('width', self.config.default_image_width)
            img_height = config.custom_position.get('height', self.config.default_image_height)
        else:
            max_width = self.config.slide_width - self.config.margin_left - self.config.margin_right
            max_height = self.config.slide_height - self.config.margin_top - self.config.margin_bottom
            
            # Reduce height if title is present
            if config.title:
                max_height -= 1.0  # Reserve space for title
            
            img_width, img_height = self._get_image_dimensions(
                image_path, max_width, max_height,
                config.maintain_aspect_ratio if config.maintain_aspect_ratio else self.config.maintain_aspect_ratio
            )
        
        # Calculate position
        left, top = self._calculate_position(img_width, img_height, position, config.custom_position)
        
        # Adjust top if title present
        if config.title and position != ImagePosition.FULL_SLIDE:
            top = max(top, 1.2)  # Ensure image is below title
        
        # Add image
        slide.shapes.add_picture(
            image_path,
            Inches(left),
            Inches(top),
            Inches(img_width),
            Inches(img_height)
        )
        
        # Add title if specified
        if config.title:
            self._add_title(slide, config.title, config)
        
        return slide
    
    def create_from_file(self, file_path: str, output_path: str = "output.pptx") -> str:
        """
        Create presentation from a file containing image paths.
        
        File format (one path per line):
        /path/to/image1.jpg
        /path/to/image2.png | Title for this slide
        /path/to/image3.jpg | Title | subtitle
        
        Or JSON format for more options:
        {"path": "/path/to/image.jpg", "title": "Title", "position": "center"}
        
        Args:
            file_path: Path to the file containing image paths
            output_path: Output path for the presentation
            
        Returns:
            Path to the created presentation
        """
        import json
        
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Input file not found: {file_path}")
        
        # Reset presentation
        self._initialize_presentation()
        
        # Add title slide if configured
        if self.config.add_title_slide:
            self._add_title_slide()
        
        with open(file_path, 'r') as f:
            lines = f.readlines()
        
        slide_index = 0
        for line in lines:
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            
            # Try JSON format first
            if line.startswith('{'):
                try:
                    data = json.loads(line)
                    image_path = data.get('path', '')
                    slide_config = SlideConfig(
                        title=data.get('title'),
                        subtitle=data.get('subtitle'),
                        image_position=ImagePosition(data.get('position', 'center')),
                        background_color=data.get('background_color'),
                        title_font_size=data.get('title_font_size', 32),
                        title_font_color=data.get('title_font_color'),
                        maintain_aspect_ratio=data.get('maintain_aspect_ratio', True)
                    )
                    if data.get('custom_position'):
                        slide_config.image_position = ImagePosition.CUSTOM
                        slide_config.custom_position = data.get('custom_position')
                except json.JSONDecodeError:
                    image_path = line
                    slide_config = None
            else:
                # Simple format: path | title | subtitle
                parts = [p.strip() for p in line.split('|')]
                image_path = parts[0]
                slide_config = SlideConfig()
                if len(parts) > 1:
                    slide_config.title = parts[1]
                if len(parts) > 2:
                    slide_config.subtitle = parts[2]
            
            try:
                self.add_image_slide(image_path, slide_index, slide_config)
                slide_index += 1
            except (FileNotFoundError, ValueError) as e:
                print(f"Warning: Skipping image - {e}")
        
        # Save presentation
        self.prs.save(output_path)
        return output_path
    
    def create_from_list(self, image_paths: List[str], output_path: str = "output.pptx",
                         titles: Optional[List[str]] = None) -> str:
        """
        Create presentation from a list of image paths.
        
        Args:
            image_paths: List of paths to images
            output_path: Output path for the presentation
            titles: Optional list of titles for each slide
            
        Returns:
            Path to the created presentation
        """
        # Reset presentation
        self._initialize_presentation()
        
        # Add title slide if configured
        if self.config.add_title_slide:
            self._add_title_slide()
        
        for idx, image_path in enumerate(image_paths):
            slide_config = SlideConfig()
            if titles and idx < len(titles):
                slide_config.title = titles[idx]
            
            try:
                self.add_image_slide(image_path, idx, slide_config)
            except (FileNotFoundError, ValueError) as e:
                print(f"Warning: Skipping image - {e}")
        
        # Save presentation
        self.prs.save(output_path)
        return output_path
    
    def create_from_folder(self, folder_path: str, output_path: str = "output.pptx",
                           recursive: bool = False, sort_by: str = "name") -> str:
        """
        Create presentation from all images in a folder.
        
        Args:
            folder_path: Path to the folder containing images
            output_path: Output path for the presentation
            recursive: Whether to search subdirectories
            sort_by: How to sort images - "name", "date", "size"
            
        Returns:
            Path to the created presentation
        """
        if not os.path.isdir(folder_path):
            raise NotADirectoryError(f"Folder not found: {folder_path}")
        
        # Collect images
        image_paths = []
        folder = Path(folder_path)
        
        if recursive:
            for ext in self.SUPPORTED_FORMATS:
                image_paths.extend(folder.rglob(f"*{ext}"))
        else:
            for ext in self.SUPPORTED_FORMATS:
                image_paths.extend(folder.glob(f"*{ext}"))
        
        image_paths = [str(p) for p in image_paths]
        
        # Sort images
        if sort_by == "name":
            image_paths.sort(key=lambda x: Path(x).name.lower())
        elif sort_by == "date":
            image_paths.sort(key=lambda x: os.path.getmtime(x))
        elif sort_by == "size":
            image_paths.sort(key=lambda x: os.path.getsize(x))
        
        return self.create_from_list(image_paths, output_path)
    
    def save(self, output_path: str = "output.pptx") -> str:
        """Save the current presentation to file"""
        self.prs.save(output_path)
        return output_path


def create_ppt_from_images(
    source: Union[str, List[str]],
    output_path: str = "output.pptx",
    **kwargs
) -> str:
    """
    Convenience function to create a PPT from images.
    
    Args:
        source: Either a file path, folder path, or list of image paths
        output_path: Output path for the presentation
        **kwargs: Additional configuration options
        
    Returns:
        Path to the created presentation
    """
    config = PresentationConfig(
        slide_width=kwargs.get('slide_width', 13.333),
        slide_height=kwargs.get('slide_height', 7.5),
        default_image_width=kwargs.get('image_width', 10.0),
        default_image_height=kwargs.get('image_height', 6.0),
        add_title_slide=kwargs.get('add_title_slide', False),
        presentation_title=kwargs.get('title', 'Image Presentation'),
        presentation_subtitle=kwargs.get('subtitle', ''),
        default_background_color=kwargs.get('background_color'),
        maintain_aspect_ratio=kwargs.get('maintain_aspect_ratio', True),
    )
    
    maker = PPTMaker(config)
    
    if isinstance(source, list):
        return maker.create_from_list(source, output_path, kwargs.get('titles'))
    elif os.path.isdir(source):
        return maker.create_from_folder(source, output_path, 
                                        kwargs.get('recursive', False),
                                        kwargs.get('sort_by', 'name'))
    else:
        return maker.create_from_file(source, output_path)


if __name__ == "__main__":
    # Example usage
    import argparse
    
    parser = argparse.ArgumentParser(description="Create PowerPoint from images")
    parser.add_argument("source", help="Image file list, folder path, or list of images")
    parser.add_argument("-o", "--output", default="output.pptx", help="Output file path")
    parser.add_argument("--width", type=float, default=13.333, help="Slide width in inches")
    parser.add_argument("--height", type=float, default=7.5, help="Slide height in inches")
    parser.add_argument("--title", help="Presentation title")
    parser.add_argument("--add-title-slide", action="store_true", help="Add a title slide")
    parser.add_argument("--recursive", action="store_true", help="Search folders recursively")
    parser.add_argument("--background", help="Background color (hex)")
    
    args = parser.parse_args()
    
    result = create_ppt_from_images(
        args.source,
        args.output,
        slide_width=args.width,
        slide_height=args.height,
        title=args.title or "Image Presentation",
        add_title_slide=args.add_title_slide,
        recursive=args.recursive,
        background_color=args.background
    )
    
    print(f"Presentation created: {result}")
