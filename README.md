# PPT Maker

A fully customizable Python tool for creating PowerPoint presentations from images.

## Features

- ✅ Create PPT from a list of image paths
- ✅ Create PPT from a text file containing paths
- ✅ Create PPT from a folder of images
- ✅ Fully customizable slide dimensions (16:9, 4:3, portrait, custom)
- ✅ Per-slide configuration (title, position, background, etc.)
- ✅ Multiple image positioning options
- ✅ Automatic aspect ratio maintenance
- ✅ Title slide support
- ✅ Custom backgrounds
- ✅ Command-line interface
- ✅ Programmatic API

## Installation

```bash
pip install -r requirements.txt
```

## Quick Start

### Using the convenience function

```python
from ppt_maker import create_ppt_from_images

# From a list of images
create_ppt_from_images(
    ["/path/to/img1.jpg", "/path/to/img2.png"],
    "output.pptx"
)

# From a text file
create_ppt_from_images("images.txt", "output.pptx")

# From a folder
create_ppt_from_images("/path/to/folder", "output.pptx", recursive=True)
```

### Using the PPTMaker class

```python
from ppt_maker import PPTMaker, PresentationConfig, SlideConfig, ImagePosition

# Create with default settings
maker = PPTMaker()
maker.add_image_slide("/path/to/image.jpg")
maker.save("output.pptx")

# Create with custom configuration
config = PresentationConfig(
    slide_width=13.333,
    slide_height=7.5,
    add_title_slide=True,
    presentation_title="My Presentation",
    default_background_color="#F5F5F5"
)

maker = PPTMaker(config)
maker.create_from_folder("/path/to/images", "output.pptx")
```

## Input File Formats

### Simple format (one path per line)
```
/path/to/image1.jpg
/path/to/image2.png
/path/to/image3.jpg
```

### With titles
```
/path/to/image1.jpg | Introduction
/path/to/image2.png | Main Content | Subtitle here
/path/to/image3.jpg | Conclusion
```

### JSON format (full control)
```json
{"path": "/path/to/image.jpg", "title": "My Title", "position": "center", "background_color": "#FFFFFF"}
{"path": "/path/to/image2.jpg", "title": "Custom", "position": "top_left", "title_font_size": 40}
```

## Command Line Usage

```bash
# Basic usage
python ppt_maker.py /path/to/images.txt -o output.pptx

# From folder
python ppt_maker.py /path/to/folder -o output.pptx --recursive

# With options
python ppt_maker.py images.txt -o output.pptx \
    --title "My Presentation" \
    --add-title-slide \
    --width 13.333 \
    --height 7.5 \
    --background "#F0F0F0"
```

## Configuration Options

### PresentationConfig

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `slide_width` | float | 13.333 | Slide width in inches |
| `slide_height` | float | 7.5 | Slide height in inches |
| `default_image_width` | float | 10.0 | Default image width |
| `default_image_height` | float | 6.0 | Default image height |
| `margin_left` | float | 0.5 | Left margin in inches |
| `margin_top` | float | 0.5 | Top margin in inches |
| `margin_right` | float | 0.5 | Right margin in inches |
| `margin_bottom` | float | 0.5 | Bottom margin in inches |
| `default_title_font` | str | "Arial" | Font for titles |
| `default_title_size` | int | 32 | Title font size in points |
| `default_title_color` | str | "#000000" | Title color (hex) |
| `default_title_bold` | bool | True | Bold titles |
| `default_background_color` | str | None | Background color (hex) |
| `add_title_slide` | bool | False | Add title slide |
| `presentation_title` | str | "Image Presentation" | Title slide text |
| `presentation_subtitle` | str | "" | Subtitle text |
| `maintain_aspect_ratio` | bool | True | Maintain image aspect ratio |
| `default_position` | ImagePosition | CENTER | Default image position |

### SlideConfig (per-slide settings)

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `title` | str | None | Slide title |
| `subtitle` | str | None | Slide subtitle |
| `image_position` | ImagePosition | CENTER | Image position |
| `custom_position` | dict | None | Custom position {left, top, width, height} |
| `background_color` | str | None | Slide background color |
| `title_font_size` | int | 32 | Title font size |
| `title_font_color` | str | None | Title color |
| `title_bold` | bool | True | Bold title |
| `maintain_aspect_ratio` | bool | True | Maintain aspect ratio |

### ImagePosition Options

- `CENTER` - Center of slide
- `TOP_LEFT` - Top left corner
- `TOP_RIGHT` - Top right corner
- `BOTTOM_LEFT` - Bottom left corner
- `BOTTOM_RIGHT` - Bottom right corner
- `FULL_SLIDE` - Full slide coverage
- `CUSTOM` - Custom position (use with `custom_position`)

## Common Slide Sizes

```python
# Widescreen 16:9 (default)
config = PresentationConfig(slide_width=13.333, slide_height=7.5)

# Standard 4:3
config = PresentationConfig(slide_width=10.0, slide_height=7.5)

# Portrait
config = PresentationConfig(slide_width=7.5, slide_height=10.0)

# A4 Landscape (approx)
config = PresentationConfig(slide_width=11.69, slide_height=8.27)
```

## Supported Image Formats

- PNG (.png)
- JPEG (.jpg, .jpeg)
- GIF (.gif)
- BMP (.bmp)
- TIFF (.tiff, .tif)
- WebP (.webp)

## Examples

See the [examples/basic_usage.py](examples/basic_usage.py) file for comprehensive usage examples.

## API Reference

### PPTMaker

```python
class PPTMaker:
    def __init__(self, config: Optional[PresentationConfig] = None)
    def add_image_slide(self, image_path: str, slide_index: int = -1, 
                        slide_config: Optional[SlideConfig] = None)
    def create_from_file(self, file_path: str, output_path: str = "output.pptx") -> str
    def create_from_list(self, image_paths: List[str], output_path: str = "output.pptx",
                         titles: Optional[List[str]] = None) -> str
    def create_from_folder(self, folder_path: str, output_path: str = "output.pptx",
                           recursive: bool = False, sort_by: str = "name") -> str
    def save(self, output_path: str = "output.pptx") -> str
```

### create_ppt_from_images

```python
def create_ppt_from_images(
    source: Union[str, List[str]],  # File path, folder path, or list of paths
    output_path: str = "output.pptx",
    **kwargs  # Configuration options
) -> str
```

## License

MIT License
