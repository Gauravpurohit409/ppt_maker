"""
Basic Usage Examples for PPT Maker
"""

from ppt_maker import PPTMaker, PresentationConfig, SlideConfig, ImagePosition, create_ppt_from_images


def example_simple_list():
    """Create PPT from a simple list of image paths"""
    images = [
        "/path/to/image1.jpg",
        "/path/to/image2.png",
        "/path/to/image3.jpg"
    ]
    
    # Simple one-liner
    create_ppt_from_images(images, "simple_output.pptx")


def example_with_titles():
    """Create PPT with titles for each slide"""
    images = [
        "/path/to/image1.jpg",
        "/path/to/image2.png",
        "/path/to/image3.jpg"
    ]
    
    titles = [
        "Introduction",
        "Main Content",
        "Conclusion"
    ]
    
    create_ppt_from_images(
        images, 
        "titled_output.pptx",
        titles=titles,
        add_title_slide=True,
        title="My Presentation"
    )


def example_from_file():
    """Create PPT from a file containing image paths"""
    create_ppt_from_images(
        "example_images.txt",
        "from_file_output.pptx"
    )


def example_from_folder():
    """Create PPT from all images in a folder"""
    create_ppt_from_images(
        "/path/to/images/folder",
        "from_folder_output.pptx",
        recursive=True,  # Include subdirectories
        sort_by="name"   # Sort by: name, date, or size
    )


def example_custom_config():
    """Create PPT with full customization"""
    
    # Create custom configuration
    config = PresentationConfig(
        # Slide dimensions (16:9 widescreen)
        slide_width=13.333,
        slide_height=7.5,
        
        # Default image size
        default_image_width=10.0,
        default_image_height=6.0,
        
        # Margins
        margin_left=0.5,
        margin_top=0.5,
        margin_right=0.5,
        margin_bottom=0.5,
        
        # Title styling
        default_title_font="Arial",
        default_title_size=32,
        default_title_color="#333333",
        default_title_bold=True,
        
        # Background
        default_background_color="#F5F5F5",
        
        # Title slide
        add_title_slide=True,
        presentation_title="My Custom Presentation",
        presentation_subtitle="Created with PPT Maker",
        
        # Image settings
        maintain_aspect_ratio=True,
        default_position=ImagePosition.CENTER
    )
    
    # Create maker with config
    maker = PPTMaker(config)
    
    # Add slides
    images = [
        "/path/to/image1.jpg",
        "/path/to/image2.png",
    ]
    
    for i, img in enumerate(images):
        maker.add_image_slide(img, i)
    
    maker.save("custom_output.pptx")


def example_per_slide_config():
    """Create PPT with different settings for each slide"""
    
    config = PresentationConfig(
        add_title_slide=True,
        presentation_title="Product Showcase",
        slide_configs={
            0: SlideConfig(
                title="Product Overview",
                image_position=ImagePosition.CENTER,
                background_color="#FFFFFF",
                title_font_size=40,
                title_font_color="#2C3E50"
            ),
            1: SlideConfig(
                title="Features",
                image_position=ImagePosition.TOP_LEFT,
                background_color="#ECF0F1"
            ),
            2: SlideConfig(
                title="Full Screen Image",
                image_position=ImagePosition.FULL_SLIDE
            ),
            3: SlideConfig(
                title="Custom Position",
                image_position=ImagePosition.CUSTOM,
                custom_position={
                    "left": 1.0,
                    "top": 1.5,
                    "width": 6.0,
                    "height": 4.5
                }
            )
        }
    )
    
    maker = PPTMaker(config)
    
    images = [
        "/path/to/image1.jpg",
        "/path/to/image2.png",
        "/path/to/image3.jpg",
        "/path/to/image4.jpg"
    ]
    
    for i, img in enumerate(images):
        maker.add_image_slide(img, i)
    
    maker.save("per_slide_config_output.pptx")


def example_4_3_aspect_ratio():
    """Create PPT with 4:3 aspect ratio (standard)"""
    
    config = PresentationConfig(
        slide_width=10.0,  # 4:3 standard
        slide_height=7.5,
        default_image_width=8.0,
        default_image_height=5.5
    )
    
    maker = PPTMaker(config)
    
    # Add images...
    maker.save("standard_4_3_output.pptx")


def example_portrait_slides():
    """Create PPT with portrait orientation"""
    
    config = PresentationConfig(
        slide_width=7.5,
        slide_height=10.0,  # Portrait
        default_image_width=6.0,
        default_image_height=8.0
    )
    
    maker = PPTMaker(config)
    
    # Add images...
    maker.save("portrait_output.pptx")


if __name__ == "__main__":
    print("PPT Maker Examples")
    print("=" * 50)
    print("Uncomment and modify paths in the examples to run them")
    print("\nAvailable examples:")
    print("- example_simple_list(): Basic usage with image list")
    print("- example_with_titles(): Add titles to slides")
    print("- example_from_file(): Read image paths from file")
    print("- example_from_folder(): Create from folder of images")
    print("- example_custom_config(): Full customization")
    print("- example_per_slide_config(): Different settings per slide")
    print("- example_4_3_aspect_ratio(): Standard 4:3 format")
    print("- example_portrait_slides(): Portrait orientation")
