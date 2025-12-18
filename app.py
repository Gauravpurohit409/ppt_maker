"""
Flask Web Application for Media PPT Maker
Upload images, add details, and download generated PPT
"""

import os
import uuid
from datetime import datetime
from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
from werkzeug.utils import secure_filename
from media_ppt_maker import MediaPPTMaker, MediaPPTConfig, MediaSlideData

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-change-in-production'
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'tiff', 'webp'}

# Ensure folders exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route('/')
def index():
    """Main admin page"""
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_image():
    """Handle image upload"""
    if 'image' not in request.files:
        return jsonify({'error': 'No image provided'}), 400
    
    file = request.files['image']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if file and allowed_file(file.filename):
        # Generate unique filename
        ext = file.filename.rsplit('.', 1)[1].lower()
        filename = f"{uuid.uuid4().hex}.{ext}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        return jsonify({
            'success': True,
            'filename': filename,
            'filepath': filepath
        })
    
    return jsonify({'error': 'Invalid file type'}), 400


@app.route('/generate-ppt', methods=['POST'])
def generate_ppt():
    """Generate PPT from uploaded images and data"""
    data = request.json
    
    if not data or 'slides' not in data:
        return jsonify({'error': 'No slides data provided'}), 400
    
    slides = data['slides']
    if not slides:
        return jsonify({'error': 'At least one slide is required'}), 400
    
    # Configure PPT
    config = MediaPPTConfig(
        add_thank_you_slide=data.get('add_thank_you', True),
        thank_you_text=data.get('thank_you_text', 'Thank You')
    )
    
    # Check for logo
    logo_path = 'assets/logo.png'
    if os.path.exists(logo_path):
        config.logo_path = logo_path
    
    maker = MediaPPTMaker(config)
    
    # Add cover slide if provided
    cover_image = data.get('cover_image')
    if cover_image:
        cover_path = os.path.join(app.config['UPLOAD_FOLDER'], cover_image)
        if os.path.exists(cover_path):
            try:
                maker.add_cover_slide(cover_path)
            except Exception as e:
                print(f"Cover slide error: {e}")
    
    # Create slides
    for slide_data in slides:
        image_filename = slide_data.get('image')
        if not image_filename:
            continue
        
        image_path = os.path.join(app.config['UPLOAD_FOLDER'], image_filename)
        if not os.path.exists(image_path):
            continue
        
        media_slide = MediaSlideData(
            image_path=image_path,
            location_description=slide_data.get('bottom_text', ''),
            visibility_category=slide_data.get('visibility_category', ''),
            target_group=slide_data.get('target_group', ''),
            media_location_url=slide_data.get('media_url', ''),
            availability=slide_data.get('status', 'Imm'),
            notes=slide_data.get('notes', '')
        )
        
        try:
            maker.add_media_slide(media_slide)
        except Exception as e:
            print(f"Error adding slide: {e}")
    
    # Add thank you slide
    if data.get('add_thank_you', True):
        maker.add_thank_you_slide(text=data.get('thank_you_text', 'Thank You'))
    
    # Generate unique output filename
    output_filename = f"presentation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
    
    try:
        maker.save(output_path)
        return jsonify({
            'success': True,
            'filename': output_filename,
            'download_url': url_for('download_ppt', filename=output_filename)
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/download/<filename>')
def download_ppt(filename):
    """Download generated PPT"""
    filepath = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )
    return jsonify({'error': 'File not found'}), 404


@app.route('/preview-image/<filename>')
def preview_image(filename):
    """Serve uploaded images for preview"""
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(filepath)
    return jsonify({'error': 'Image not found'}), 404


if __name__ == '__main__':
    app.run(debug=True, port=5000)
