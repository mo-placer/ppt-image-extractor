import streamlit as st
import io
import zipfile
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from docx import Document
from docx.shared import Inches
import tempfile
import os

# Page configuration
st.set_page_config(
    page_title="PowerPoint Image Extractor",
    page_icon="📊",
    layout="wide"
)

# Constants for image position and size
TARGET_LEFT_INCHES = 0.0
TARGET_TOP_INCHES = 0.0
TARGET_WIDTH_INCHES = 6.31
TARGET_HEIGHT_INCHES = 4.0

# Convert inches to EMUs
EMU_PER_INCH = 914400
TARGET_LEFT_EMU = int(TARGET_LEFT_INCHES * EMU_PER_INCH)
TARGET_TOP_EMU = int(TARGET_TOP_INCHES * EMU_PER_INCH)
TARGET_WIDTH_EMU = int(TARGET_WIDTH_INCHES * EMU_PER_INCH)
TARGET_HEIGHT_EMU = int(TARGET_HEIGHT_INCHES * EMU_PER_INCH)
TOLERANCE_EMU = 1000

def is_target_image(shape):
    """Check if a shape matches our target image criteria."""
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False
    
    left_match = abs(shape.left - TARGET_LEFT_EMU) <= TOLERANCE_EMU
    top_match = abs(shape.top - TARGET_TOP_EMU) <= TOLERANCE_EMU
    width_match = abs(shape.width - TARGET_WIDTH_EMU) <= TOLERANCE_EMU
    height_match = abs(shape.height - TARGET_HEIGHT_EMU) <= TOLERANCE_EMU
    
    return left_match and top_match and width_match and height_match

def extract_images_from_pptx_bytes(pptx_bytes, filename):
    """Extract target images from PowerPoint bytes."""
    try:
        prs = Presentation(io.BytesIO(pptx_bytes))
        images = []
        
        for slide_num, slide in enumerate(prs.slides, 1):
            for shape in slide.shapes:
                if is_target_image(shape):
                    try:
                        image_stream = io.BytesIO(shape.image.blob)
                        images.append(image_stream)
                    except Exception as e:
                        st.warning(f"Error extracting image from slide {slide_num} in {filename}: {e}")
        
        return images, len(prs.slides)
    
    except Exception as e:
        st.error(f"Error processing {filename}: {e}")
        return [], 0

def create_word_document_bytes(images, filename):
    """Create a Word document with extracted images and return as bytes."""
    try:
        doc = Document()
        
        # Add title
        title = doc.add_heading(f'Extracted Images from {filename}', 0)
        
        # Add images
        for i, image_stream in enumerate(images, 1):
            image_stream.seek(0)
            doc.add_picture(
                image_stream, 
                width=Inches(TARGET_WIDTH_INCHES), 
                height=Inches(TARGET_HEIGHT_INCHES)
            )
            
            if i < len(images):
                doc.add_paragraph()
        
        # Save to bytes
        doc_bytes = io.BytesIO()
        doc.save(doc_bytes)
        doc_bytes.seek(0)
        
        return doc_bytes.getvalue()
    
    except Exception as e:
        st.error(f"Error creating Word document for {filename}: {e}")
        return None

def create_zip_file(docx_files):
    """Create a ZIP file containing multiple DOCX files."""
    zip_buffer = io.BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for filename, docx_bytes in docx_files:
            zip_file.writestr(filename, docx_bytes)
    
    zip_buffer.seek(0)
    return zip_buffer.getvalue()

# Main app
def main():
    st.title("📊 PowerPoint Image Extractor")
    st.markdown("---")
    
    st.markdown("""
    ### What this app does:
    - Extracts images from specific positions in PowerPoint files
    - Target: Images at position (0", 0") with size 6.31" × 4.0"
    - Creates Word documents with extracted images in slide order
    """)
    
    # File uploader
    uploaded_files = st.file_uploader(
        "Upload PowerPoint files (.pptx)",
        type=['pptx'],
        accept_multiple_files=True,
        help="You can upload multiple PowerPoint files at once"
    )
    
    if uploaded_files:
        st.markdown("---")
        st.subheader("Processing Files")
        
        # Process files
        results = []
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        for i, uploaded_file in enumerate(uploaded_files):
            status_text.text(f"Processing {uploaded_file.name}...")
            
            # Extract images
            pptx_bytes = uploaded_file.read()
            images, total_slides = extract_images_from_pptx_bytes(pptx_bytes, uploaded_file.name)
            
            if images:
                # Create Word document
                docx_bytes = create_word_document_bytes(images, uploaded_file.name)
                
                if docx_bytes:
                    base_name = os.path.splitext(uploaded_file.name)[0]
                    docx_filename = f"{base_name}_extracted_images.docx"
                    
                    results.append({
                        'original_name': uploaded_file.name,
                        'docx_filename': docx_filename,
                        'docx_bytes': docx_bytes,
                        'images_count': len(images),
                        'total_slides': total_slides
                    })
                    
                    st.success(f"✅ {uploaded_file.name}: Extracted {len(images)} images from {total_slides} slides")
                else:
                    st.error(f"❌ Failed to create Word document for {uploaded_file.name}")
            else:
                st.warning(f"⚠️ {uploaded_file.name}: No target images found in {total_slides} slides")
            
            progress_bar.progress((i + 1) / len(uploaded_files))
        
        status_text.text("Processing complete!")
        
        # Download section
        if results:
            st.markdown("---")
            st.subheader("Download Results")
            
            # Summary
            total_images = sum(r['images_count'] for r in results)
            total_files = len(results)
            st.info(f"Successfully processed {total_files} file(s) and extracted {total_images} total images")
            
            # Download options
            if len(results) == 1:
                # Single file - direct download
                result = results[0]
                st.download_button(
                    label=f"📄 Download {result['docx_filename']}",
                    data=result['docx_bytes'],
                    file_name=result['docx_filename'],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
            else:
                # Multiple files - offer individual downloads and ZIP
                col1, col2 = st.columns([2, 1])
                
                with col1:
                    st.markdown("**Individual Downloads:**")
                    for result in results:
                        st.download_button(
                            label=f"📄 {result['docx_filename']} ({result['images_count']} images)",
                            data=result['docx_bytes'],
                            file_name=result['docx_filename'],
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key=f"download_{result['docx_filename']}"
                        )
                
                with col2:
                    st.markdown("**Download All:**")
                    # Create ZIP file
                    docx_files = [(r['docx_filename'], r['docx_bytes']) for r in results]
                    zip_bytes = create_zip_file(docx_files)
                    
                    st.download_button(
                        label="📦 Download All as ZIP",
                        data=zip_bytes,
                        file_name="extracted_images_all.zip",
                        mime="application/zip"
                    )
        
        # Technical details
        with st.expander("📋 Technical Details"):
            st.markdown("""
            **Image Criteria:**
            - Position: (0", 0") from top-left corner
            - Size: 6.31" × 4.0" (width × height)
            - Tolerance: ±0.001" for position/size matching
            
            **Processing:**
            - Uses python-pptx to read PowerPoint files
            - Uses python-docx to create Word documents
            - Images maintain original quality
            - Slide order is preserved in Word documents
            """)

if __name__ == "__main__":
    main()
