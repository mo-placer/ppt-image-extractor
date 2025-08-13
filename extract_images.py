#!/usr/bin/env python3
"""
PowerPoint Image Extractor
Extracts images from specific positions in PowerPoint files and creates Word documents.
"""

import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from docx import Document
from docx.shared import Inches
from io import BytesIO
import glob

# Constants for image position and size
# Position: 0" from top left corner (both horizontal and vertical)
TARGET_LEFT_INCHES = 0.0
TARGET_TOP_INCHES = 0.0
# Size: 6.31" x 4.0" (width x height)
TARGET_WIDTH_INCHES = 6.31
TARGET_HEIGHT_INCHES = 4.0

# Convert inches to EMUs (English Metric Units) - PowerPoint's internal measurement
EMU_PER_INCH = 914400
TARGET_LEFT_EMU = int(TARGET_LEFT_INCHES * EMU_PER_INCH)
TARGET_TOP_EMU = int(TARGET_TOP_INCHES * EMU_PER_INCH)
TARGET_WIDTH_EMU = int(TARGET_WIDTH_INCHES * EMU_PER_INCH)
TARGET_HEIGHT_EMU = int(TARGET_HEIGHT_INCHES * EMU_PER_INCH)

# Tolerance for position/size matching (in EMUs) - allows for slight variations
TOLERANCE_EMU = 1000  # About 0.001 inches


def is_target_image(shape):
    """
    Check if a shape matches our target image criteria.
    
    Args:
        shape: A shape object from python-pptx
    
    Returns:
        bool: True if the shape matches our target position and size
    """
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False
    
    # Check position and size with tolerance
    left_match = abs(shape.left - TARGET_LEFT_EMU) <= TOLERANCE_EMU
    top_match = abs(shape.top - TARGET_TOP_EMU) <= TOLERANCE_EMU
    width_match = abs(shape.width - TARGET_WIDTH_EMU) <= TOLERANCE_EMU
    height_match = abs(shape.height - TARGET_HEIGHT_EMU) <= TOLERANCE_EMU
    
    return left_match and top_match and width_match and height_match


def extract_images_from_pptx(pptx_path):
    """
    Extract target images from a PowerPoint file.
    
    Args:
        pptx_path (str): Path to the PowerPoint file
    
    Returns:
        list: List of image byte streams in slide order
    """
    try:
        prs = Presentation(pptx_path)
        images = []
        
        print(f"Processing {os.path.basename(pptx_path)}...")
        print(f"  Found {len(prs.slides)} slides")
        
        for slide_num, slide in enumerate(prs.slides, 1):
            slide_images = []
            
            for shape in slide.shapes:
                if is_target_image(shape):
                    try:
                        # Get image data
                        image_stream = BytesIO(shape.image.blob)
                        slide_images.append(image_stream)
                        print(f"    Slide {slide_num}: Found target image")
                    except Exception as e:
                        print(f"    Slide {slide_num}: Error extracting image - {e}")
            
            if not slide_images:
                print(f"    Slide {slide_num}: No target images found")
            
            # Add all images from this slide to the main list
            images.extend(slide_images)
        
        print(f"  Total images extracted: {len(images)}")
        return images
    
    except Exception as e:
        print(f"Error processing {pptx_path}: {e}")
        return []


def create_word_document(images, output_path):
    """
    Create a Word document with the extracted images.
    
    Args:
        images (list): List of image byte streams
        output_path (str): Path where to save the Word document
    """
    try:
        doc = Document()
        
        # Add a title
        title = doc.add_heading('Extracted Images', 0)
        
        for i, image_stream in enumerate(images, 1):
            # Reset stream position
            image_stream.seek(0)
            
            # Add image to document
            doc.add_picture(
                image_stream, 
                width=Inches(TARGET_WIDTH_INCHES), 
                height=Inches(TARGET_HEIGHT_INCHES)
            )
            
            # Add some spacing between images
            if i < len(images):
                doc.add_paragraph()
        
        # Save the document
        doc.save(output_path)
        print(f"Created Word document: {output_path}")
        
    except Exception as e:
        print(f"Error creating Word document {output_path}: {e}")


def main():
    """
    Main function to process all PowerPoint files in the current directory.
    """
    # Get the script directory
    script_dir = os.path.dirname(os.path.abspath(__file__))
    
    # Find all PowerPoint files (excluding temporary files that start with ~$)
    pptx_pattern = os.path.join(script_dir, "*.pptx")
    pptx_files = [f for f in glob.glob(pptx_pattern) if not os.path.basename(f).startswith("~$")]
    
    if not pptx_files:
        print("No PowerPoint files found in the current directory.")
        return
    
    print(f"Found {len(pptx_files)} PowerPoint files:")
    for pptx_file in pptx_files:
        print(f"  - {os.path.basename(pptx_file)}")
    
    print("\nStarting extraction process...")
    print("=" * 50)
    
    # Process each PowerPoint file
    for pptx_file in pptx_files:
        # Extract images
        images = extract_images_from_pptx(pptx_file)
        
        if images:
            # Create output Word document name
            base_name = os.path.splitext(os.path.basename(pptx_file))[0]
            output_path = os.path.join(script_dir, f"{base_name}_extracted_images.docx")
            
            # Create Word document
            create_word_document(images, output_path)
        else:
            print(f"No target images found in {os.path.basename(pptx_file)}")
        
        print("-" * 30)
    
    print("Processing complete!")


if __name__ == "__main__":
    main()
