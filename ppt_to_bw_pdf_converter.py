#!/usr/bin/env python3
"""
PowerPoint to Black & White PDF Converter

This script converts PowerPoint files (.ppt/.pptx) to black and white PDFs.
It processes all PowerPoint files in the current directory and creates
grayscale PDFs with the same filename but .pdf extension.

Requirements:
- python-pptx: For reading PowerPoint files
- reportlab: For creating PDFs
- Pillow: For image processing

Usage:
    python ppt_to_bw_pdf_converter.py
"""

import os
import sys
from pathlib import Path
from typing import List, Tuple
import logging

try:
    from pptx import Presentation
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    from PIL import Image
    import io
except ImportError as e:
    print(f"Missing required library: {e}")
    print("Please install required packages with: pip install python-pptx reportlab Pillow")
    sys.exit(1)

# Set up logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class PPTToBWPDFConverter:
    def __init__(self, input_dir: str = None, output_dir: str = None):
        """
        Initialize the converter.
        
        Args:
            input_dir: Directory containing PowerPoint files (default: current directory)
            output_dir: Directory to save PDFs (default: same as input directory)
        """
        self.input_dir = Path(input_dir) if input_dir else Path.cwd()
        self.output_dir = Path(output_dir) if output_dir else self.input_dir
        self.supported_extensions = ['.ppt', '.pptx']
        
        # Create output directory if it doesn't exist
        self.output_dir.mkdir(parents=True, exist_ok=True)
        
    def find_powerpoint_files(self) -> List[Path]:
        """Find all PowerPoint files in the input directory."""
        ppt_files = []
        for ext in self.supported_extensions:
            ppt_files.extend(self.input_dir.glob(f"*{ext}"))
        return sorted(ppt_files)
    
    def extract_text_from_slide(self, slide) -> List[str]:
        """Extract text content from a slide."""
        text_content = []
        
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                text_content.append(shape.text.strip())
            elif hasattr(shape, "text_frame"):
                for paragraph in shape.text_frame.paragraphs:
                    if paragraph.text.strip():
                        text_content.append(paragraph.text.strip())
        
        return text_content
    
    def convert_image_to_grayscale(self, image_data: bytes) -> bytes:
        """Convert image data to grayscale."""
        try:
            image = Image.open(io.BytesIO(image_data))
            # Convert to grayscale
            grayscale_image = image.convert('L')
            
            # Save as bytes
            output = io.BytesIO()
            grayscale_image.save(output, format='PNG')
            return output.getvalue()
        except Exception as e:
            logger.warning(f"Could not process image: {e}")
            return image_data
    
    def create_grayscale_pdf(self, ppt_file: Path) -> bool:
        """Convert a PowerPoint file to a black and white PDF."""
        try:
            logger.info(f"Processing: {ppt_file.name}")
            
            # Load the presentation
            presentation = Presentation(str(ppt_file))
            
            # Create PDF filename
            pdf_filename = ppt_file.stem + "_bw.pdf"
            pdf_path = self.output_dir / pdf_filename
            
            # Create PDF document
            doc = SimpleDocTemplate(str(pdf_path), pagesize=A4)
            story = []
            
            # Define styles
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                'CustomTitle',
                parent=styles['Heading1'],
                fontSize=16,
                spaceAfter=12,
                textColor=colors.black
            )
            content_style = ParagraphStyle(
                'CustomContent',
                parent=styles['Normal'],
                fontSize=10,
                spaceAfter=6,
                textColor=colors.black
            )
            
            # Process each slide
            for i, slide in enumerate(presentation.slides, 1):
                logger.info(f"  Processing slide {i}/{len(presentation.slides)}")
                
                # Add slide number
                story.append(Paragraph(f"Slide {i}", title_style))
                story.append(Spacer(1, 0.1*inch))
                
                # Extract and add text content
                text_content = self.extract_text_from_slide(slide)
                
                if text_content:
                    for text in text_content:
                        # Clean up text and add to PDF
                        clean_text = text.replace('\n', ' ').strip()
                        if clean_text:
                            story.append(Paragraph(clean_text, content_style))
                else:
                    story.append(Paragraph("(No text content found)", content_style))
                
                # Add space between slides
                story.append(Spacer(1, 0.2*inch))
                
                # Add page break (except for last slide)
                if i < len(presentation.slides):
                    story.append(PageBreak())
            
            # Build PDF
            doc.build(story)
            logger.info(f"  ✓ Created: {pdf_filename}")
            return True
            
        except Exception as e:
            logger.error(f"  ✗ Error processing {ppt_file.name}: {e}")
            return False
    
    def convert_all_files(self) -> Tuple[int, int]:
        """
        Convert all PowerPoint files in the input directory.
        
        Returns:
            Tuple of (successful_conversions, total_files)
        """
        ppt_files = self.find_powerpoint_files()
        
        if not ppt_files:
            logger.warning(f"No PowerPoint files found in {self.input_dir}")
            return 0, 0
        
        logger.info(f"Found {len(ppt_files)} PowerPoint file(s) to convert")
        
        successful = 0
        for ppt_file in ppt_files:
            if self.create_grayscale_pdf(ppt_file):
                successful += 1
        
        return successful, len(ppt_files)

def main():
    """Main function to run the converter."""
    # Get the Downloads/submissions directory
    downloads_path = Path.home() / "Downloads" / "submissions"
    
    if not downloads_path.exists():
        print(f"Error: Directory {downloads_path} does not exist")
        sys.exit(1)
    
    print("PowerPoint to Black & White PDF Converter")
    print("=" * 50)
    print(f"Input directory: {downloads_path}")
    print(f"Output directory: {downloads_path}")
    print()
    
    # Create converter instance
    converter = PPTToBWPDFConverter(str(downloads_path), str(downloads_path))
    
    # Convert all files
    successful, total = converter.convert_all_files()
    
    print()
    print("Conversion Summary:")
    print(f"  Total files processed: {total}")
    print(f"  Successfully converted: {successful}")
    print(f"  Failed: {total - successful}")
    
    if successful > 0:
        print(f"\nBlack & white PDFs saved to: {downloads_path}")

if __name__ == "__main__":
    main()
