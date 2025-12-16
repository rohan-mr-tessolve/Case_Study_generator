from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE_TYPE
from docx import Document
from docx.shared import Inches as DocxInches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import re
import json
import fitz  # PyMuPDF
import logging
import tempfile
import os
import sys
import datetime
from typing import List, Dict, Optional, Tuple, Any, Union
from pathlib import Path

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Try to import Aspose.Slides for PPT to PDF conversion
try:
    import aspose.slides as slides
    ASPOSE_AVAILABLE = True
except ImportError:
    ASPOSE_AVAILABLE = False

# Import your LLM functions
try:
    from llm import invoke_model
    LLM_AVAILABLE = True
except ImportError:
    LLM_AVAILABLE = False
    
    def invoke_model(prompt):
        return json.dumps({
            "project_name": "Fallback Project",
            "customer_name": "Confidential",
            "domain": "Semiconductor",
            "about_program": "Project details extracted from presentation content.",
            "scope_of_work": ["Scope items not available via LLM"],
            "technology": ["Technologies not available via LLM"],
            "key_challenges": ["Challenges not available via LLM"]
        })

# Constants
EMU_PER_INCH = 914400  # PowerPoint units (EMU) per inch

# ============================================================================
# IMAGE EXTRACTION AND PLACEMENT FUNCTIONS
# ============================================================================

def is_overlapping(x1, y1, w1, h1, x2, y2, w2, h2):
    """Check if two rectangles overlap"""
    return not (x1 + w1 <= x2 or 
                x2 + w2 <= x1 or 
                y1 + h1 <= y2 or 
                y2 + h2 <= y1)

def _rect_from_shape(s):
    """Return numerical rect tuple (left, top, width, height) in EMU"""
    try:
        return (float(s.left), float(s.top), float(s.width), float(s.height))
    except Exception:
        return None

def find_free_position(existing_rects, w, h, slide_w, slide_h, step=None):
    """
    Find a free (x,y) position inside slide bounds that doesn't overlap existing_rects.
    existing_rects: list of (left, top, width, height) tuples (all numeric, EMU)
    w,h,slide_w,slide_h are numeric (EMU)
    step is numeric (EMU)
    """
    if step is None:
        step = Inches(0.2)
    
    y = 0.0
    while y + h <= slide_h:
        x = 0.0
        while x + w <= slide_w:
            overlap = False
            for rect in existing_rects:
                if rect is None:
                    continue
                rx, ry, rw, rh = rect
                if is_overlapping(x, y, w, h, rx, ry, rw, rh):
                    overlap = True
                    break
            if not overlap:
                return x, y
            x += step
        y += step
    return None, None

def extract_image_blob(shape):
    """Safe extraction of image blob with multiple fallback methods"""
    # Method 1: Direct blob access (most common for Picture shapes)
    try:
        if hasattr(shape, "image") and shape.image is not None:
            if hasattr(shape.image, "blob") and shape.image.blob:
                return shape.image.blob
    except Exception as e:
        pass
    
    # Method 2: Try _blob attribute
    try:
        if hasattr(shape, "image") and shape.image is not None:
            if hasattr(shape.image, "_blob") and shape.image._blob:
                return shape.image._blob
    except Exception as e:
        return e
    
    # Method 3: Try XML blip method with proper namespaces
    try:
        if hasattr(shape, 'element'):
            # Define proper Office Open XML namespaces
            nsmap = {
                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
                'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'
            }
            # Look for blip elements (embedded images)
            blips = shape.element.xpath('.//a:blip', namespaces=nsmap)
            if blips:
                for blip in blips:
                    rId = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    if rId and hasattr(shape, 'part') and hasattr(shape.part, 'related_parts'):
                        image_part = shape.part.related_parts.get(rId)
                        if image_part and hasattr(image_part, 'blob') and image_part.blob:
                            logger.debug(f"Method 3 (XML blip) succeeded with rId={rId}")
                            return image_part.blob
    except Exception as e:
        logger.debug(f"Method 3 failed: {e}")
    
    # Method 4: Try shape fill (for shapes with picture fills)
    try:
        if hasattr(shape, 'fill'):
            fill = shape.fill
            if hasattr(fill, 'type') and fill.type is not None:
                # Check if it's a picture fill
                if hasattr(fill, '_xPr'):
                    xPr = fill._xPr
                    nsmap = {
                        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
                    }
                    blips = xPr.xpath('.//a:blip', namespaces=nsmap)
                    if blips:
                        rId = blips[0].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                        if rId and hasattr(shape, 'part') and hasattr(shape.part, 'related_parts'):
                            image_part = shape.part.related_parts.get(rId)
                            if image_part and hasattr(image_part, 'blob') and image_part.blob:
                                logger.debug(f"Method 4 (shape fill) succeeded with rId={rId}")
                                return image_part.blob
    except Exception as e:
        logger.debug(f"Method 4 failed: {e}")
    
    # Method 5: Try related parts directly for picture shapes
    try:
        if hasattr(shape, "part") and hasattr(shape.part, "related_parts"):
            for rId, part in shape.part.related_parts.items():
                content_type = getattr(part, "content_type", "")
                if content_type and "image" in content_type.lower():
                    if hasattr(part, "blob") and part.blob:
                        logger.debug(f"Method 5 (related parts) succeeded with content_type={content_type}")
                        return part.blob
    except Exception as e:
        logger.debug(f"Method 5 failed: {e}")
    
    # Method 6: Try accessing via shape's _element for ole objects or embedded content
    try:
        if hasattr(shape, '_element'):
            elem = shape._element
            nsmap = {
                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
                'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'
            }
            # Try to find any blipFill
            blip_fills = elem.xpath('.//p:blipFill/a:blip | .//a:blipFill/a:blip', namespaces=nsmap)
            for blip in blip_fills:
                rId = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if rId and hasattr(shape, 'part') and hasattr(shape.part, 'related_parts'):
                    image_part = shape.part.related_parts.get(rId)
                    if image_part and hasattr(image_part, 'blob') and image_part.blob:
                        logger.debug(f"Method 6 (blipFill) succeeded with rId={rId}")
                        return image_part.blob
    except Exception as e:
        logger.debug(f"Method 6 failed: {e}")
    
    logger.debug(f"All extraction methods failed for shape type: {getattr(shape, 'shape_type', 'unknown')}")
    return None


def get_all_shapes_recursive(shape_container):
    """
    Recursively get all shapes including those inside groups.
    This handles nested groups as well.
    """
    shapes = []
    for shape in shape_container.shapes:
        shapes.append(shape)
        # Check if it's a group shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            if hasattr(shape, 'shapes'):
                shapes.extend(get_all_shapes_recursive(shape))
    return shapes

def copy_images_force_place(input_ppt, output_ppt, copy_text=False):
    """
    Copy images from input PPT to output PPT with robust extraction and placement.
    Uses simplified approach from new.py for better reliability.
    
    Args:
        input_ppt: Path to input PowerPoint file
        output_ppt: Path to output PowerPoint file
        copy_text: Whether to copy text shapes (default: False)
    
    Returns:
        Dict with processing results
    """
    try:
        src = Presentation(input_ppt)
        dest = Presentation()

        # Match slide size
        dest.slide_width = src.slide_width
        dest.slide_height = src.slide_height

        # Clear default slides properly
        dest.slides._sldIdLst.clear()

        total_slides = len(src.slides)
        total_images = 0
        placed_images = 0
        failed_images = 0

        for slide_idx, src_slide in enumerate(src.slides):
            logger.info(f"Processing slide {slide_idx + 1}/{total_slides}")
            
            # Add blank slide
            blank = dest.slide_layouts[6]
            dest_slide = dest.slides.add_slide(blank)

            # Add "Diagram" header at the top of the slide
            header_height = Inches(0.6)
            header_margin = Inches(0.3)
            
            title_box = dest_slide.shapes.add_textbox(
                left=header_margin,
                top=header_margin,
                width=dest.slide_width - (2 * header_margin),
                height=header_height
            )
            text_frame = title_box.text_frame
            text_frame.text = "Diagram"
            
            # Format the header
            paragraph = text_frame.paragraphs[0]
            paragraph.font.size = Inches(0.35)  # Approximately 25pt
            paragraph.font.bold = True
            paragraph.font.name = 'Arial'
            
            # Build list of existing shapes (non-images) for overlap detection
            used_shapes = [title_box]  # Include the header in used shapes
            
            # If copying text, track positions for non-image shapes
            if copy_text:
                for s in src_slide.shapes:
                    if s.shape_type != 13:  # Not a picture (13 = MSO_SHAPE_TYPE.PICTURE)
                        used_shapes.append(s)
            
            # Calculate starting Y position for images (below the header)
            image_start_y = header_margin + header_height + Inches(0.2)
            
            # Process images directly from slide.shapes (simpler approach from new.py)
            for shape in src_slide.shapes:
                if shape.shape_type == 13:  # Picture shape
                    total_images += 1
                    
                    try:
                        # Direct blob access (simpler method from new.py)
                        blob = shape.image.blob
                        stream = io.BytesIO(blob)

                        img_w = shape.width
                        img_h = shape.height

                        slide_w = dest.slide_width
                        slide_h = dest.slide_height

                        # Try to find free position below the header, reducing size if needed
                        pos = None
                        for attempt in range(20):  
                            # Convert used_shapes to rects for position finding
                            existing_rects = []
                            for s in used_shapes:
                                rect = _rect_from_shape(s)
                                if rect:
                                    existing_rects.append(rect)
                            
                            # Find position ensuring it's below the header
                            x, y = find_free_position(existing_rects, img_w, img_h, slide_w, slide_h)
                            
                            # Ensure Y position is below the header
                            if x is not None and y < image_start_y:
                                y = image_start_y
                            
                            # Check if adjusted position fits and doesn't overlap
                            if x is not None and y + img_h <= slide_h:
                                overlap = False
                                for rect in existing_rects:
                                    if rect and is_overlapping(x, y, img_w, img_h, rect[0], rect[1], rect[2], rect[3]):
                                        overlap = True
                                        break
                                if not overlap:
                                    pos = (x, y)
                                    break
                            
                            # Reduce size by 85% and retry
                            img_w = int(img_w * 0.85)
                            img_h = int(img_h * 0.85)

                        # If no free space found, force placement below header in available space
                        if not pos:
                            logger.debug("No free space — forcing placement in available area below header.")
                            margin = Inches(0.2)
                            
                            # Calculate available space below header
                            available_h = slide_h - image_start_y - margin
                            available_w = slide_w - (2 * margin)
                            
                            # Scale image to fit available space (30% of available area)
                            max_w = available_w * 0.5
                            max_h = available_h * 0.5
                            
                            scale = min(max_w / img_w, max_h / img_h, 1.0)
                            img_w = int(img_w * scale)
                            img_h = int(img_h * scale)

                            # Position: right side, below header
                            x = slide_w - img_w - margin
                            y = image_start_y + margin
                        else:
                            x, y = pos

                        # Insert picture
                        new_img = dest_slide.shapes.add_picture(
                            stream,
                            left=int(x),
                            top=int(y),
                            width=int(img_w),
                            height=int(img_h)
                        )

                        used_shapes.append(new_img)
                        placed_images += 1
                        logger.debug(f"Placed image at ({x}, {y}) size ({img_w}, {img_h})")
                        
                    except Exception as e:
                        failed_images += 1
                        logger.error(f"Failed to extract/place image from slide {slide_idx + 1}: {e}")

        # Save result
        dest.save(output_ppt)
        
        logger.info(f"✅ Processed {total_slides} slides: {placed_images}/{total_images} images placed, {failed_images} failed")
        
        return {
            'success': True,
            'total_slides': total_slides,
            'total_images': total_images,
            'placed_images': placed_images,
            'failed_images': failed_images,
            'output_file': output_ppt,
            'extraction_rate': f"{placed_images/max(total_images,1)*100:.1f}%"
        }
        
    except Exception as e:
        logger.error(f"Error in copy_images_force_place: {e}")
        import traceback
        traceback.print_exc()
        return {
            'success': False,
            'error': str(e),
            'output_file': output_ppt
        }


def normalize_text(text: str) -> str:
    """Normalize text for comparison"""
    return ' '.join(text.lower().split())

def clean_text(text: str) -> str:
    """Clean extracted text by removing bullets, numbers, and extra whitespace"""
    if not text:
        return ""
    
    # Remove bullet points and list markers
    text = re.sub(r'^[\s•\-\*►▪○●◆■\u2022\u2023\u2043]+', '', text)
    # Remove numbered list markers (1. 1) a) etc.)
    text = re.sub(r'^\d+[\.\)]\s*', '', text)
    text = re.sub(r'^[a-z][\.\)]\s*', '', text, flags=re.IGNORECASE)
    # Remove extra whitespace
    text = ' '.join(text.split())
    return text.strip()

def remove_watermark_text(text: str) -> str:
    """Remove watermark text from extracted content"""
    watermark_patterns = [
        "Evaluation only",
        "Created with Aspose.Slides",
        "for Python via .NET",
        "Copyright 2004-2025",
        "Aspose Pty Ltd",
        "Aspose.Slides for Python via .NET",
        "25.9",
        "Confidential",
        "©Tessolve 2025"
    ]
    
    cleaned_text = text
    for pattern in watermark_patterns:
        cleaned_text = cleaned_text.replace(pattern, "")
    
    cleaned_text = re.sub(r'\n\s*\n', '\n\n', cleaned_text)
    cleaned_text = re.sub(r'[ \t]+', ' ', cleaned_text)
    
    return cleaned_text.strip()

def extract_all_bullets(content: str) -> List[str]:
    """Extract all bullet points from content"""
    bullets = []
    
    # Pattern for bullet points
    patterns = [
        r'(?:^|\n)[\s]*[•\-\*]\s*([^\n]+)',
        r'(?:^|\n)[\s]*\d+\.\s*([^\n]+)',
    ]
    
    for pattern in patterns:
        matches = re.findall(pattern, content, re.MULTILINE)
        for match in matches:
            line_clean = clean_text(match.strip())
            if line_clean and len(line_clean) >= 10:
                bullets.append(line_clean)
    
    return bullets

def is_scope_item(text: str) -> bool:
    """Determine if text represents a scope of work item"""
    if not text or len(text) < 8:
        return False
    
    text_lower = text.lower()
    
    # Skip obvious non-scope items
    non_scope_indicators = [
        'team details', 'confidential', 'copyright', 'thank you',
        'agenda', 'slide', 'page', 'q&a', 'questions', 'contact',
        'table of contents', 'overview', 'introduction', 'welcome'
    ]
    
    if any(indicator in text_lower for indicator in non_scope_indicators):
        return False
    
    # Scope actions (IC design specific)
    scope_actions = [
        'develop', 'design', 'implement', 'create', 'build', 'construct',
        'integrate', 'test', 'verify', 'validate', 'deliver', 'provide',
        'support', 'maintain', 'deploy', 'install', 'configure',
        'analyze', 'evaluate', 'assess', 'review', 'document', 'code',
        'generate', 'define', 'plan', 'architect', 'execute',
        'run', 'perform', 'conduct', 'establish', 'manage',
        # IC-specific actions
        'fabricate', 'tapeout', 'characterize', 'debug', 'optimize', 
        'port', 'migrate', 'customize', 'emulate', 'simulate', 'synthesize',
        'place', 'route', 'closure', 'characterization', 'verification',
        'provide', 'offer', 'include', 'cover', 'handle', 'process'
    ]
    
    # Scope keywords and nouns
    scope_keywords = [
        'architecture', 'development', 'acquisition', 'capture',
        'rendering', 'processing', 'packetization', 'synthesis',
        'timing closure', 'generation', 'validation', 'interface',
        'bring-up', 'bringup', 'bit stream', 'bitstream',
        # IC-specific nouns
        'fabrication', 'tapeout', 'characterization', 'debugging', 
        'optimization', 'porting', 'migration', 'customization', 
        'block', 'module', 'subsystem', 'chiplet', 'ip integration',
        'rtl', 'gds', 'netlist', 'testbench', 'coverage', 'assertion',
        'design', 'verification', 'implementation', 'testing',
        'integration', 'validation', 'simulation', 'prototyping'
    ]
    
    # Check if text starts with action verbs
    starts_with_action = any(text_lower.startswith(action) for action in scope_actions)
    
    # Check if text contains scope keywords
    has_scope_keyword = any(keyword in text_lower for keyword in scope_keywords)
    
    # Check for action verbs anywhere in text
    has_action_anywhere = any(f' {action} ' in text_lower for action in scope_actions)
    
    # Format checks
    is_proper_length = 8 <= len(text) <= 300
    not_header = not text.isupper() and not text.endswith(':') and len(text.split()) >= 2
    
    return (starts_with_action or has_scope_keyword or has_action_anywhere) and is_proper_length and not_header

def is_pure_scope_action(text: str) -> bool:
    """Check if text is purely action-oriented (scope-like)"""
    text_lower = text.lower()
    
    action_starts = ['develop', 'design', 'implement', 'create', 'build',
                     'integrate', 'test', 'verify', 'validate', 'deliver']
    
    starts_with_action = any(text_lower.startswith(action) for action in action_starts)
    has_no_challenge_words = not any(word in text_lower for word in
                                     ['challenge', 'difficult', 'complex', 'constraint',
                                      'issue', 'problem', 'limitation', 'critical'])
    
    return starts_with_action and has_no_challenge_words

def is_challenge_item(text: str) -> bool:
    """Determine if text represents a challenge"""
    if not text or len(text) < 10:
        return False
    
    text_lower = text.lower()
    
    # Challenge indicators
    challenge_words = [
        'challenge', 'challenging', 'difficult', 'complex', 'critical',
        'issue', 'problem', 'risk', 'limitation', 'constraint',
        'bottleneck', 'obstacle', 'hurdle', 'demanding', 'critical path',
        'stringent', 'aggressive', 'tight', 'limited', 'constrained',
        'overcome', 'address', 'faced', 'mitigate', 'resolve',
        'achieve', 'meet', 'ensure', 'maintain', 'optimize', 'balance',
        'timing closure', 'power constraints', 'area constraints',
        'performance targets', 'schedule pressure', 'resource limitations'
    ]
    
    # Technical challenge patterns
    technical_challenges = [
        'mhz', 'ghz', 'timing', 'power', 'area', 'performance',
        'frequency', 'throughput', 'latency', 'bandwidth',
        'closure', 'convergence', 'margin', 'budget'
    ]
    
    # Count challenge indicators
    challenge_count = sum(1 for word in challenge_words if word in text_lower)
    technical_count = sum(1 for word in technical_challenges if word in text_lower)
    
    if challenge_count >= 1:
        return True
    
    if technical_count >= 2 and any(word in text_lower for word in ['achieve', 'meet', 'maintain', 'ensure']):
        return True
    
    # Specific patterns that indicate challenges
    challenge_patterns = [
        r'achieve\s+\d+', 
        r'maintain\s+\d+',
        r'meet\s+\d+',     
        r'ensure\s+\d+',  
        r'within\s+\d+',   
        r'less than\s+\d+',
        r'greater than\s+\d+', 
    ]
    
    for pattern in challenge_patterns:
        if re.search(pattern, text_lower):
            return True
    
    return False

def extract_program_description(content: str) -> str:
    """Extract program/project description"""
    
    # Look for main title patterns
    patterns = [
        r'#\s*#?\d*:?\s*([^\n]{10,200})',
        r'(?:PROJECT|PROGRAM)[:\s]*\n?([^\n]{10,200})',
        r'^[A-Z][A-Za-z0-9\s&,]{15,150}$',
    ]
    
    for pattern in patterns:
        matches = re.findall(pattern, content, re.IGNORECASE | re.MULTILINE)
        for match in matches:
            if isinstance(match, tuple):
                description = match[0].strip()
            else:
                description = match.strip()
            
            if 10 <= len(description) <= 300:
                return description
    
    # Get first meaningful line
    lines = [line.strip() for line in content.split('\n') if line.strip()]
    for line in lines[:3]:
        if len(line) > 20 and not line.startswith(('#', '•', '-', '*')):
            return line
    
    return ""

def extract_technologies(content: str) -> List[str]:
    """Extract technology information"""
    tech_items = []
    
    # Section-based extraction first
    tech_section_pattern = r"(?:Technologies?|Tools?|Platforms?)[:\s]*\n([\s\S]*?)(?=\n(?:Scope|Challenges?|Team|$))"
    section_matches = re.findall(tech_section_pattern, content, re.IGNORECASE)
    
    for section in section_matches:
        bullets = extract_all_bullets(section)
        for bullet in bullets:
            clean = clean_text(bullet)
            if 2 <= len(clean.split()) <= 10 and clean not in tech_items:
                tech_items.append(clean)
    
    # Known technology patterns
    known_tech = [
        (r'\b(VCS|Verdi|Spyglass|Formality|Synopsys)\b', None),
        (r'\b(Tessent\s*DFT)\b', None),
        (r'\b(UVM|SystemVerilog|Verilog|VHDL)\b', None),
        (r'\b(FPGA|Arria\s*10|Xilinx|Altera)\b', None),
        (r'\b(RTL|SOC|DFT|ASIC)\b', None),
        (r'\b(USB\s*\d+\.?\d*|GNSS|Magnetometer|IMU)\b', None),
        (r'\b(Cortex[-\s]A\d+|HPS|Hard\s*Processor\s*System)\b', None),
    ]
    
    for pattern, _ in known_tech:
        matches = re.findall(pattern, content, re.IGNORECASE)
        for match in matches:
            if match not in tech_items:
                tech_items.append(match)
    
    return tech_items[:20]

def is_already_captured(text: str, existing_items: List[str]) -> bool:
    """Check if text is already captured in existing items"""
    norm_text = normalize_text(text)
    
    for existing in existing_items:
        norm_existing = normalize_text(existing)
        
        if norm_text == norm_existing:
            return True
        
        if norm_text in norm_existing or norm_existing in norm_text:
            return True
        
        if has_significant_overlap(text, existing, threshold=0.7):
            return True
    
    return False

def has_significant_overlap(text1: str, text2: str, threshold: float = 0.7) -> bool:
    """Check if two texts have significant word overlap"""
    words1 = set(normalize_text(text1).split())
    words2 = set(normalize_text(text2).split())
    
    if not words1 or not words2:
        return False
    
    intersection = words1.intersection(words2)
    smaller_set = min(len(words1), len(words2))
    
    return len(intersection) / smaller_set >= threshold

def should_include_as_challenge(text: str, existing_challenges: List[str],
                                excluded_items: List[str]) -> bool:
    """Determine if text should be included as challenge"""
    if len(text) < 15 or len(text) > 300:
        return False
    
    if is_section_header(text):
        return False
    
    if is_already_captured(text, existing_challenges):
        return False
    
    if is_already_captured(text, excluded_items):
        return False
    
    if not is_challenge_item(text):
        return False
    
    if is_pure_scope_action(text):
        return False
    
    return True

def is_section_header(text: str) -> bool:
    """Determine if text is a section header"""
    return (text.isupper() or
            text.endswith(':') or
            (len(text.split()) <= 3 and text[0].isupper()) or
            any(word in text.lower() for word in ['slide', 'page', 'section']))

def extract_scope_of_work(content: str, excluded_items: List[str] = None) -> List[str]:
    """Extract scope of work with improved detection - LIMITED TO 3 ITEMS"""
    if excluded_items is None:
        excluded_items = []
    
    scope_items = []
    
    # Section detection patterns
    section_patterns = [
        r"(?:Scope\s*of\s*(?:Work|Services|Engagement)|Project\s*(?:Scope|Activities)|Our\s*(?:Scope|Contribution)|Tessolve['s]?\s*(?:Scope|Role)|Scope|Deliverables|Key\s*(?:Deliverables|Activities)|Activities|Responsibilities|Services\s*(?:Provided|Overview)|Work\s*(?:Performed|Breakdown)|Our\s*Contribution|Engagement\s*(?:Scope|Deliverables)|Project\s*Execution|What\s*We\s*Do|Our\s*Work|Services\s*Offered|Work\s*Scope|Technical\s*Scope)[:\s]*\n([\s\S]*?)(?=\n(?:Key\s*Challenges?|Challenges?|Technical\s*Challenges?|Technologies?|Tools?|Team|Conclusion|Thank|Q&A|$|\Z))",
        r"(?:Services?|Offerings?|What We Do)[:\s]*\n([\s\S]*?)(?=\n(?:Challenges|Technologies|Team|$))"
    ]
    
    # First, try to find explicit scope sections
    section_found = False
    for section_pattern in section_patterns:
        section_matches = re.findall(section_pattern, content, re.IGNORECASE)
        if section_matches:
            section_found = True
            logger.info(f"Found scope section with pattern: {section_pattern[:50]}...")
            for section in section_matches:
                bullets = extract_all_bullets(section)
                logger.info(f"Found {len(bullets)} bullets in scope section")
                
                for bullet in bullets:
                    bullet_clean = clean_text(bullet)
                    if (bullet_clean and 
                        len(bullet_clean) >= 8 and 
                        is_scope_item(bullet_clean) and
                        not is_already_captured(bullet_clean, scope_items + excluded_items)):
                        scope_items.append(bullet_clean)
                        logger.info(f"Added scope item: {bullet_clean[:50]}...")
            break
    
    # If no explicit section found or too few items, use aggressive extraction
    if not section_found or len(scope_items) < 3:
        logger.info(f"No scope section found or too few items ({len(scope_items)}). Using aggressive extraction...")
        
        # Extract ALL bullets from entire content
        all_bullets = extract_all_bullets(content)
        logger.info(f"Found {len(all_bullets)} total bullets in content")
        
        for bullet in all_bullets:
            bullet_clean = clean_text(bullet)
            if (bullet_clean and 
                len(bullet_clean) >= 8 and 
                is_scope_item(bullet_clean) and
                not is_already_captured(bullet_clean, scope_items + excluded_items)):
                scope_items.append(bullet_clean)
                logger.info(f"Added fallback scope item: {bullet_clean[:50]}...")
    
    # Look for action-oriented sentences
    if len(scope_items) < 3:
        logger.info("Using sentence-level extraction for scope items")
        sentences = re.split(r'[.•\-\*]\s+', content)
        for sentence in sentences:
            sentence_clean = clean_text(sentence)
            if (sentence_clean and 
                len(sentence_clean) >= 10 and 
                is_scope_item(sentence_clean) and
                not is_already_captured(sentence_clean, scope_items + excluded_items)):
                scope_items.append(sentence_clean)
                logger.info(f"Added sentence scope item: {sentence_clean[:50]}...")
    
    # ENFORCE 3 ITEM LIMIT - select the best 3 scope items
    if len(scope_items) > 3:
        logger.info(f"Reducing scope items from {len(scope_items)} to 3")
        
        # Score items based on importance indicators
        scored_items = []
        for item in scope_items:
            score = 0
            item_lower = item.lower()
            
            # Higher score for items that start with action verbs
            action_starts = ['develop', 'design', 'implement', 'create', 'build',
                           'integrate', 'test', 'verify', 'validate', 'deliver']
            if any(item_lower.startswith(action) for action in action_starts):
                score += 3
            
            # Higher score for technical specificity
            technical_terms = ['soc', 'asic', 'fpga', 'rtl', 'uvm', 'verification',
                             'validation', 'synthesis', 'timing', 'power', 'dft']
            if any(term in item_lower for term in technical_terms):
                score += 2
            
            # Higher score for appropriate length (not too short, not too long)
            if 15 <= len(item) <= 120:
                score += 1
            
            scored_items.append((item, score))
        
        # Sort by score and take top 3
        scored_items.sort(key=lambda x: x[1], reverse=True)
        scope_items = [item for item, score in scored_items[:3]]
    
    logger.info(f"Final scope items extracted: {len(scope_items)}")
    return scope_items

def extract_key_challenges(content: str, excluded_items: List[str] = None) -> List[str]:
    """Extract key challenges with strict filtering"""
    if excluded_items is None:
        excluded_items = []
    
    challenges = []
    
    # Section detection
    section_pattern = r"(?:Key\s*Challenges?|Challenges?\s*Address|Challenges?|Technical\s*Challenges?|Customer\s*Challenges?|Project\s*Challenges?|Major\s*Challenges?|Pain\s*Points|Issues?\s*Faced|Issues?\s*Overcome|Problems?\s*Solved|Difficulties|Constraints?|Obstacles)[:\s]*\n([\s\S]*?)(?=\n(?:Scope|Technologies?|Tools?|Team|Conclusion|Thank|Q&A|$|\Z))"
    section_matches = re.findall(section_pattern, content, re.IGNORECASE)
    
    if section_matches:
        for section in section_matches:
            bullets = extract_all_bullets(section)
            for bullet in bullets:
                bullet_clean = clean_text(bullet)
                if should_include_as_challenge(bullet_clean, challenges, excluded_items):
                    challenges.append(bullet_clean)
    else:
        # Only extract when NO challenge section exists
        all_bullets = extract_all_bullets(content)
        for bullet in all_bullets:
            bullet_clean = clean_text(bullet)
            if should_include_as_challenge(bullet_clean, challenges, excluded_items):
                challenges.append(bullet_clean)
    
    return challenges[:10]

def extract_slide_title(content: str) -> str:
    """Extract proper slide title from content - ROBUST VERSION"""
    if not content or not content.strip():
        return "Project Details"
    
    lines = [line.strip() for line in content.split('\n') if line.strip()]
    
    if not lines:
        return "Project Details"
    
    # Strict exclusion patterns
    exclude_patterns = [
        r'^copyright.*\d{4}',
        r'^confidential.*$',
        r'^©.*\d{4}',
        r'^evaluation only',
        r'^created with aspose',
        r'^aspose\.slides',
        r'^page \d+ of \d+$',
        r'^slide \d+$',
        r'^\d+$',
    ]
    
    def should_exclude(line: str) -> bool:
        line_lower = line.lower()
        for pattern in exclude_patterns:
            if re.search(pattern, line_lower):
                return True
        return False
    
    # Technical project keywords
    project_keywords = [
        'soc', 'asic', 'fpga', 'mcu', 'chip', 'processor', 'silicon',
        'design', 'verification', 'implementation', 'development',
        'architecture', 'subsystem', 'module', 'ip', 'core'
    ]
    
    # Strategy 1: Look for technical project titles in first lines
    for i, line in enumerate(lines[:6]):
        if should_exclude(line):
            continue
            
        line_lower = line.lower()
        line_length = len(line)
        
        if line_length < 8 or line_length > 100:
            continue
            
        # Skip lines that are obviously content
        if re.match(r'^[\s•\-\*►▪○●◆■\u2022\u2023\u2043]', line):
            continue
        
        # Check for technical project keywords
        keyword_count = sum(1 for keyword in project_keywords if keyword in line_lower)
        
        # Valid project title must have technical content and not be a slide topic
        if (keyword_count >= 1 and 
            not is_slide_topic(line) and
            not looks_like_content(line)):
            
            logger.info(f"Found technical project title (line {i}): '{line}'")
            return clean_title_text(line)
    
    # Strategy 2: Look for explicit case study patterns with technical content
    title_patterns = [
        r'Case Study\s*(?:#\s*)?\d*\s*[:\-]?\s*([^\n]{10,80}?(?:soc|asic|fpga|mcu|chip|design|verification|implementation)[^\n]{0,50})',
        r'Project\s*(?:#\s*)?\d*\s*[:\-]?\s*([^\n]{10,80}?(?:soc|asic|fpga|mcu|chip|design|verification|implementation)[^\n]{0,50})',
    ]
    
    full_content = ' '.join(lines[:8])
    for pattern in title_patterns:
        matches = re.findall(pattern, full_content, re.IGNORECASE)
        for match in matches:
            if isinstance(match, tuple):
                title_candidate = match[0].strip()
            else:
                title_candidate = match.strip()
                
            if (10 <= len(title_candidate) <= 100 and 
                not is_slide_topic(title_candidate)):
                logger.info(f"Found technical case study title: '{title_candidate}'")
                return clean_title_text(title_candidate)
    
    # Strategy 3: Look for main titles that are not slide topics
    for i, line in enumerate(lines[:5]):
        if should_exclude(line):
            continue
            
        line_length = len(line)
        if line_length < 10 or line_length > 80:
            continue
            
        if re.match(r'^[\s•\-\*]', line):
            continue
            
        # Skip slide topics
        if is_slide_topic(line):
            continue
            
        words = line.split()
        word_count = len(words)
        
        # Valid title characteristics
        if (word_count >= 2 and word_count <= 6 and 
            line[0].isupper() and 
            not line.endswith(('.', ',', ';', ':')) and
            not looks_like_content(line)):
            
            logger.info(f"Found main title (line {i}): '{line}'")
            return clean_title_text(line)
    
    # Strategy 4: Use first line that meets basic title criteria
    for line in lines:
        if (not should_exclude(line) and 
            len(line) >= 10 and len(line) <= 100 and
            not re.match(r'^[\s•\-\*]', line) and
            not is_slide_topic(line) and
            not looks_like_content(line)):
            logger.info(f"Using first valid line as title: '{line}'")
            return clean_title_text(line)
    
    return "Project Details"

def is_slide_topic(text: str) -> bool:
    """Check if text is a slide topic rather than a project title"""
    if not text:
        return False
    
    text_lower = text.lower()
    
    # Common slide topics that should NOT be used as project titles
    slide_topics = {
        'team', 'team size', 'team structure', 'team members', 'team overview',
        'overview', 'introduction', 'background', 'agenda',
        'scope', 'scope of work', 'scope overview',
        'challenges', 'key challenges', 'technical challenges',
        'technology', 'technologies', 'tools', 'platform',
        'methodology', 'approach', 'process', 'workflow',
        'results', 'achievements', 'milestones', 'deliverables',
        'timeline', 'schedule', 'plan', 'roadmap',
        'summary', 'conclusion', 'next steps', 'recommendations',
        'contact', 'q&a', 'questions', 'thank you',
        'objective', 'objectives', 'goal', 'goals'
    }
    
    # Exact matches for common slide topics
    if text_lower in slide_topics:
        return True
    
    # Check for topic patterns
    topic_patterns = [
        r'^.*overview$',
        r'^.*summary$',
        r'^.*introduction$',
        r'^.*background$',
        r'^team.*$',
        r'^.*timeline$',
        r'^.*schedule$',
        r'^.*agenda$',
        r'^.*contact$',
        r'^.*q\s*&\s*a$',
    ]
    
    for pattern in topic_patterns:
        if re.match(pattern, text_lower):
            return True
    
    # Very short texts are often topics
    words = text.split()
    if len(words) <= 2 and len(text) < 25:
        return True
    
    return False

def looks_like_content(text: str) -> bool:
    """Check if text looks like content rather than a title"""
    if not text:
        return True
    
    text_lower = text.lower()
    
    # Content indicators
    content_indicators = [
        'this slide', 'the following', 'as shown', 'below:', 'above:',
        'figure', 'table', 'diagram', 'image', 'please note',
        'we have', 'our team', 'the team', 'key points', 'bullets',
        'details:', 'description:', 'summary:', 'note:', 'important:',
        'as per', 'according to', 'based on', 'in this'
    ]
    
    if any(indicator in text_lower for indicator in content_indicators):
        return True
    
    # Sentences that are too long or have specific punctuation
    if (len(text.split()) > 10 or 
        text.count(',') > 2 or 
        text.count(';') > 0 or
        text.count(':') > 1):
        return True
    
    # Lines that start with lowercase (unless first word is acronym)
    if text[0].islower() and not text.split()[0].upper() in ['SOC', 'ASIC', 'FPGA', 'MCU', 'IP', 'CPU', 'GPU', 'DSP', 'USB']:
        return True
    
    return False

def clean_title_text(title: str) -> str:
    """Clean and format title text"""
    if not title:
        return "Project Details"
    
    # Remove extra whitespace
    title = re.sub(r'\s+', ' ', title).strip()
    
    # Remove common prefixes
    prefixes = [
        r'^title\s*[:\-]\s*',
        r'^slide\s*\d*\s*[:\-]\s*',
        r'^page\s*\d*\s*[:\-]\s*',
        r'^#\s*\d*\s*[:\-]\s*',
    ]
    
    for prefix in prefixes:
        title = re.sub(prefix, '', title, flags=re.IGNORECASE)
    
    # Remove bullet markers
    title = re.sub(r'^[\s•\-\*►▪○●◆■\u2022\u2023\u2043]+', '', title)
    
    # Remove leading numbers with punctuation (but keep case study numbers)
    if not re.match(r'Case Study\s+#?\s*\d+', title, re.IGNORECASE):
        title = re.sub(r'^\s*\d+\s*[\.\):\-]\s*', '', title)
    
    # Clean artifacts but preserve case study patterns
    if not re.match(r'Case Study\s+#?\s*\d+', title, re.IGNORECASE):
        title = re.sub(r'\[.*?\]', '', title)
        title = re.sub(r'\(.*?\)', '', title)
    
    title = title.strip()
    
    if not title or len(title) < 2:
        return "Project Details"
    
    # Handle case study numbering
    case_study_match = re.match(r'(Case Study\s+#?\s*\d+)\s*[:\-]?\s*(.+)', title, re.IGNORECASE)
    if case_study_match:
        case_study_part = case_study_match.group(1)
        content_part = case_study_match.group(2)
        
        # Format case study part
        case_study_part = re.sub(r'#\s*', '', case_study_part)
        case_study_part = case_study_part.title()
        
        # Only use content part if it's not a slide topic
        if content_part.strip() and not is_slide_topic(content_part):
            return f"{case_study_part}: {clean_title_text(content_part)}"
        else:
            return case_study_part
    
    # Format title properly
    words = title.split()
    if len(words) <= 8:
        formatted_words = []
        for i, word in enumerate(words):
            if word.upper() in ['SOC', 'ASIC', 'FPGA', 'MCU', 'RTL', 'DFT', 'UVM', 'IP', 'CPU', 'GPU', 'DSP', 'USB', 'PCIe', 'DDR']:
                formatted_words.append(word.upper())
            elif '-' in word:
                parts = word.split('-')
                formatted_parts = []
                for part in parts:
                    if part.upper() in ['SOC', 'ASIC', 'FPGA', 'MCU', 'RTL', 'DFT', 'UVM', 'IP']:
                        formatted_parts.append(part.upper())
                    else:
                        formatted_parts.append(part.capitalize())
                formatted_words.append('-'.join(formatted_parts))
            elif i == 0 or len(word) > 3:
                formatted_words.append(word.capitalize())
            else:
                formatted_words.append(word.lower())
        return ' '.join(formatted_words)
    
    return title

def extract_structured_data_from_slide(content: str) -> Dict[str, Any]:
    """Extract structured data from slide content"""
    
    result = {
        "program_description": "",
        "scope_of_work": [],
        "technologies": [],
        "key_challenges": [],
        "customer_name": "",
        "domain": ""
    }
    
    logger.info(f"Processing content length: {len(content)}")
    
    # Extract title FIRST
    title = extract_slide_title(content)
    logger.info(f"Extracted title: '{title}'")
    
    # Extract program description
    result["program_description"] = extract_program_description(content)
    
    # Extract technologies
    tech_items = extract_technologies(content)
    result["technologies"] = tech_items
    
    # Extract scope of work - LIMITED TO 3 ITEMS
    scope_items = extract_scope_of_work(content, excluded_items=[])
    result["scope_of_work"] = scope_items[:3]
    
    # Extract challenges
    challenges = extract_key_challenges(content, excluded_items=tech_items)
    result["key_challenges"] = challenges
    
    logger.info(f"Extracted: {len(result['scope_of_work'])} scope, {len(result['technologies'])} tech, {len(result['key_challenges'])} challenges")
    
    return result


def ppt_to_pdf(ppt_path: str, pdf_path: str) -> bool:
    """Convert PowerPoint file to PDF using Aspose.Slides"""
    if not ASPOSE_AVAILABLE:
        logger.warning("Aspose.Slides not available. Cannot convert PPT to PDF.")
        return False
    
    try:
        presentation = slides.Presentation(ppt_path)
        presentation.save(pdf_path, slides.export.SaveFormat.PDF)
        logger.info(f"Successfully converted {ppt_path} to {pdf_path}")
        return True
    except Exception as e:
        logger.error(f"PPT to PDF conversion failed: {e}")
        return False

def extract_text_from_pdf_to_txt(pdf_path: str, txt_path: str) -> bool:
    """Extract text from PDF and save to TXT file"""
    try:
        pdf = fitz.open(pdf_path)
        with open(txt_path, 'w', encoding='utf-8') as txt_file:
            for page_num in range(len(pdf)):
                page = pdf[page_num]
                text = page.get_text()
                if text.strip():
                    cleaned_text = remove_watermark_text(text)
                    txt_file.write(f"=== Page {page_num + 1} ===\n")
                    txt_file.write(cleaned_text)
                    txt_file.write("\n\n")
        pdf.close()
        logger.info(f"Successfully extracted text from PDF to {txt_path}")
        return True
    except Exception as e:
        logger.error(f"PDF to TXT extraction failed: {e}")
        return False

def extract_text_from_txt_file(txt_path: str) -> List[Dict[str, Any]]:
    """Extract structured data from TXT file"""
    try:
        logger.info(f"Starting extraction from TXT file: {txt_path}")
        
        with open(txt_path, 'r', encoding='utf-8') as file:
            content = file.read()
        
        logger.info(f"Read {len(content)} characters from TXT file")
        
        # Split content by pages
        pages = re.split(r'=== Page \d+ ===', content)
        slides_data = []
        
        logger.info(f"Found {len(pages)} pages in TXT file")
        
        for i, page_content in enumerate(pages):
            if page_content.strip():
                cleaned_content = page_content.strip()
                logger.debug(f"Page {i+1} content length: {len(cleaned_content)}")
                
                if len(cleaned_content) > 80:
                    slide_data = extract_structured_data_from_slide(cleaned_content)
                    
                    data_fields = sum([
                        bool(slide_data['program_description']),
                        bool(slide_data['customer_name']),
                        bool(slide_data['domain']),
                        bool(slide_data['scope_of_work']),
                        bool(slide_data['technologies']),
                        bool(slide_data['key_challenges'])
                    ])
                    
                    if data_fields >= 1:
                        slide_data["slide_number"] = i + 1
                        slide_data["title"] = extract_slide_title(cleaned_content)
                        slide_data["content"] = cleaned_content
                        slide_data["source"] = f"txt_page_{i+1}"
                        slides_data.append(slide_data)
                        logger.info(f"Processed slide {i + 1}: '{slide_data['title']}' with {data_fields} fields")
                    else:
                        logger.debug(f"Skipping page {i+1} - insufficient structured data")
                else:
                    logger.debug(f"Skipping page {i+1} - insufficient content")
        
        logger.info(f"Successfully extracted {len(slides_data)} structured slides from TXT file")
        return slides_data
        
    except Exception as e:
        logger.error(f"TXT file processing failed: {e}")
        return []

def extract_text_direct_from_ppt(file_bytes: bytes) -> List[Dict[str, Any]]:
    """Extract text directly from PPT without conversion"""
    try:
        ppt_file = io.BytesIO(file_bytes)
        prs = Presentation(ppt_file)
        slides_data = []
        
        logger.info(f"Extracting text directly from PPT ({len(file_bytes)} bytes)")
        
        for i, slide in enumerate(prs.slides):
            slide_title = ""
            slide_content = ""
            title_shape_text = ""
            
            # Extract title - only from title shape, take first line only
            if slide.shapes.title:
                title_shape_text = slide.shapes.title.text.strip()
                # Take only the first line as the actual title
                slide_title = title_shape_text.split('\n')[0].strip()
                logger.debug(f"Slide {i+1} - Title shape full text: {title_shape_text[:200]}")
                logger.debug(f"Slide {i+1} - Extracted title (first line): {slide_title}")
            
            # Extract content from all non-title shapes
            for shape in slide.shapes:
                if hasattr(shape, 'has_text_frame') and shape.has_text_frame and shape.text:
                    text = shape.text.strip()
                    if text:
                        # Skip if this is the title shape (already extracted)
                        if slide.shapes.title and shape == slide.shapes.title:
                            logger.debug(f"Slide {i+1} - Skipping title shape")
                            continue
                        logger.debug(f"Slide {i+1} - Adding content from shape: {text[:100]}")
                        slide_content += text + "\n"
            
            # Remove any lines from content that were in the title shape
            if title_shape_text and slide_content:
                for title_line in title_shape_text.split('\n'):
                    if title_line.strip():
                        slide_content = slide_content.replace(title_line + '\n', '')
                        slide_content = slide_content.replace(title_line, '', 1)
            
            # If no title found from title shape, use first line of content as title
            if not slide_title and slide_content:
                lines = slide_content.split('\n')
                for line in lines:
                    line_stripped = line.strip()
                    # Use first non-empty line that looks like a title (not too long)
                    if line_stripped and len(line_stripped) < 100 and not line_stripped.startswith('•'):
                        slide_title = line_stripped
                        # Remove this line from content
                        slide_content = slide_content.replace(line, '', 1)
                        break
            
            structured_data = extract_structured_data_from_slide(slide_content)
            
            slide_info = {
                "slide_number": i+1,
                "title": slide_title or f"Slide {i+1}",
                "content": slide_content.strip(),
                "source": "direct_ppt_extraction",
                **structured_data
            }
            
            slides_data.append(slide_info)
            
            # Log progress
            if (i + 1) % 10 == 0:
                logger.info(f"Processed {i + 1} slides...")
        
        logger.info(f"Extracted {len(slides_data)} slides using direct PPT extraction")
        return slides_data
    except Exception as e:
        logger.error(f"Direct PPT extraction failed: {e}")
        return []

def extract_text_from_ppt_file(uploaded_file) -> Optional[List[Dict[str, Any]]]:
    """Extract text from uploaded PowerPoint file"""
    try:
        filename = uploaded_file.name if hasattr(uploaded_file, 'name') else 'unknown'
        file_extension = Path(filename).suffix.lower()
        
        logger.info(f"Processing file: {filename} (extension: {file_extension})")
        
        if file_extension in ['.ppt', '.pptx']:
            logger.info("Processing PowerPoint file...")
            file_bytes = uploaded_file.read() if hasattr(uploaded_file, 'read') else uploaded_file
            
            # Save original PPT temporarily
            with tempfile.NamedTemporaryFile(delete=False, suffix=file_extension) as temp_ppt:
                if isinstance(file_bytes, bytes):
                    temp_ppt.write(file_bytes)
                else:
                    temp_ppt.write(file_bytes.read())
                temp_ppt_path = temp_ppt.name
            
            temp_pdf_path = None
            temp_txt_path = None
            
            try:
                # Try Aspose conversion first
                if ASPOSE_AVAILABLE:
                    logger.info("Attempting PPT to PDF conversion using Aspose.Slides")
                    with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as temp_pdf:
                        temp_pdf_path = temp_pdf.name
                    
                    conversion_success = ppt_to_pdf(temp_ppt_path, temp_pdf_path)
                    
                    if conversion_success:
                        logger.info("PPT to PDF conversion successful")
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.txt') as temp_txt:
                            temp_txt_path = temp_txt.name
                        
                        pdf_extraction_success = extract_text_from_pdf_to_txt(temp_pdf_path, temp_txt_path)
                        
                        if pdf_extraction_success:
                            logger.info("PDF to TXT extraction successful - now extracting structured data from TXT file")
                            slides_data = extract_text_from_txt_file(temp_txt_path)
                            if slides_data:
                                logger.info(f"Successfully extracted {len(slides_data)} structured slides from TXT file")
                                return slides_data
                
                # Extract directly from PPT using python-pptx
                logger.info("Using direct PPT text extraction with python-pptx")
                return extract_text_direct_from_ppt(file_bytes if isinstance(file_bytes, bytes) else file_bytes.read())
                
            finally:
                # Clean up temp files
                for temp_path in [temp_ppt_path, temp_pdf_path, temp_txt_path]:
                    if temp_path and os.path.exists(temp_path):
                        try:
                            os.unlink(temp_path)
                            logger.debug(f"Cleaned up temp file: {temp_path}")
                        except Exception as e:
                            logger.debug(f"Failed to delete temp file {temp_path}: {e}")
        
        elif file_extension == '.pdf':
            logger.info("Processing PDF file...")
            file_bytes = uploaded_file.read() if hasattr(uploaded_file, 'read') else uploaded_file
            
            with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as temp_pdf:
                if isinstance(file_bytes, bytes):
                    temp_pdf.write(file_bytes)
                else:
                    temp_pdf.write(file_bytes.read())
                temp_pdf_path = temp_pdf.name
            
            temp_txt_path = None
            
            try:
                with tempfile.NamedTemporaryFile(delete=False, suffix='.txt') as temp_txt:
                    temp_txt_path = temp_txt.name
                
                extract_success = extract_text_from_pdf_to_txt(temp_pdf_path, temp_txt_path)
                
                if extract_success:
                    logger.info("PDF to TXT extraction successful - now extracting structured data from TXT file")
                    slides_data = extract_text_from_txt_file(temp_txt_path)
                    if slides_data:
                        logger.info(f"Successfully extracted {len(slides_data)} structured slides from TXT file")
                        return slides_data
                
                return None
                
            finally:
                for temp_path in [temp_pdf_path, temp_txt_path]:
                    if temp_path and os.path.exists(temp_path):
                        try:
                            os.unlink(temp_path)
                            logger.debug(f"Cleaned up temp file: {temp_path}")
                        except Exception as e:
                            logger.debug(f"Failed to delete temp file {temp_path}: {e}")
        
        else:
            logger.error(f"Unsupported file type: {file_extension}")
            return None
    except Exception as e:
        logger.error(f"Error processing file: {str(e)}")
        return None


def find_shared_keywords(text1: str, text2: str) -> List[str]:
    """Find shared keywords between two texts"""
    if not text1 or not text2:
        return []
    
    words1 = set(re.findall(r'\b[a-zA-Z]{5,}\b', text1.lower()))
    words2 = set(re.findall(r'\b[a-zA-Z]{5,}\b', text2.lower()))
    
    stop_words = {
        "project", "design", "verification", "implementation", "development",
        "system", "based", "using", "including", "following", "various",
        "different", "several", "multiple", "various", "specific"
    }
    
    shared = words1.intersection(words2) - stop_words
    
    tech_terms1 = set(re.findall(r'\b(?:soc|asic|fpga|rtl|dft|uvm|ip|cpu|gpu|dsp|ram|rom|io|usb|pcie|ddr|lpddr|mipi|hdmi)\b', text1.lower()))
    tech_terms2 = set(re.findall(r'\b(?:soc|asic|fpga|rtl|dft|uvm|ip|cpu|gpu|dsp|ram|rom|io|usb|pcie|ddr|lpddr|mipi|hdmi)\b', text2.lower()))
    
    shared_tech = tech_terms1.intersection(tech_terms2)
    
    return list(shared.union(shared_tech))

def clean_project_title(title: str) -> str:
    """Clean and normalize project titles"""
    if not title.strip():
        return "Unknown Project"
    
    continuation_indicators = ["contd", "continued", "cont...", "...", "(contd)", "(continued)"]
    cleaned = title
    for indicator in continuation_indicators:
        cleaned = re.sub(r'\s*' + re.escape(indicator) + r'[\.]*\s*', '', cleaned, flags=re.IGNORECASE)
    
    if re.match(r'^Case Study\s*[:#]?\s*', cleaned, re.IGNORECASE):
        return "Case Study - Project Details"
    
    cleaned = re.sub(r'\([^)]*\)', '', cleaned)
    cleaned = re.sub(r'[^\w\s#:-]', ' ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    
    words = cleaned.split()
    if len(words) > 1:
        major_words = []
        for i, word in enumerate(words):
            if i == 0 or len(word) > 3 or word.lower() in ['soc', 'mcu', 'asic', 'fpga', 'ip', 'rtl', 'gds']:
                major_words.append(word.capitalize())
            else:
                major_words.append(word.lower())
        cleaned = ' '.join(major_words)
    else:
        cleaned = cleaned.capitalize()
    
    return cleaned

def normalize_project_name(name: str) -> str:
    """Normalize project name for comparison"""
    normalized = name.lower()
    normalized = re.sub(r'^(case study|project|customer|client)\s*[#:]?\s*', '', normalized)
    normalized = re.sub(r'\s*(contd|continued|cont\.?\.?)\s*', '', normalized)
    normalized = re.sub(r'[^\w\s]', ' ', normalized)
    normalized = re.sub(r'\s+', ' ', normalized).strip()
    return normalized

def are_projects_similar(name1: str, name2: str) -> bool:
    """Check if two project names are similar"""
    norm1 = normalize_project_name(name1)
    norm2 = normalize_project_name(name2)
    
    if norm1 == norm2:
        return True
    
    num1 = re.findall(r'\d+', norm1)
    num2 = re.findall(r'\d+', norm2)
    
    if num1 and num2 and num1 == num2:
        base1 = re.sub(r'\d+', '', norm1).strip()
        base2 = re.sub(r'\d+', '', norm2).strip()
        if base1 == base2:
            return True
    
    return False

def has_technical_content(content: str) -> bool:
    """Check if content has substantial technical information"""
    if not content or len(content) < 50:
        return False
    
    content_lower = content.lower()
    
    technical_terms = [
        'design', 'develop', 'implement', 'verify', 'validate', 'test',
        'architecture', 'module', 'component', 'interface', 'protocol',
        'synthesis', 'timing', 'power', 'area', 'performance',
        'clock', 'frequency', 'throughput', 'latency', 'bandwidth'
    ]
    
    technical_count = sum(1 for term in technical_terms if term in content_lower)
    
    return technical_count >= 2

def is_likely_project_content(content: str) -> bool:
    """Check if content suggests this is a project slide"""
    if not content or len(content) < 30:
        return False
    
    content_lower = content.lower()
    
    project_indicators = [
        'scope of work', 'scope', 'deliverables', 'objectives', 'requirements',
        'architecture', 'specification', 'timeline', 'milestone', 'delivery',
        'customer', 'client', 'challenge', 'solution', 'implementation',
        'verification', 'validation', 'testing', 'integration'
    ]
    
    technical_indicators = [
        'soc', 'asic', 'fpga', 'rtl', 'vhdl', 'verilog', 'systemverilog', 'uvm',
        'synthesis', 'timing', 'power', 'area', 'performance', 'clock', 'frequency',
        'interface', 'protocol', 'bus', 'fabric', 'memory', 'dram', 'ddr',
        'processor', 'cpu', 'gpu', 'dsp', 'accelerator', 'ip', 'core'
    ]
    
    project_count = sum(1 for indicator in project_indicators if indicator in content_lower)
    technical_count = sum(1 for indicator in technical_indicators if indicator in content_lower)
    
    return (project_count >= 2) or (technical_count >= 3) or (project_count + technical_count >= 3)

def merge_and_clean_projects(projects: Dict[str, List[Dict]]) -> Dict[str, List[Dict]]:
    """Merge similar projects and ensure clean titles"""
    project_names = list(projects.keys())
    merged_projects = {}
    merged = set()
    
    for i, name1 in enumerate(project_names):
        if name1 in merged:
            continue
        
        clean_name1 = clean_project_title(name1)
        merged_projects[clean_name1] = projects[name1]
        
        for j, name2 in enumerate(project_names[i+1:], i+1):
            if name2 in merged:
                continue
            
            clean_name2 = clean_project_title(name2)
            if are_projects_similar(clean_name1, clean_name2):
                merged_projects[clean_name1].extend(projects[name2])
                merged.add(name2)
            elif clean_name1 == clean_name2:
                merged_projects[clean_name1].extend(projects[name2])
                merged.add(name2)
    
    return merged_projects

def identify_projects(slides_data: List[Dict]) -> Dict[str, List[Dict]]:
    """Identify and group slides by project"""
    if not slides_data:
        return {}
    
    projects = {}
    current_project = None
    
    for slide in slides_data:
        title = slide["title"].lower()
        original_title = slide["title"]
        content = slide["content"]
        slide_number = slide["slide_number"]
        
        is_continuation = any(indicator in title for indicator in ["contd", "continued", "cont...", "(contd", "(continued)", "..."])
        
        is_project_slide = (
            any(indicator in title for indicator in [
                "case study", "project", "customer", "client", "soc", "mcu", "asic", "fpga",
                "design", "verification", "implementation", "development", "architecture",
                "chip", "processor", "silicon", "ip", "subsystem", "module"
            ]) or
            re.search(r'case study\s*[#:]?\s*\d+|project\s*[#:]?\s*\d+', title, re.IGNORECASE) or
            re.search(r'#\d+|\d+:', title) or
            any(term in title for term in ['soc', 'mcu', 'asic', 'fpga', 'rtl', 'dft', 'uvm']) or
            is_likely_project_content(content)
        ) and not is_continuation
        
        if current_project and is_continuation:
            projects.setdefault(current_project, []).append(slide)
            logger.debug(f"Added continuation slide {slide_number} to project: {current_project}")
        elif is_project_slide:
            base_title = clean_project_title(original_title)
            current_project = base_title
            # Store original title in the first slide's metadata
            slide['original_project_title'] = original_title
            projects.setdefault(current_project, []).append(slide)
            logger.debug(f"Started new project: {current_project} from slide {slide_number}")
        elif current_project:
            if current_project in projects:
                current_project_content = " ".join([s["content"] for s in projects[current_project]])
                shared_keywords = find_shared_keywords(current_project_content, content)
                
                if (len(shared_keywords) >= 2 and len(content) > 20) or has_technical_content(content):
                    projects[current_project].append(slide)
                    logger.debug(f"Added related slide {slide_number} to project: {current_project}")
                else:
                    if len(content) > 50 and has_technical_content(content):
                        current_project = f"Project from Slide {slide['slide_number']}"
                        projects[current_project] = [slide]
                        logger.debug(f"Started new unnamed project: {current_project}")
        elif not current_project and len(content) > 50 and has_technical_content(content):
            current_project = f"Project from Slide {slide['slide_number']}"
            projects[current_project] = [slide]
            logger.debug(f"Started first project: {current_project}")
    
    projects = merge_and_clean_projects(projects)
    
    logger.info(f"Identified {len(projects)} projects: {list(projects.keys())}")
    return projects

def extract_case_study_data(project_slides: List[Dict]) -> Dict[str, Any]:
    """Extract case study data from project slides"""
    all_content = "\n".join([slide["content"] for slide in project_slides])
    project_title = project_slides[0]["title"] if project_slides else "Unknown Project"
    
    structured_data = extract_structured_data_from_slide(all_content)
    
    return {
        "customer": structured_data["customer_name"],
        "domain": structured_data["domain"],
        "scope_items": structured_data["scope_of_work"],
        "tech_items": structured_data["technologies"],
        "challenges": structured_data["key_challenges"],
        "program_description": structured_data["program_description"]
    }


CASE_STUDY_PROMPT_TEMPLATE = """
You are an expert technical writer specializing in semiconductor and IC design case studies.
Create a concise case study based on the following project information.

PROJECT INFORMATION:
{project_content}

Please structure your response as a JSON object with the following keys:
- "project_name": Use the exact project name provided in the EXTRACTED DATA section above. DO NOT modify it or put it in about_program.
- "customer_name": The customer name if mentioned, otherwise use "Confidential"
- "domain": The industry domain (e.g., Automotive, Telecommunications, Consumer Electronics, Industrial)
- "about_program": 1–2 short sentences summarizing the program objectives (keep it concise). DO NOT include the project name here - it goes in project_name field.
- "scope_of_work": A bulleted list of exactly 3 key scope items (as an array of strings, concise phrases 5-20 words each)
- "technology": A bulleted list of exactly 3-4 technology specifications (as an array of strings, concise phrases 2-15 words each)
- "key_challenges": A bulleted list of exactly 2-3 key challenges addressed (as an array of strings, concise descriptions 8-25 words each)

IMPORTANT GUIDELINES:
- Use the EXACT project name from EXTRACTED DATA - do not modify, summarize, or move it to about_program
- Scope items must be exactly 3 items - no more, no less
- Extract ONLY the most critical and distinctive items for each section
- Each bullet point should be concise and focused (not entire paragraphs)
- Avoid generic statements - be specific to this project
- Prioritize technical details over general descriptions
- Keep scope items action-oriented (e.g., "Designed X", "Implemented Y", "Verified Z")
- Keep technology items specific (e.g., "28nm CMOS", "UVM-based verification", "Synopsys DC")
- Keep challenges specific and measurable (e.g., "Achieving 500MHz timing closure", not "Timing was difficult")

Ensure the content is professional, technical, and suitable for a semiconductor industry case study.
Return ONLY valid JSON, no additional text.
"""

def format_extracted_data_with_llm(project_name: str, project_slides: List[Dict],
                                   extracted_data: Dict) -> Optional[Dict]:
    """
    Use LLM to format the extracted data into a polished case study.
    """
    try:
        all_content = "\n\n".join([
            f"Slide {slide['slide_number']}: {slide['title']}\n{slide['content']}"
            for slide in project_slides
        ])
        
        extracted_summary = f"""
EXTRACTED DATA:
Project Name: {project_name}
Customer: {extracted_data.get('customer', 'Not found')}
Domain: {extracted_data.get('domain', 'Not found')}
Program Description: {extracted_data.get('program_description', 'Not found')}

Scope of Work Items:
{chr(10).join(f"- {item}" for item in extracted_data.get('scope_items', [])) if extracted_data.get('scope_items') else "- Not found"}

Technology Items:
{chr(10).join(f"- {item}" for item in extracted_data.get('tech_items', [])) if extracted_data.get('tech_items') else "- Not found"}

Key Challenges:
{chr(10).join(f"- {item}" for item in extracted_data.get('challenges', [])) if extracted_data.get('challenges') else "- Not found"}

FULL SLIDE CONTENT:
{all_content}
"""
        
        prompt = CASE_STUDY_PROMPT_TEMPLATE.format(project_content=extracted_summary)
        
        logger.info(f"Calling LLM for project: {project_name}")
        response = invoke_model(prompt)
        
        json_match = re.search(r'\{.*\}', response, re.DOTALL)
        if json_match:
            json_str = json_match.group(0)
            case_study = json.loads(json_str)
            logger.info(f"Successfully parsed LLM response for {project_name}")
            return case_study
        else:
            case_study = json.loads(response)
            return case_study
            
    except json.JSONDecodeError as e:
        logger.error(f"Error parsing LLM JSON response: {e}")
        if 'response' in locals():
            logger.debug(f"Response was: {response[:500]}...")
        return None
    except Exception as e:
        logger.error(f"Error calling LLM: {e}")
        return None

def generate_case_study_for_project(project_name: str, project_slides: List[Dict],
                                    use_llm: bool = True) -> Dict[str, Any]:
    """
    Generate case study using extracted data, optionally formatted by LLM.
    """
    extracted_data = extract_case_study_data(project_slides)
    
    # Extract title from first slide that has both title and content
    actual_project_name = project_name
    for slide in project_slides:
        slide_title = slide.get("title", "").strip()
        slide_content = slide.get("content", "").strip()
        
        # Use the first slide that has both a title and content
        if slide_title and slide_content:
            actual_project_name = slide_title
            logger.info(f"Using slide title as project name: {actual_project_name}")
            break
    
    # If still using the cleaned project_name, try to get original_project_title
    if actual_project_name == project_name:
        for slide in project_slides:
            if 'original_project_title' in slide and slide['original_project_title']:
                actual_project_name = slide['original_project_title']
                logger.info(f"Found original_project_title: {actual_project_name}")
                break
    
    logger.info(f"Final project name: {actual_project_name}")
    
    if use_llm and LLM_AVAILABLE:
        llm_result = format_extracted_data_with_llm(actual_project_name, project_slides, extracted_data)
        if llm_result:
            # Ensure the project name is set correctly - use the extracted title
            llm_result["project_name"] = actual_project_name
            # Make sure the project name is not duplicated in about_program
            if "about_program" in llm_result:
                about_program = llm_result["about_program"]
                # Remove project name from about_program if it's there
                if actual_project_name.lower() in about_program.lower():
                    about_program = about_program.replace(actual_project_name, "").strip()
                    about_program = re.sub(r'^[:\-\s]+', '', about_program).strip()
                    about_program = re.sub(r'^(The|This|A)\s+', r'\1 ', about_program, flags=re.IGNORECASE)
                    if about_program:
                        llm_result["about_program"] = about_program
            return llm_result
        logger.warning(f"LLM formatting failed for {actual_project_name}, using extracted data only")
    
    # Fallback to extracted data
    case_study = {
        "project_name": actual_project_name,
        "customer_name": extracted_data["customer"] if extracted_data["customer"] else "Confidential",
        "domain": extracted_data["domain"] if extracted_data["domain"] else "Not Available",
        "about_program": extracted_data["program_description"] if extracted_data["program_description"] else f"The project aimed to deliver a comprehensive semiconductor solution with enhanced performance, robust integration, and advanced verification capabilities.",
        "scope_of_work": extracted_data["scope_items"][:3] if extracted_data["scope_items"] else ["Scope is not available in the input PPT"],
        "technology": extracted_data["tech_items"][:4] if extracted_data["tech_items"] else ["Technologies are not available in the input PPT"],
        "key_challenges": extracted_data["challenges"][:3] if extracted_data["challenges"] else ["Key challenges are not available in the input PPT"]
    }
    
    return case_study


def extract_text_from_ppt(uploaded_file) -> Optional[List[Dict[str, Any]]]:
    """Wrapper for backward compatibility"""
    return extract_text_from_ppt_file(uploaded_file)

def process_powerpoint_file(uploaded_file, use_llm: bool = True) -> Optional[Dict[str, Any]]:
    """
    Main function to process PowerPoint and generate case studies.
    """
    logger.info("Starting PowerPoint file processing...")
    
    slides_data = extract_text_from_ppt_file(uploaded_file)
    if not slides_data:
        logger.error("Failed to extract slides data")
        return None
    
    logger.info(f"Extracted {len(slides_data)} slides")
    
    projects = identify_projects(slides_data)
    
    case_studies = {}
    for project_name, project_slides in projects.items():
        logger.info(f"Generating case study for: {project_name}")
        case_study = generate_case_study_for_project(project_name, project_slides, use_llm=use_llm)
        case_studies[project_name] = case_study
    
    logger.info(f"Generated {len(case_studies)} case studies")
    
    return {
        'success': True,
        'total_slides': len(slides_data),
        'total_projects': len(case_studies),
        'case_studies': case_studies,
        'slides_data': slides_data[:10]  # Return first 10 slides for reference
    }

def process_local_ppt(ppt_path: str, output_ppt_path: str = "output.pptx", 
                      use_llm: bool = True, copy_text: bool = True) -> Dict[str, Any]:
    """
    Process a local PPT file: place images in output PPT and generate case studies.
    
    Args:
        ppt_path: Path to input PowerPoint file
        output_ppt_path: Path to output PowerPoint file
        use_llm: Whether to use LLM for case study generation
        copy_text: Whether to copy text and other shapes along with images
    
    Returns:
        Dict with processing results
    """
    try:
        # Step 1: Process images (and optionally text) to new PPT
        logger.info(f"Step 1: Extracting images from {ppt_path}")
        image_result = copy_images_force_place(ppt_path, output_ppt_path, copy_text=copy_text)
        
        if not image_result.get('success', False):
            return {
                'success': False,
                'error': 'Failed to extract images',
                'image_result': image_result
            }
        
        # Step 2: Process for case studies
        logger.info(f"Step 2: Generating case studies from {ppt_path}")
        
        class LocalFile:
            def __init__(self, path: str):
                self.name = path
                self._bytes = None
            
            def read(self) -> bytes:
                if self._bytes is None:
                    with open(self.name, 'rb') as f:
                        self._bytes = f.read()
                return self._bytes
        
        local_file = LocalFile(ppt_path)
        case_study_result = process_powerpoint_file(local_file, use_llm)
        
        # Combine results
        combined_result = {
            'success': True,
            'image_processing': image_result,
            'case_study_processing': case_study_result,
            'output_file': output_ppt_path,
            'message': f"✅ Successfully processed {ppt_path}. Images saved to {output_ppt_path}"
        }
        
        if case_study_result and case_study_result.get('success', False):
            combined_result['total_case_studies'] = case_study_result.get('total_projects', 0)
            combined_result['case_studies'] = case_study_result.get('case_studies', {})
            combined_result['message'] += f" and generated {combined_result['total_case_studies']} case studies"
        
        return combined_result
        
    except Exception as e:
        logger.error(f"Error processing local PPT: {e}")
        return {
            'success': False,
            'error': str(e),
            'output_file': output_ppt_path

        }

def extract_images_only(input_ppt: str, output_ppt: str) -> Dict[str, Any]:
    """
    Extract ONLY images from PPT (no text, no case studies)
    """
    return copy_images_force_place(input_ppt, output_ppt, copy_text=False)

def analyze_ppt(input_ppt: str) -> Dict[str, Any]:
    """
    Analyze PPT structure without processing images or generating case studies
    """
    try:
        class LocalFile:
            def __init__(self, path: str):
                self.name = path
                self._bytes = None
            
            def read(self) -> bytes:
                if self._bytes is None:
                    with open(self.name, 'rb') as f:
                        self._bytes = f.read()
                return self._bytes
        
        local_file = LocalFile(input_ppt)
        slides_data = extract_text_from_ppt_file(local_file)
        
        if not slides_data:
            return {'success': False, 'error': 'Failed to extract slides data'}
        
        # Count slides and basic statistics
        total_slides = len(slides_data)
        total_text_chars = sum(len(slide.get('content', '')) for slide in slides_data)
        
        # Count projects
        projects = identify_projects(slides_data)
        
        # Get image count from actual PPT file (simpler approach)
        src = Presentation(input_ppt)
        total_images = 0
        for slide in src.slides:
            for shape in slide.shapes:
                if shape.shape_type == 13:  # Picture shape
                    total_images += 1
        
        return {
            'success': True,
            'input_file': input_ppt,
            'total_slides': total_slides,
            'total_images': total_images,
            'total_projects': len(projects),
            'project_names': list(projects.keys()),
            'total_text_chars': total_text_chars,
            'avg_text_per_slide': total_text_chars / total_slides if total_slides > 0 else 0,
            'slide_dimensions': {
                'width': src.slide_width,
                'height': src.slide_height,
                'width_inches': src.slide_width / EMU_PER_INCH,
                'height_inches': src.slide_height / EMU_PER_INCH
            }
        }
        
    except Exception as e:
        logger.error(f"Error analyzing PPT: {e}")
        return {'success': False, 'error': str(e)}

# ============================================================================
# IMAGE AND TITLE EXTRACTION FUNCTIONS
# ============================================================================

def calculate_distance(shape1, shape2):
    """
    Calculate distance between two shapes.
    """
    center_x1 = shape1.left + shape1.width / 2
    center_y1 = shape1.top + shape1.height / 2
    center_x2 = shape2.left + shape2.width / 2
    center_y2 = shape2.top + shape2.height / 2
    
    distance = ((center_x1 - center_x2) ** 2 + (center_y1 - center_y2) ** 2) ** 0.5
    return distance

def is_image_title(text: str) -> bool:
    """
    Check if text could be a title for an image.
    """
    if not text:
        return False
    
    text = text.strip()
    
    # Remove any leading/trailing whitespace
    text = text.strip()
    
    # Exclude text that's clearly not a title
    not_title_patterns = [
        r'^[\s•\-\*►▪○●◆■\u2022\u2023\u2043]+',  # Starts with bullet
        r'^\d+[\.\)]\s*',  # Starts with number (list item)
        r'^[a-z][\.\)]\s*',  # Starts with lowercase letter (list item)
    ]
    
    for pattern in not_title_patterns:
        if re.match(pattern, text, re.IGNORECASE):
            return False
    
    # Titles are usually not too long
    word_count = len(text.split())
    if word_count > 12 or len(text) > 120:
        return False
    
    # Titles don't usually end with certain punctuation
    if text.endswith(('.', ',', ';')):
        return False
    
    # Check for common title indicators
    title_indicators = [
        'figure', 'fig.', 'image', 'diagram', 'chart', 'graph',
        'architecture', 'overview', 'flow', 'process', 'timeline',
        'results', 'performance', 'comparison', 'analysis',
        'block diagram', 'schematic', 'layout', 'design',
        'implementation', 'verification', 'testing', 'validation'
    ]
    
    text_lower = text.lower()
    
    # Check if text starts with or contains a title indicator
    for indicator in title_indicators:
        if text_lower.startswith(indicator) or f"{indicator}:" in text_lower:
            return True
    
    # Check for colon (often used in titles)
    if ':' in text and text.count(':') == 1:
        # Make sure it's not a URL or time
        if not re.search(r'https?://', text) and not re.search(r'\d{1,2}:\d{2}', text):
            return True
    
    # Check if text looks like a heading
    if len(text) >= 4 and len(text) <= 80:
        # Check if it starts with uppercase
        if text[0].isupper():
            # Count uppercase words (excluding short words like "and", "the", etc.)
            words = text.split()
            short_words = {'a', 'an', 'the', 'and', 'or', 'but', 'in', 'on', 'at', 'to', 'for', 'of', 'by'}
            uppercase_count = sum(1 for word in words if word and word[0].isupper() and word.lower() not in short_words)
            
            if uppercase_count >= max(1, len(words) * 0.3):
                return True
    
    return False

def find_image_title(image_shape, shapes, slide_title):
    """
    Find the title associated with an image shape.
    """
    # First, check if the slide title itself might be the image title
    if slide_title and is_image_title(slide_title):
        # Check if image is in the main content area (not too close to top)
        if image_shape.top > Inches(1.0):
            return slide_title
    
    # Check other text shapes that could be titles
    best_title = None
    best_distance = float('inf')
    
    for shape in shapes:
        if (shape.shape_type != 13 and  # Not an image
            hasattr(shape, 'text') and
            shape.text.strip()):
            
            text_content = shape.text.strip()
            
            # Check if this text could be a title
            if is_image_title(text_content):
                distance = calculate_distance(image_shape, shape)
                
                # Prefer titles that are above or to the left of the image
                is_above = shape.top + shape.height < image_shape.top
                is_left = shape.left + shape.width < image_shape.left
                
                # Adjust distance based on position
                position_bonus = 0
                if is_above:
                    position_bonus -= Inches(0.5)  # Prefer titles above
                if is_left:
                    position_bonus -= Inches(0.3)  # Prefer titles to the left
                
                adjusted_distance = distance + position_bonus
                
                if adjusted_distance < best_distance and adjusted_distance < Inches(3):
                    best_distance = adjusted_distance
                    best_title = text_content
    
    return best_title

def clean_title_for_filename(title: str) -> str:
    """
    Clean title text to make it safe for filenames.
    """
    if not title:
        return ""
    
    # Remove special characters
    cleaned = re.sub(r'[^\w\s-]', '', title)
    # Replace spaces with underscores
    cleaned = re.sub(r'\s+', '_', cleaned)
    # Remove multiple underscores
    cleaned = re.sub(r'_+', '_', cleaned)
    # Remove leading/trailing underscores
    cleaned = cleaned.strip('_')
    # Limit length
    if len(cleaned) > 50:
        cleaned = cleaned[:50]
    
    return cleaned

def determine_image_format(image_blob: bytes) -> str:
    """
    Determine image format from magic bytes.
    """
    if len(image_blob) >= 8:
        if image_blob[:3] == b'\xff\xd8\xff':
            return '.jpg'
        elif image_blob[:8] == b'\x89PNG\r\n\x1a\n':
            return '.png'
        elif image_blob[:6] in (b'GIF87a', b'GIF89a'):
            return '.gif'
        elif image_blob[:4] == b'RIFF' and image_blob[8:12] == b'WEBP':
            return '.webp'
        elif image_blob[:2] == b'BM':
            return '.bmp'
        elif image_blob[:4] in (b'II*\x00', b'MM\x00*'):
            return '.tiff'
        elif image_blob[:4] == b'\x00\x00\x01\x00':
            return '.ico'
    
    return '.png'  # Default to PNG

def extract_images_with_titles_to_doc(input_ppt: str, output_doc: str) -> Dict[str, Any]:
    """
    Extract images with their titles and save to a Word document.
    
    Args:
        input_ppt: Path to input PowerPoint file
        output_doc: Path to output Word document (.docx)
    
    Returns:
        Dict with processing results and image metadata
    """
    try:
        # Create a new Word document
        doc = Document()
        
        # Add a title to the document
        title = doc.add_heading('PowerPoint Image Extractor', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add subtitle with filename
        subtitle = doc.add_paragraph(f'Extracted from: {os.path.basename(input_ppt)}')
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        doc.add_paragraph()  # Add empty paragraph
        
        prs = Presentation(input_ppt)
        total_images = 0
        extracted_images = 0
        failed_images = 0
        image_counter = 0
        image_metadata = {}  # Store image metadata for retrieval
        
        for slide_idx, slide in enumerate(prs.slides):
            # Check if this slide has any images
            has_images = any(shape.shape_type == 13 for shape in slide.shapes)
            if not has_images:
                continue
            
            # Add slide header
            slide_header = doc.add_heading(f'Slide {slide_idx + 1}', 1)
            
            # Get slide title if it exists
            slide_title = ""
            if slide.shapes.title and slide.shapes.title.text:
                slide_title = slide.shapes.title.text.strip()
                if slide_title:
                    doc.add_paragraph(f'Slide Title: {slide_title}')
            
            doc.add_paragraph()  # Add empty paragraph
            
            shapes = slide.shapes
            slide_image_counter = 0
            
            for shape in shapes:
                if shape.shape_type == 13:  # Picture shape
                    total_images += 1
                    image_counter += 1
                    
                    # Find associated title for this image
                    image_title = find_image_title(shape, shapes, slide_title)
                    
                    if not image_title:
                        logger.debug(f"Skipping image on slide {slide_idx+1} - no title found")
                        failed_images += 1
                        continue
                    
                    try:
                        # Extract image blob
                        image_blob = extract_image_blob(shape)
                        
                        if image_blob and isinstance(image_blob, bytes) and len(image_blob) > 100:
                            # Save image to temporary file
                            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as temp_img:
                                temp_img.write(image_blob)
                                temp_img_path = temp_img.name
                            
                            # Add title to document
                            title_para = doc.add_paragraph()
                            title_run = title_para.add_run(f"{image_counter}. {image_title}")
                            title_run.bold = True
                            title_run.font.size = Pt(12)
                            
                            # Add image to document
                            try:
                                # Try to add image with reasonable size
                                doc.add_picture(temp_img_path, width=DocxInches(5))
                                
                                # Center the image
                                last_paragraph = doc.paragraphs[-1]
                                last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                                
                                # Add image caption
                                caption = doc.add_paragraph(f"Slide {slide_idx + 1}, Image {slide_image_counter + 1}")
                                caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                                caption.style.font.size = Pt(10)
                                
                            except Exception as img_error:
                                logger.warning(f"Could not add image to document: {img_error}")
                                doc.add_paragraph(f"[Image could not be displayed: {image_title}]")
                            
                            # Store metadata for retrieval
                            image_key = f"slide_{slide_idx+1}_img_{slide_image_counter+1}"
                            image_metadata[image_key] = {
                                'title': image_title,
                                'slide_number': slide_idx + 1,
                                'image_number': slide_image_counter + 1,
                                'temp_path': temp_img_path,
                                'blob_size': len(image_blob),
                                'full_title': f"{image_counter}. {image_title}"
                            }
                            
                            doc.add_paragraph()  # Add empty paragraph between images
                            slide_image_counter += 1
                            extracted_images += 1
                            
                            logger.info(f"Extracted image: {image_title[:50]}...")
                            
                        else:
                            failed_images += 1
                            logger.warning(f"No valid blob data for titled image on slide {slide_idx+1}")
                            
                    except Exception as e:
                        failed_images += 1
                        logger.error(f"Failed to extract image from slide {slide_idx+1}: {e}")
            
            # Add page break between slides (except after last slide)
            if slide_idx < len(prs.slides) - 1 and slide_image_counter > 0:
                doc.add_page_break()
        
        # Save the document
        doc.save(output_doc)
        
        # Clean up temporary files after document is saved
        for metadata in image_metadata.values():
            if 'temp_path' in metadata and os.path.exists(metadata['temp_path']):
                try:
                    os.unlink(metadata['temp_path'])
                except:
                    pass
        
        return {
            'success': True,
            'input_file': input_ppt,
            'output_doc': output_doc,
            'total_images_found': total_images,
            'images_with_titles_extracted': extracted_images,
            'images_failed': failed_images,
            'extraction_rate': f"{extracted_images/max(total_images, 1)*100:.1f}%",
            'image_metadata': image_metadata,
            'message': f"Extracted {extracted_images} images with titles to {output_doc}"
        }
        
    except Exception as e:
        logger.error(f"Error extracting images to document: {e}")
        return {
            'success': False,
            'error': str(e),
            'input_file': input_ppt
        }

def get_image_by_title(input_ppt: str, search_title: str, output_path: str = None) -> Dict[str, Any]:
    """
    Extract a specific image based on its title.
    
    Args:
        input_ppt: Path to input PowerPoint file
        search_title: Title or partial title to search for
        output_path: Path to save the extracted image (optional)
    
    Returns:
        Dict with image data and metadata
    """
    try:
        prs = Presentation(input_ppt)
        found_images = []
        
        search_lower = search_title.lower()
        
        for slide_idx, slide in enumerate(prs.slides):
            slide_title = ""
            if slide.shapes.title and slide.shapes.title.text:
                slide_title = slide.shapes.title.text.strip()
            
            shapes = slide.shapes
            
            for shape in shapes:
                if shape.shape_type == 13:  # Picture shape
                    # Find title for this image
                    image_title = find_image_title(shape, shapes, slide_title)
                    
                    if image_title and search_lower in image_title.lower():
                        try:
                            # Extract image blob
                            image_blob = extract_image_blob(shape)
                            
                            if image_blob and isinstance(image_blob, bytes) and len(image_blob) > 100:
                                # Save to file if output_path is provided
                                if output_path:
                                    # Determine file extension
                                    ext = determine_image_format(image_blob)
                                    if not output_path.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp')):
                                        output_path = output_path + ext
                                    
                                    with open(output_path, 'wb') as f:
                                        f.write(image_blob)
                                
                                found_images.append({
                                    'slide_number': slide_idx + 1,
                                    'title': image_title,
                                    'blob': image_blob if not output_path else None,  # Don't include blob if saved to file
                                    'blob_size': len(image_blob),
                                    'output_path': output_path if output_path else None,
                                    'position': {
                                        'left': shape.left,
                                        'top': shape.top,
                                        'width': shape.width,
                                        'height': shape.height
                                    }
                                })
                                
                                logger.info(f"Found image: '{image_title}' on slide {slide_idx + 1}")
                                
                        except Exception as e:
                            logger.error(f"Failed to extract image: {e}")
        
        if found_images:
            result = {
                'success': True,
                'search_title': search_title,
                'found_count': len(found_images),
                'images': found_images
            }
            
            if len(found_images) == 1 and output_path:
                result['message'] = f"Image saved to {output_path}"
            elif len(found_images) > 1:
                result['message'] = f"Found {len(found_images)} images. Multiple images found with similar title."
            else:
                result['message'] = f"Found {len(found_images)} image(s)"
            
            return result
        else:
            return {
                'success': False,
                'search_title': search_title,
                'found_count': 0,
                'message': f"No images found with title containing '{search_title}'"
            }
            
    except Exception as e:
        logger.error(f"Error searching for image by title: {e}")
        return {
            'success': False,
            'error': str(e),
            'search_title': search_title
        }

def extract_all_images_with_titles(input_ppt: str, output_dir: str = None) -> Dict[str, Any]:
    """
    Extract all images with titles and save them as individual files.
    
    Args:
        input_ppt: Path to input PowerPoint file
        output_dir: Directory to save images (default: same directory as PPT)
    
    Returns:
        Dict with processing results and list of extracted images
    """
    try:
        if output_dir is None:
            output_dir = os.path.dirname(input_ppt)
        
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        prs = Presentation(input_ppt)
        total_images = 0
        extracted_images = 0
        failed_images = 0
        extracted_list = []
        
        base_name = os.path.splitext(os.path.basename(input_ppt))[0]
        
        for slide_idx, slide in enumerate(prs.slides):
            slide_title = ""
            if slide.shapes.title and slide.shapes.title.text:
                slide_title = slide.shapes.title.text.strip()
            
            shapes = slide.shapes
            slide_image_counter = 0
            
            for shape in shapes:
                if shape.shape_type == 13:  # Picture shape
                    total_images += 1
                    
                    # Find title for this image
                    image_title = find_image_title(shape, shapes, slide_title)
                    
                    if not image_title:
                        failed_images += 1
                        continue
                    
                    try:
                        # Extract image blob
                        image_blob = extract_image_blob(shape)
                        
                        if image_blob and isinstance(image_blob, bytes) and len(image_blob) > 100:
                            # Clean title for filename
                            clean_title = clean_title_for_filename(image_title)
                            
                            # Generate filename
                            if clean_title:
                                filename = f"{base_name}_slide{slide_idx+1}_{clean_title}"
                            else:
                                filename = f"{base_name}_slide{slide_idx+1}_img{slide_image_counter+1}"
                            
                            # Ensure filename is not too long
                            if len(filename) > 100:
                                filename = filename[:100]
                            
                            # Determine image format and add extension
                            ext = determine_image_format(image_blob)
                            filename += ext
                            
                            # Ensure unique filename
                            counter = 1
                            original_filename = filename
                            while os.path.exists(os.path.join(output_dir, filename)):
                                name_without_ext = os.path.splitext(original_filename)[0]
                                ext = os.path.splitext(original_filename)[1]
                                filename = f"{name_without_ext}_{counter}{ext}"
                                counter += 1
                            
                            filepath = os.path.join(output_dir, filename)
                            
                            # Save image
                            with open(filepath, 'wb') as f:
                                f.write(image_blob)
                            
                            extracted_images += 1
                            slide_image_counter += 1
                            
                            extracted_list.append({
                                'filename': filename,
                                'filepath': filepath,
                                'title': image_title,
                                'slide_number': slide_idx + 1,
                                'image_number': slide_image_counter,
                                'size_bytes': len(image_blob),
                                'size_kb': len(image_blob) / 1024
                            })
                            
                            logger.info(f"Saved image: {filename}")
                            
                        else:
                            failed_images += 1
                            logger.warning(f"No valid blob data for titled image on slide {slide_idx+1}")
                            
                    except Exception as e:
                        failed_images += 1
                        logger.error(f"Failed to extract image from slide {slide_idx+1}: {e}")
        
        # Generate a summary text file
        summary_path = os.path.join(output_dir, f"{base_name}_image_summary.txt")
        with open(summary_path, 'w', encoding='utf-8') as f:
            f.write(f"Image Extraction Summary\n")
            f.write(f"=======================\n")
            f.write(f"Source PPT: {input_ppt}\n")
            f.write(f"Extraction Date: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"\n")
            f.write(f"Statistics:\n")
            f.write(f"  Total images found: {total_images}\n")
            f.write(f"  Images with titles extracted: {extracted_images}\n")
            f.write(f"  Images failed: {failed_images}\n")
            f.write(f"  Extraction rate: {extracted_images/max(total_images, 1)*100:.1f}%\n")
            f.write(f"\n")
            f.write(f"Extracted Images:\n")
            f.write(f"================\n")
            for i, img in enumerate(extracted_list, 1):
                f.write(f"\n{i}. {img['filename']}\n")
                f.write(f"   Title: {img['title']}\n")
                f.write(f"   Slide: {img['slide_number']}\n")
                f.write(f"   Size: {img['size_kb']:.1f} KB\n")
        
        return {
            'success': True,
            'input_file': input_ppt,
            'output_dir': output_dir,
            'total_images_found': total_images,
            'extracted_images': extracted_images,
            'failed_images': failed_images,
            'extraction_rate': f"{extracted_images/max(total_images, 1)*100:.1f}%",
            'extracted_list': extracted_list,
            'summary_file': summary_path,
            'message': f"Extracted {extracted_images} images with titles to {output_dir}"
        }
        
    except Exception as e:
        logger.error(f"Error extracting all images: {e}")
        return {
            'success': False,
            'error': str(e),
            'input_file': input_ppt
        }
