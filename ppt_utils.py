import os
import concurrent.futures
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.enum.text import MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import io

# Ensure the correct path to template.pptx
TEMPLATE_PATH = os.path.abspath("assets/template.pptx")

# Check if the template file exists
if not os.path.exists(TEMPLATE_PATH):
    raise FileNotFoundError(f"Template file not found at {TEMPLATE_PATH}")

def get_all_shapes_recursive(shape_container):
    """Recursively get all shapes including those inside groups"""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    shapes = []
    for shape in shape_container.shapes:
        shapes.append(shape)
        # Check if it's a group shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            if hasattr(shape, 'shapes'):
                shapes.extend(get_all_shapes_recursive(shape))
    return shapes

def extract_images_from_ppt(uploaded_file):
    """Extract all images from PPT grouped by slide number, including grouped images and captions"""
    prs = Presentation(uploaded_file)
    images_by_slide = {}
    
    for slide_idx, slide in enumerate(prs.slides):
        slide_num = slide_idx + 1
        images_by_slide[slide_num] = []
        
        # Get all shapes including those in groups
        all_shapes = get_all_shapes_recursive(slide)
        
        for idx, shape in enumerate(all_shapes):
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                try:
                    blob = shape.image.blob
                    if blob and len(blob) > 100:  # Validate blob size
                        # Try to find caption - look for nearby text boxes or shape name
                        caption = ""
                        
                        # Method 1: Check if shape has a name that could be a caption
                        if hasattr(shape, 'name') and shape.name and not shape.name.startswith('Picture'):
                            caption = shape.name
                        
                        # Method 2: Look for text boxes near this image
                        if not caption:
                            try:
                                shape_top = shape.top if hasattr(shape, 'top') else 0
                                shape_left = shape.left if hasattr(shape, 'left') else 0
                                shape_bottom = shape_top + (shape.height if hasattr(shape, 'height') else 0)
                                
                                for other_shape in all_shapes:
                                    if other_shape != shape and hasattr(other_shape, 'text_frame'):
                                        if other_shape.text_frame and hasattr(other_shape.text_frame, 'text'):
                                            text = other_shape.text_frame.text.strip()
                                            if text:
                                                # Check if text box is below the image (potential caption)
                                                other_top = other_shape.top if hasattr(other_shape, 'top') else 0
                                                if abs(other_top - shape_bottom) < 200000:  # Within ~0.2 inches
                                                    caption = text
                                                    break
                            except:
                                pass
                        
                        
                        if not caption:
                            caption = ""
                        
                        images_by_slide[slide_num].append({'blob': blob, 'caption': caption})
                except Exception as e:
                    continue
    
    return images_by_slide

# Helper functions
def clear_all_placeholders(slide):
    """Clear all placeholder content from slide including 'Click to add text' placeholders"""
    try:
        # Clear all placeholders by index
        for i in range(20):  # Check up to 20 placeholders (covers most templates)
            try:
                placeholder = slide.placeholders[i]
                if hasattr(placeholder, 'text_frame') and placeholder.text_frame:
                    # Clear the text frame completely
                    placeholder.text_frame.clear()
                    # Also try to clear text directly
                    if hasattr(placeholder, 'text'):
                        placeholder.text = ""
            except (KeyError, IndexError):
                continue
    except Exception:
        pass
    
    # Alternative method: Clear all shapes that contain placeholder text
    try:
        shapes_to_clear = []
        for shape in slide.shapes:
            try:
                if hasattr(shape, 'text_frame') and shape.text_frame and hasattr(shape.text_frame, 'text'):
                    text_lower = shape.text_frame.text.lower()
                    # Check for common placeholder phrases
                    placeholder_phrases = [
                        'click to add', 'add title', 'add subtitle', 'add content',
                        'click here', 'type here', 'enter text', 'add text'
                    ]
                    if any(phrase in text_lower for phrase in placeholder_phrases):
                        shapes_to_clear.append(shape)
            except:
                continue
        
        # Clear identified placeholder shapes
        for shape in shapes_to_clear:
            try:
                if hasattr(shape, 'text_frame'):
                    shape.text_frame.clear()
                if hasattr(shape, 'text'):
                    shape.text = ""
            except:
                continue
                
    except Exception:
        pass

def adjust_font_size(text_frame, max_height):
    min_font_size = 10  
    max_font_size = 18
    step = 1

    def calculate_height(font_size):
        line_height = font_size.pt * 1.2
        total_text = "\n".join([p.text for p in text_frame.paragraphs])
        num_lines = len(total_text.split('\n'))
        return num_lines * line_height

    def set_font_size(font_size):
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = font_size

    low, high = min_font_size, max_font_size
    while low <= high:
        mid = (low + high) // 2
        set_font_size(Pt(mid))
        if calculate_height(Pt(mid)) <= max_height:
            low = mid + step
        else:
            high = mid - step
    set_font_size(Pt(high))

def clean_scope_content(scope_items, tech_items=None, challenge_items=None):
    """Remove technology and key challenges content from scope items - less aggressive version"""
    if not scope_items:
        return []
    
    # Convert to list if it's a string
    if isinstance(scope_items, str):
        scope_items = [scope_items]
    
    # If scope is empty after basic conversion, return empty
    if not scope_items:
        return []
    
    # Create sets of technology and challenge keywords for filtering
    tech_keywords = set()
    challenge_keywords = set()
    
    if tech_items:
        tech_list = tech_items if isinstance(tech_items, list) else [tech_items]
        for item in tech_list:
            if isinstance(item, str):
                # Add individual words and the full item
                tech_keywords.update(item.lower().split())
                tech_keywords.add(item.lower())
    
    if challenge_items:
        challenge_list = challenge_items if isinstance(challenge_items, list) else [challenge_items]
        for item in challenge_list:
            if isinstance(item, str):
                # Add individual words and the full item
                challenge_keywords.update(item.lower().split())
                challenge_keywords.add(item.lower())
    
    # Filter scope items - LESS AGGRESSIVE FILTERING
    cleaned_scope = []
    for item in scope_items:
        if isinstance(item, str) and item.strip():
            item_lower = item.lower().strip()
            
            is_tech_item = any(tech_item.lower() == item_lower for tech_item in (tech_items or []) if isinstance(tech_item, str))
            is_challenge_item = any(challenge_item.lower() == item_lower for challenge_item in (challenge_items or []) if isinstance(challenge_item, str))
            
            # Also check for partial matches but be less strict
            tech_word_overlap = any(tech_word in item_lower for tech_word in tech_keywords if len(tech_word) > 3)
            challenge_word_overlap = any(challenge_word in item_lower for challenge_word in challenge_keywords if len(challenge_word) > 3)
            
            # Only exclude if it's clearly a tech or challenge item, or has significant overlap
            if (not is_tech_item and not is_challenge_item and 
                tech_word_overlap < 2 and challenge_word_overlap < 2):
                cleaned_scope.append(item)
    
    if not cleaned_scope and scope_items:
        return scope_items[:3]  # Return first 3 items as fallback
    
    return cleaned_scope[:3]  # Return max 3 items

def format_content_as_bullets(content, max_items=5):
    """Convert content to bullet points with limited items"""
    if not content:
        return []
    
    if isinstance(content, list):
        # Take first max_items from list
        items = content[:max_items]
        # Ensure each item is a string and clean it
        bullet_items = [str(item).strip() for item in items if str(item).strip()]
    else:
        # Split string content by common delimiters
        content_str = str(content).strip()
        # Split by newlines, periods, or commas
        items = []
        for delimiter in ['\n', '. ', ', ']:
            if delimiter in content_str:
                items = [item.strip() for item in content_str.split(delimiter) if item.strip()]
                if len(items) > 1:
                    break
        
        if not items:
            # If no delimiters found, try to split by length
            if len(content_str) > 100:
                # Split long text into chunks
                words = content_str.split()
                chunks = []
                current_chunk = []
                current_length = 0
                
                for word in words:
                    if current_length + len(word) + 1 <= 80:  # ~80 chars per bullet
                        current_chunk.append(word)
                        current_length += len(word) + 1
                    else:
                        if current_chunk:
                            chunks.append(' '.join(current_chunk))
                        current_chunk = [word]
                        current_length = len(word)
                
                if current_chunk:
                    chunks.append(' '.join(current_chunk))
                items = chunks
            else:
                items = [content_str]
        
        bullet_items = items[:max_items]
    
    return bullet_items

def add_case_study_slides(prs, slide_layout, case_study):
    """Add two case study slides with proper two-column layout and images at bottom"""
    
    # Clean the scope content by removing tech and challenges
    original_scope = case_study.get('scope_of_work', [])
    tech_items = case_study.get('technology', [])
    challenge_items = case_study.get('key_challenges', []) or case_study.get('key_challenges_addressed', [])
    
    cleaned_scope = clean_scope_content(original_scope, tech_items, challenge_items)
    
    # Get images for this case study
    images = case_study.get('images', [])
    
    # Common title text for both slides
    project_name = case_study.get('about_program', 'Unknown Project')
    customer_name = case_study.get('customer_name', 'Unknown Customer')
    domain = case_study.get('domain', 'Unknown Domain')
    
    title_text = f"Case study: {project_name}"
    subtitle_text = f"Customer: {customer_name} | Domain: {domain}"

    def add_image_to_bottom(slide, images_to_add):
        """Add single image centered at the bottom of slide with caption"""
        if not images_to_add:
            return
        
        # Take only the first image
        img_data = images_to_add[0]
        
        # Handle both dict format (with caption) and plain blob format
        if isinstance(img_data, dict):
            img_blob = img_data.get('blob')
            caption_text = img_data.get('caption', 'Figure: Project Image')
        else:
            img_blob = img_data
            caption_text = 'Figure: Project Image'
        
        # Validate image blob
        if not img_blob or len(img_blob) < 100:
            return
        
        try:
            # Slide dimensions
            slide_width = Inches(13.333)
            slide_height = Inches(7.5)
            
            # Image dimensions
            image_height = Inches(2.2)  # Made higher
            image_width = Inches(6.0)
            
            # Calculate position for bottom placement (higher on slide)
            bottom_margin = Inches(0.8)  # Moved higher
            image_top = slide_height - image_height - bottom_margin
            
            # Center horizontally
            image_left = (slide_width - image_width) / 2
            
            # Add image
            image_stream = io.BytesIO(img_blob)
            pic = slide.shapes.add_picture(
                image_stream,
                left=int(image_left),
                top=int(image_top),
                width=int(image_width),
                height=int(image_height)
            )
            
            # Add caption below the image
            caption_top = image_top + image_height + Inches(0.1)
            caption_box = slide.shapes.add_textbox(
                int(image_left),
                int(caption_top),
                int(image_width),
                Inches(0.3)
            )
            tf_caption = caption_box.text_frame
            tf_caption.clear()
            p = tf_caption.paragraphs[0]
            run = p.add_run()
            run.text = caption_text
            p.alignment = PP_ALIGN.CENTER
            run.font.name = 'Lato'
            run.font.size = Pt(8)
            run.font.bold = True
            run.font.color.rgb = RGBColor(64, 64, 64)
            
        except Exception as e:
            import traceback
            print(f"Error adding image to bottom: {e}")
            print(f"Traceback: {traceback.format_exc()}")

    def create_title_section(slide, title, subtitle):
        """Create title section with proper spacing and multi-line support"""
        max_title_chars = 120  
        
        if len(title) > max_title_chars:
            words = title.split()
            lines = []
            current_line = []
            current_length = 0
            
            for word in words:
                if current_length + len(word) + 1 <= max_title_chars:
                    current_line.append(word)
                    current_length += len(word) + 1
                else:
                    if current_line:
                        lines.append(' '.join(current_line))
                    current_line = [word]
                    current_length = len(word)
            
            if current_line:
                lines.append(' '.join(current_line))
            
            title_text = '\n'.join(lines)
            title_height = Inches(0.8) if len(lines) > 1 else Inches(0.6)
        else:
            title_text = title
            title_height = Inches(0.6)

        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), title_height)
        tf_title = title_box.text_frame
        tf_title.clear()
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = title_text
        p_title.alignment = PP_ALIGN.LEFT
        run_title = p_title.runs[0]
        run_title.font.name = 'Roboto'
        run_title.font.size = Pt(20)  
        run_title.font.bold = True
        run_title.font.color.rgb = RGBColor(41, 171, 226)

        subtitle_y = Inches(0.3) + title_height + Inches(0.1)
        subtitle_box = slide.shapes.add_textbox(Inches(0.5), subtitle_y, Inches(12), Inches(0.4))
        tf_subtitle = subtitle_box.text_frame
        tf_subtitle.clear()
        p_subtitle = tf_subtitle.paragraphs[0]
        p_subtitle.text = subtitle
        p_subtitle.alignment = PP_ALIGN.LEFT
        run_subtitle = p_subtitle.runs[0]
        run_subtitle.font.name = 'Roboto'
        run_subtitle.font.size = Pt(14) 
        run_subtitle.font.bold = True
        run_subtitle.font.color.rgb = RGBColor(41, 171, 226)
        
        return subtitle_y + Inches(0.5)  # Return the Y position where content should start

    def truncate_content(content, max_chars=400):
        """Truncate content to fit within slide constraints"""
        if isinstance(content, list):
            content_str = "\n".join([str(item).strip() for item in content if str(item).strip()])
        else:
            content_str = str(content).strip()
        
        if len(content_str) <= max_chars:
            return content_str
        
        # Truncate at word boundary
        truncated = content_str[:max_chars]
        last_space = truncated.rfind(' ')
        if last_space > max_chars * 0.8:  # Only truncate at word boundary if it's not too far back
            truncated = truncated[:last_space]
        
        return truncated + "..."

    def add_column_section(slide, section_title, body_content, x_offset, y_offset, width, height, use_bullets=True):
        """Add a section with title and content in a column with optional bullet points"""
        box = slide.shapes.add_textbox(x_offset, y_offset, width, height)
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = Inches(0.1)
        tf.margin_right = Inches(0.1)
        tf.margin_top = Inches(0.1)
        tf.margin_bottom = Inches(0.1)

        # Section heading - INCREASED SIZE
        p_heading = tf.paragraphs[0]
        p_heading.text = section_title
        p_heading.alignment = PP_ALIGN.LEFT
        run_heading = p_heading.runs[0]
        run_heading.font.name = 'Roboto'
        run_heading.font.size = Pt(18)  
        run_heading.font.bold = True
        run_heading.font.color.rgb = RGBColor(41, 171, 226)

        if body_content and str(body_content).strip():
            # Add spacing after heading
            tf.add_paragraph()
            
            if use_bullets:
                # Convert content to bullet points
                bullet_items = format_content_as_bullets(body_content, max_items=5)
                
                if bullet_items:
                    # Add content as bullet points
                    for i, item_text in enumerate(bullet_items):
                        if item_text.strip():
                            p_content = tf.add_paragraph()
                            p_content.text = f"• {item_text.strip()}"
                            p_content.alignment = PP_ALIGN.LEFT
                            p_content.space_after = Pt(6)  
                            p_content.level = 0
                            
                            run_content = p_content.runs[0]
                            run_content.font.name = 'Lato'
                            run_content.font.size = Pt(12) 
                            run_content.font.color.rgb = RGBColor(0, 0, 0)
            else:
                # Add content as plain text without bullet points
                if isinstance(body_content, list):
                    content_str = "\n".join([str(item).strip() for item in body_content if str(item).strip()])
                else:
                    content_str = str(body_content).strip()
                
                # Truncate if too long
                truncated_content = truncate_content(content_str, max_chars=500)
                
                # Split into paragraphs
                paragraphs = truncated_content.split('\n')
                for para_text in paragraphs[:8]:  # Limit to 8 paragraphs max
                    if para_text.strip():
                        p_content = tf.add_paragraph()
                        p_content.text = para_text.strip()
                        p_content.alignment = PP_ALIGN.LEFT
                        p_content.space_after = Pt(6)
                        
                        run_content = p_content.runs[0]
                        run_content.font.name = 'Lato'
                        run_content.font.size = Pt(12)
                        run_content.font.color.rgb = RGBColor(0, 0, 0)

        try:
            adjust_font_size(tf, height - Inches(0.1))
        except:
            pass

    # === SLIDE 1: About the Program (Left) + Scope (Right) ===
    slide1 = prs.slides.add_slide(slide_layout)
    clear_all_placeholders(slide1)  # Clear all placeholder content
    content_start_y = create_title_section(slide1, title_text, subtitle_text)

    # Content positioning - avoiding overlap with dynamic start position
    left_column_x = Inches(0.5)
    right_column_x = Inches(6.8)   # Moved further right to avoid overlap
    column_width = Inches(5.5)     # Adjusted width
    content_height = Inches(3.2)   # Reduced height to make room for bottom image

    # Left Column: About the Program - NO BULLET POINTS
    about_content = case_study.get('about_program') or case_study.get('about_the_program', '')
    add_column_section(slide1, "About the Program", about_content, 
                      left_column_x, content_start_y, column_width, content_height, use_bullets=False)

    # Right Column: Cleaned Scope - WITH BULLET POINTS
    add_column_section(slide1, "Scope of Work", cleaned_scope,
                      right_column_x, content_start_y, column_width, content_height, use_bullets=True)
    
    # Add one image at the bottom of slide 1
    slide1_images = images[:1] if images else []
    add_image_to_bottom(slide1, slide1_images)

    # === SLIDE 2: Technology (Left) + Key Challenges (Right) ===
    slide2 = prs.slides.add_slide(slide_layout)
    clear_all_placeholders(slide2)  # Clear all placeholder content
    content_start_y2 = create_title_section(slide2, title_text, subtitle_text)

    # Left Column: Technology - WITH BULLET POINTS
    add_column_section(slide2, "Technology", tech_items,
                      left_column_x, content_start_y2, column_width, content_height, use_bullets=True)

    # Right Column: Key Challenges Addressed - WITH BULLET POINTS
    add_column_section(slide2, "Key Challenges Addressed", challenge_items,
                      right_column_x, content_start_y2, column_width, content_height, use_bullets=True)

def add_slide(prs, slide_layout, title, content):
    """Original slide function for backward compatibility with bullet points"""
    slide = prs.slides.add_slide(slide_layout)
    # Set title - KEEPING ORIGINAL SIZE (24pt)
    try:
        title_placeholder = slide.placeholders[10]
        title_placeholder.text = title
        title_text_frame = title_placeholder.text_frame
        for paragraph in title_text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Roboto'
                run.font.size = Pt(24)
    except KeyError:
        pass
    try:
        content_placeholder = slide.placeholders[12]
        content_frame = content_placeholder.text_frame
        content_frame.clear()
        
        # Convert content to bullet points
        bullet_items = format_content_as_bullets(content, max_items=6)
        
        for item in bullet_items:
            p = content_frame.add_paragraph()
            p.text = f"• {item}"
            p.level = 0
            for run in p.runs:
                run.font.name = 'Lato'
                run.font.size = Pt(20)  
        
        content_frame.vertical_anchor = MSO_ANCHOR.TOP
        adjust_font_size(content_frame, Inches(4.5))
    except KeyError:
        pass

def create_case_study_ppt(case_studies, presentation_title="Project Case Studies"):
    """Create a PowerPoint presentation with case studies using the enhanced template format"""
    # Load template PowerPoint
    prs = Presentation(TEMPLATE_PATH)
    
    # Identify the layout for content slide (Slide 2 layout)
    content_slide_layout = prs.slides[1].slide_layout
    
    # Delete all slides except the first one (title slide)
    # Delete from the end to avoid index shifting issues
    slides_to_delete = len(prs.slides) - 1
    for i in range(slides_to_delete):
        rId = prs.slides._sldIdLst[-1].rId
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[-1]
    
    first_slide = prs.slides[0]
    try:
        title_placeholder = first_slide.placeholders[10]
        title_placeholder.text = presentation_title
        title_text_frame = title_placeholder.text_frame
        for paragraph in title_text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Roboto'
                run.font.size = Pt(24)  
    except KeyError:
        pass
    
    # Add case study slides (2 slides per case study) - process in order
    for case_study in case_studies:
        add_case_study_slides(prs, content_slide_layout, case_study)
    
    # Save presentation to bytes for compatibility
    ppt_bytes = io.BytesIO()
    prs.save(ppt_bytes)
    ppt_bytes.seek(0)
    
    return ppt_bytes

def create_pptx_from_template(ppt_content):
    """Original function for backward compatibility with LLM generated content"""
    # Load template PowerPoint
    prs = Presentation(TEMPLATE_PATH)
    
    content_slide_layout = prs.slides[9].slide_layout
    
    slides = ppt_content.split("### Slide:")
    
    def process_slide(slide):
        if slide.strip():
            parts = slide.strip().split("\n", 1)
            title = parts[0].strip()
            content = parts[1].strip() if len(parts) > 1 else ""
            return title, content
        return None
    
    with concurrent.futures.ThreadPoolExecutor() as executor:
        slide_data = list(executor.map(process_slide, slides))
    
    presentation_title = slide_data[0][1].strip() if slide_data and slide_data[0] else "Untitled Presentation"
    
    first_slide = prs.slides[0]
    try:
        title_placeholder = first_slide.placeholders[10]
        title_placeholder.text = presentation_title
        title_text_frame = title_placeholder.text_frame
        for paragraph in title_text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Roboto'
                run.font.size = Pt(24)
    except KeyError:
        pass
    
    # Insert new slides starting from position 1 (after the first slide)
    for data in slide_data[1:]:  # Skip the first slide data as it is the title
        if data:
            title, content = data
            add_slide(prs, content_slide_layout, title, content)
    
    # Save the presentation with the presentation title
    prs.save(f"{presentation_title}.pptx")
    return f"{presentation_title}.pptx"