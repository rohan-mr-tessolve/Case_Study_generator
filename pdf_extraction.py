import re
import os
import fitz  # PyMuPDF
from typing import List, Dict, Set
import logging

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def extract_structured_data_from_slide(content: str) -> Dict:
    """Extract structured data from PDF slide content with better separation"""
    
    result = {
        "program_description": "",
        "scope_of_work": [],
        "technologies": [],
        "key_challenges": [],
    }
    
    # Extract program description
    result["program_description"] = extract_program_description(content)
    
    # Extract technologies FIRST (most specific patterns)
    tech_items = extract_technologies(content)
    result["technologies"] = [{"item": tech, "points": 5} for tech in tech_items]
    
    # Extract challenges (with exclusions)
    challenges = extract_key_challenges(content, excluded_items=tech_items)
    result["key_challenges"] = [{"item": challenge, "points": 5} for challenge in challenges]
    
    # Extract scope of work LAST (excluding challenges and tech mentions)
    scope_items = extract_scope_of_work(content, 
                                       excluded_items=tech_items + challenges)
    result["scope_of_work"] = [{"item": scope, "points": 5} for scope in scope_items]
    
    # Extract team details
    team_details = extract_team_details(content)
    result["team_details"] = team_details
    
    # Calculate total points
    result["total_points"] = (
        len(result["scope_of_work"]) * 5 +
        len(result["technologies"]) * 5 +
        len(result["key_challenges"]) * 5
    )
    
    return result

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
    
    # Fallback: get first meaningful line
    lines = [line.strip() for line in content.split('\n') if line.strip()]
    for line in lines[:3]:
        if len(line) > 20 and not line.startswith(('#', '•', '-', '*')):
            return line
    
    return ""

def normalize_text(text: str) -> str:
    """Normalize text for comparison"""
    return ' '.join(text.lower().split())

def has_significant_overlap(text1: str, text2: str, threshold: float = 0.7) -> bool:
    """Check if two texts have significant word overlap"""
    words1 = set(normalize_text(text1).split())
    words2 = set(normalize_text(text2).split())
    
    if not words1 or not words2:
        return False
    
    intersection = words1.intersection(words2)
    smaller_set = min(len(words1), len(words2))
    
    return len(intersection) / smaller_set >= threshold

def is_already_captured(text: str, existing_items: List[str]) -> bool:
    """Check if text is already captured in existing items"""
    norm_text = normalize_text(text)
    
    for existing in existing_items:
        norm_existing = normalize_text(existing)
        
        # Exact match
        if norm_text == norm_existing:
            return True
        
        # Substring match
        if norm_text in norm_existing or norm_existing in norm_text:
            return True
        
        # Significant overlap
        if has_significant_overlap(text, existing, threshold=0.7):
            return True
    
    return False

def extract_scope_of_work(content: str, excluded_items: List[str] = None) -> List[str]:
    """Extract scope of work items with better filtering"""
    if excluded_items is None:
        excluded_items = []
    
    scope_items = []
    
    # Explicit section match for 'Scope' or similar (more flexible pattern)
    section_pattern = r"(?:Scope\s*of\s*Work|Project\s*Scope|Work\s*Items|Deliverables|Design\s*[Ff]unctions?|Design\s*Activities|Activities|Responsibilities)[^\n]*\n([\s\S]*?)(?=\n(?:Key\s*Challenges?|Technologies?|Tools?|Team|Conclusion|FPGA|$))"
    section_matches = re.findall(section_pattern, content, re.IGNORECASE)
    
    for section in section_matches:
        bullets = extract_all_bullets(section)
        for bullet in bullets:
            bullet_clean = clean_text(bullet)
            if should_include_as_scope(bullet_clean, scope_items, excluded_items):
                scope_items.append(bullet_clean)
    
    # Fallback: find scattered scope items (only if few found)
    if len(scope_items) < 3:
        all_bullets = extract_all_bullets(content)
        for bullet in all_bullets:
            bullet_clean = clean_text(bullet)
            if should_include_as_scope(bullet_clean, scope_items, excluded_items):
                scope_items.append(bullet_clean)

    return scope_items[:15]

def should_include_as_scope(text: str, existing_scope: List[str], 
                           excluded_items: List[str]) -> bool:
    """Determine if text should be included as scope item"""
    
    # Basic checks
    if len(text) < 10 or len(text) > 300:
        return False
    
    if is_section_header(text):
        return False
    
    # Check if already in scope
    if is_already_captured(text, existing_scope):
        return False
    
    # Check if it's a challenge or technology (excluded)
    if is_already_captured(text, excluded_items):
        return False
    
    # Must be a scope item
    if not is_scope_item(text):
        return False
    
    # Should NOT be a challenge
    if is_challenge_item(text):
        return False
    
    # Should NOT be just a technology mention
    if is_pure_technology_mention(text):
        return False
    
    return True

def extract_all_bullets(content: str) -> List[str]:
    """Extract all bullet points including nested ones"""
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

def extract_key_challenges(content: str, excluded_items: List[str] = None) -> List[str]:
    """Extract key challenges with strict filtering"""
    if excluded_items is None:
        excluded_items = []
    
    challenges = []
    
    # Explicit challenge sections
    section_pattern = r"(?:Key\s*Challenges?|Issues?|Problems?|Difficulties|Constraints?)[:\s]*\n([\s\S]*?)(?=\n(?:Scope|Technologies?|Team|Conclusion|$))"
    section_matches = re.findall(section_pattern, content, re.IGNORECASE)
    
    for section in section_matches:
        bullets = extract_all_bullets(section)
        for bullet in bullets:
            bullet_clean = clean_text(bullet)
            if should_include_as_challenge(bullet_clean, challenges, excluded_items):
                challenges.append(bullet_clean)
    
    # Fallback: look for challenge-like bullets
    if len(challenges) < 3:
        all_bullets = extract_all_bullets(content)
        for bullet in all_bullets:
            bullet_clean = clean_text(bullet)
            if should_include_as_challenge(bullet_clean, challenges, excluded_items):
                challenges.append(bullet_clean)
    
    return challenges[:10]

def should_include_as_challenge(text: str, existing_challenges: List[str],
                                excluded_items: List[str]) -> bool:
    """Determine if text should be included as challenge"""
    
    # Basic checks
    if len(text) < 15 or len(text) > 300:
        return False
    
    if is_section_header(text):
        return False
    
    # Check if already captured
    if is_already_captured(text, existing_challenges):
        return False
    
    # Check if it's a technology (excluded)
    if is_already_captured(text, excluded_items):
        return False
    
    # Must be a challenge
    if not is_challenge_item(text):
        return False
    
    # Should NOT be a pure scope item (action-oriented)
    if is_pure_scope_action(text):
        return False
    
    return True

def is_scope_item(text: str) -> bool:
    """Determine if text represents a scope of work item"""
    text_lower = text.lower()
    
    # Strong scope action verbs and nouns
    scope_actions = [
        'develop', 'design', 'implement', 'create', 'build', 'construct',
        'integrate', 'test', 'verify', 'validate', 'deliver', 'provide',
        'support', 'maintain', 'deploy', 'install', 'configure',
        'analyze', 'evaluate', 'assess', 'review', 'document', 'code',
        'generate', 'define', 'plan', 'architect', 'execute',
        'run', 'perform', 'conduct', 'establish', 'manage'
    ]
    
    # Scope-related nouns/phrases (technical work items)
    scope_nouns = [
        'architecture', 'development', 'acquisition', 'capture',
        'rendering', 'processing', 'packetization', 'synthesis',
        'timing closure', 'generation', 'validation', 'interface',
        'bring-up', 'bringup', 'bit stream', 'bitstream'
    ]
    
    # Non-scope indicators
    non_scope = [
        'team details', 'confidential', 'copyright', 'thank you', 
        'agenda', 'slide', 'page'
    ]
    
    # Check for action verbs
    has_action = any(text_lower.startswith(action) or f' {action} ' in text_lower 
                     or f' {action},' in text_lower or f' {action}.' in text_lower
                     for action in scope_actions)
    
    # Check for scope nouns
    has_scope_noun = any(noun in text_lower for noun in scope_nouns)
    
    # Should not contain non-scope indicators
    is_non_scope = any(indicator in text_lower for indicator in non_scope)
    
    # Proper format check
    is_proper = (len(text.split()) >= 3 and not text.isupper() and 
                 not text.endswith(':'))
    
    return (has_action or has_scope_noun) and not is_non_scope and is_proper

def is_pure_scope_action(text: str) -> bool:
    """Check if text is purely action-oriented (scope-like)"""
    text_lower = text.lower()
    
    # If it starts with clear action verbs and has no challenge indicators
    action_starts = ['develop', 'design', 'implement', 'create', 'build', 
                     'integrate', 'test', 'verify', 'validate', 'deliver']
    
    starts_with_action = any(text_lower.startswith(action) for action in action_starts)
    has_no_challenge_words = not any(word in text_lower for word in 
                                     ['challenge', 'difficult', 'complex', 'constraint',
                                      'issue', 'problem', 'limitation', 'critical'])
    
    return starts_with_action and has_no_challenge_words

def is_challenge_item(text: str) -> bool:
    """Determine if text represents a challenge (more strict)"""
    text_lower = text.lower()
    
    # Strong challenge indicators
    strong_challenge_words = [
        'challenge', 'challenging', 'difficult', 'complex', 'critical',
        'issue', 'problem', 'risk', 'limitation', 'constraint',
        'bottleneck', 'obstacle', 'hurdle', 'demanding',
        'tight timing', 'timing closure', 'critical path',
        'stringent', 'aggressive timeline', 'tight deadline',
        'resource constraints', 'area constraints', 'power constraints'
    ]
    
    # Weak indicators (need context)
    weak_indicators = ['requires', 'needs', 'must', 'essential']
    
    # Count strong indicators
    strong_count = sum(1 for word in strong_challenge_words if word in text_lower)
    
    # Has strong challenge language
    if strong_count >= 1:
        return True
    
    # Has weak indicators but also challenge context
    weak_count = sum(1 for word in weak_indicators if word in text_lower)
    if weak_count >= 2:
        return True
    
    return False

def is_pure_technology_mention(text: str) -> bool:
    """Check if text is just a technology name or list"""
    text_lower = text.lower()
    
    # Just tool/technology names without context
    tech_only_patterns = [
        r'^(?:vcs|verdi|spyglass|formality|uvm|soc|dft|rtl)$',
        r'^using (?:vcs|verdi|spyglass)',
        r'^(?:tools?|technologies?):\s*\w+(?:,\s*\w+)*$'
    ]
    
    return any(re.match(pattern, text_lower) for pattern in tech_only_patterns)

def is_section_header(text: str) -> bool:
    """Determine if text is a section header"""
    return (text.isupper() or 
            text.endswith(':') or 
            (len(text.split()) <= 3 and text[0].isupper()) or
            any(word in text.lower() for word in ['slide', 'page', 'section']))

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
    
    # Known technology patterns (fallback)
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

def extract_team_details(content: str) -> str:
    """Extract team details"""
    team_patterns = [
        r'Team\s*details[^\n]*\n\s*[•\-\*]\s*([^\n]+)',
        r'Team\s*size[^\n]*\n\s*[•\-\*]\s*([^\n]+)',
        r'Team[^\n]*:\s*([^\n]+)',
    ]
    
    for pattern in team_patterns:
        match = re.search(pattern, content, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    
    return ""

def clean_text(text: str) -> str:
    """Clean text content"""
    # Remove markdown
    text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
    text = re.sub(r'\*([^*]+)\*', r'\1', text)
    
    # Remove leading/trailing punctuation
    text = re.sub(r'^[:\-\s•*]+', '', text)
    text = re.sub(r'[:\-\s•*]+$', '', text)
    
    # Normalize whitespace
    text = re.sub(r'\s+', ' ', text)
    
    return text.strip()

def process_pdf_slides(pdf_path: str) -> List[Dict]:
    """Process PDF and extract structured data from slides"""
    
    if not os.path.exists(pdf_path):
        logger.error(f"File not found: {pdf_path}")
        return []
    
    try:
        pdf = fitz.open(pdf_path)
        slides_data = []
        
        for page_num in range(len(pdf)):
            page = pdf[page_num]
            text = page.get_text()
            
            if text.strip():
                cleaned_text = clean_text_content(text)
                slide_data = extract_structured_data_from_slide(cleaned_text)
                slide_data["slide_number"] = page_num + 1
                slides_data.append(slide_data)
        
        pdf.close()
        return slides_data
    
    except Exception as e:
        logger.error(f"Error processing PDF: {e}")
        return []

def clean_text_content(text: str) -> str:
    """Clean extracted text content"""
    watermark_patterns = [
        "Evaluation only", "Created with Aspose", "Copyright", "Confidential",
        "Proprietary", "DO NOT DISTRIBUTE", "www.tessolve.com", "sales@tessolve.com",
        "THANK YOU", "Aspose Pty Ltd", "Aspose.Slides",
    ]
    
    cleaned = text
    for pattern in watermark_patterns:
        cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE)
    
    cleaned = re.sub(r'\n\s*\n', '\n\n', cleaned)
    cleaned = re.sub(r'[ \t]{2,}', ' ', cleaned)
    
    return cleaned.strip()

def save_analysis_to_file(slides_data: List[Dict], base_name: str = "analysis"):
    """Save analysis to detailed.txt file with points"""
    
    if not slides_data:
        logger.warning("No slides to save")
        return
    
    detailed_file = f"{base_name}_detailed.txt"
    with open(detailed_file, "w", encoding="utf-8") as f:
        f.write("COMPLETE SLIDE ANALYSIS\n")
        f.write("=" * 70 + "\n\n")
        f.write(f"Total Slides Processed: {len(slides_data)}\n\n")
        
        grand_total_points = 0
        
        for slide in slides_data:
            f.write(f"SLIDE {slide['slide_number']}\n")
            f.write("-" * 70 + "\n")
            
            if slide['program_description']:
                f.write(f"PROGRAM: {slide['program_description']}\n\n")
            
            if slide['technologies']:
                f.write(f"TECHNOLOGIES ({len(slide['technologies'])} items):\n")
                for tech in slide['technologies']:
                    f.write(f"  • {tech['item']} [{tech['points']} points]\n")
                tech_points = len(slide['technologies']) * 5
                f.write(f"  Subtotal: {tech_points} points\n\n")
            
            if slide['key_challenges']:
                f.write(f"KEY CHALLENGES ({len(slide['key_challenges'])} items):\n")
                for j, challenge in enumerate(slide['key_challenges'], 1):
                    f.write(f"  {j}. {challenge['item']} [{challenge['points']} points]\n")
                challenge_points = len(slide['key_challenges']) * 5
                f.write(f"  Subtotal: {challenge_points} points\n\n")
            
            if slide['scope_of_work']:
                f.write(f"SCOPE OF WORK ({len(slide['scope_of_work'])} items):\n")
                for j, item in enumerate(slide['scope_of_work'], 1):
                    f.write(f"  {j}. {item['item']} [{item['points']} points]\n")
                scope_points = len(slide['scope_of_work']) * 5
                f.write(f"  Subtotal: {scope_points} points\n\n")
            
            if slide['team_details']:
                f.write(f"TEAM DETAILS: {slide['team_details']}\n\n")
            
            f.write(f"SLIDE TOTAL: {slide['total_points']} points\n")
            grand_total_points += slide['total_points']
            f.write("=" * 70 + "\n\n")
        
        f.write(f"\nGRAND TOTAL POINTS: {grand_total_points}\n")
    
    logger.info(f"Analysis saved to: {detailed_file}")

if __name__ == "__main__":
    pdf_path = input("Enter PDF path: ").strip()
    
    if os.path.exists(pdf_path):
        logger.info("Processing PDF...")
        slides_data = process_pdf_slides(pdf_path)
        
        if slides_data:
            base_name = os.path.splitext(os.path.basename(pdf_path))[0]
            save_analysis_to_file(slides_data, base_name)
            
            total_points = sum(slide['total_points'] for slide in slides_data)
            logger.info(f"Processed {len(slides_data)} slides")
        else:
            logger.warning("No slides found in the PDF")
    else:
        logger.error("File not found")