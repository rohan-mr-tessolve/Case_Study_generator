import streamlit as st
import io
import logging
from processing import extract_text_from_ppt, identify_projects, generate_case_study_for_project
from ppt_utils import create_case_study_ppt, extract_images_from_ppt

logger = logging.getLogger(__name__)

def main():
    st.title("PPT to Case Study Converter")
    st.write("Upload a Tessolve-style IC Design Services PowerPoint to convert it to multiple case studies.")
    
    # File upload
    uploaded_file = st.file_uploader("Choose a PowerPoint file", type=["pptx", "ppt"])
    
    if uploaded_file is not None:
        # Extract text from PPT
        with st.spinner("Extracting content from PowerPoint..."):
            slides_data = extract_text_from_ppt(uploaded_file)
        
        # Extract images from PPT
        with st.spinner("Extracting images from PowerPoint..."):
            uploaded_file.seek(0)  # Reset file pointer
            images_by_slide = extract_images_from_ppt(uploaded_file)
        
        if slides_data:
            st.success(f"Extracted {len(slides_data)} slides!")
            # Identify projects with improved grouping
            with st.spinner("Identifying and grouping projects..."):
                projects = identify_projects(slides_data)
            
            if not projects:
                st.warning("No projects identified. Using all slides as a single project.")
                projects = {"Combined Project": slides_data}
            
            st.success(f"Identified {len(projects)} projects!")
            
            # Display project overview
            st.subheader("Projects Identified")
            for i, (project_name, project_slides) in enumerate(projects.items()):
                slide_nums = [s["slide_number"] for s in project_slides]
                st.write(f"{i+1}.{project_name} (Slides: {', '.join(map(str, slide_nums))})")
            
            # Process each project
            case_studies = []
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            # Convert to list
            projects_list = list(projects.items())
            
            # Collect ALL valid images from all slides first
            all_images = []
            for slide_num in sorted(images_by_slide.keys()):
                if images_by_slide[slide_num]:
                    for img_data in images_by_slide[slide_num]:
                        if isinstance(img_data, dict):
                            img_blob = img_data.get('blob')
                            if img_blob and len(img_blob) > 100:
                                all_images.append(img_data)
                                logger.info(f"Collected image from slide {slide_num} (caption: {img_data.get('caption', 'N/A')})")
                        else:
                            if img_data and len(img_data) > 100:
                                all_images.append({'blob': img_data, 'caption': 'Figure: Project Image'})
                                logger.info(f"Collected image from slide {slide_num}")
            
            logger.info(f"Total images collected: {len(all_images)}")
            
            # Skip ONLY project 0 (case study 0 - usually title slide)
            # Start output from project 1 (case study 1) onwards
            projects_to_process = projects_list[1:] if len(projects_list) > 1 else []
            
            # Assign images sequentially to case studies
            for i, (project_name, project_slides) in enumerate(projects_to_process):
                status_text.text(f"Processing {project_name}...")
                case_study = generate_case_study_for_project(project_name, project_slides)
                
                # Assign the i-th image to the i-th case study
                if i < len(all_images):
                    case_study['images'] = [all_images[i]]
                    logger.info(f"Assigned image {i} to case study {i+1}: {project_name}")
                else:
                    logger.info(f"No image available for case study {i+1}: {project_name}")
                
                img_count = len(case_study.get('images', []))
                logger.info(f"Project '{project_name}' - Images: {img_count}")
                
                case_studies.append(case_study)
                progress_bar.progress((i + 1) / len(projects_to_process))
            
            status_text.text("Processing complete!")
            
            # Generate the case study PPT
            with st.spinner("Generating case study presentation..."):
                case_study_ppt = create_case_study_ppt(case_studies)
            
            # Download button
            st.download_button(
                label="Download Case Studies PPT",
                data=case_study_ppt,
                file_name="Generated_Case_Studies.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )
            
            # Show preview of the case studies
            st.subheader("Case Studies Preview")
            
            for i, case_study in enumerate(case_studies):
                with st.expander(f"Case Study {i+1}: {case_study['about_program']}"):
                    st.write("**Customer Name:**", case_study["customer_name"])
                    st.write("**Domain:**", case_study["domain"])
                    st.write("**About the Program:**", case_study["about_program"])
                    
                    # Always display the "Scope of Work" heading
                    st.write("**Scope of Work:**")
                    if "scope_of_work" in case_study and case_study["scope_of_work"]:
                        for item in case_study["scope_of_work"]:
                            st.write("-", item)
                    else:
                        st.write("No scope details available.")
                    
                    st.write("**Technology:**")
                    for item in case_study["technology"]:
                        st.write("-", item)
                    
                    st.write("**Key Challenges:**")
                    for item in case_study["key_challenges"]:
                        st.write("-", item)

if __name__ == "__main__":
    main()