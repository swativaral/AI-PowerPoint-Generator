
import streamlit as st
import os
import re
from dotenv import load_dotenv
from google import genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# Load API Key
load_dotenv()
API_KEY = os.getenv("GEMINI_API_KEY")

# Page Configuration
st.set_page_config(
    page_title="AI PowerPoint Generator",
    page_icon="📊",
    layout="wide"
)

# Custom Design
st.markdown("""
<style>
.stApp {
    background-color: #101827;
    color: white;
}
h1, h2, h3 {
    color: #60A5FA;
}
</style>
""", unsafe_allow_html=True)

# Header
st.title("📊 AI PowerPoint Generator")
st.subheader("Create professional presentations using AI")
st.write("Enter a topic and generate your PowerPoint presentation.")
st.divider()

# User Inputs
topic = st.text_input(
    "Enter Presentation Topic",
    placeholder="Example: Artificial Intelligence"
)

num_slides = st.slider(
    "Number of Slides",
    min_value=3,
    max_value=12,
    value=5
)

audience = st.selectbox(
    "Select Audience",
    ["Students", "Professionals", "Beginners", "General Audience"]
)

# Generate Button
if st.button("✨ Generate Presentation", type="primary"):

    if not topic.strip():
        st.warning("Please enter a presentation topic.")

    elif not API_KEY:
        st.error("API key not found. Please check your .env file.")

    else:
        try:
            with st.spinner("AI is creating your presentation..."):

                client = genai.Client(api_key=API_KEY)

                prompt = f"""
                Create a PowerPoint presentation about {topic}.

                Number of slides: {num_slides}
                Target audience: {audience}

                Return exactly {num_slides} slides.

                Use this format:

                SLIDE 1: Title
                TITLE: Slide heading
                POINTS:
                - Point one
                - Point two
                - Point three

                Repeat this format for every slide.
                Keep the content informative, clear and concise.
                Do not add markdown formatting.
                """

                response = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=prompt
                )

                ai_content = response.text

            # Create PowerPoint
            prs = Presentation()
            prs.slide_width = Inches(13.33)
            prs.slide_height = Inches(7.5)

            # Parse AI Response
            slides = re.split(
                r"SLIDE\s+\d+\s*:",
                ai_content,
                flags=re.IGNORECASE
            )

            slides = [s.strip() for s in slides if s.strip()]

            for slide_content in slides[:num_slides]:

                slide = prs.slides.add_slide(
                    prs.slide_layouts[6]
                )

                # Background
                background = slide.background
                fill = background.fill
                fill.solid()
                fill.fore_color.rgb = RGBColor(16, 24, 39)

                lines = slide_content.splitlines()

                title_text = "Presentation"
                points = []

                for line in lines:
                    line = line.strip()

                    if line.upper().startswith("TITLE:"):
                        title_text = line.split(":", 1)[1].strip()

                    elif line.startswith("-") or line.startswith("•"):
                        points.append(line.lstrip("-• ").strip())

                # Slide Title
                title_box = slide.shapes.add_textbox(
                    Inches(0.7), Inches(0.5),
                    Inches(11.9), Inches(1.0)
                )

                title_frame = title_box.text_frame
                title_frame.text = title_text

                title_para = title_frame.paragraphs[0]
                title_para.font.size = Pt(30)
                title_para.font.bold = True
                title_para.font.color.rgb = RGBColor(96, 165, 250)

                # Slide Content
                content_box = slide.shapes.add_textbox(
                    Inches(1), Inches(2),
                    Inches(11), Inches(4.5)
                )

                content_frame = content_box.text_frame
                content_frame.word_wrap = True

                if not points:
                    points = ["Explore the topic and its key concepts."]

                for point in points:
                    para = content_frame.add_paragraph()
                    para.text = "• " + point
                    para.font.size = Pt(22)
                    para.font.color.rgb = RGBColor(255, 255, 255)
                    para.space_after = Pt(18)

            # Save Presentation
            output_file = "AI_Generated_Presentation.pptx"
            prs.save(output_file)

            st.success("Your PowerPoint presentation is ready!")

            # Download Button
            with open(output_file, "rb") as file:
                st.download_button(
                    label="⬇️ Download PowerPoint",
                    data=file,
                    file_name=output_file,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

            # Preview Generated Content
            with st.expander("Preview AI Generated Content"):
                st.write(ai_content)

        except Exception as e:
            st.error(f"Something went wrong: {e}")

# Footer
st.divider()
st.caption("AI PowerPoint Generator | Python • Streamlit • Gemini AI")
