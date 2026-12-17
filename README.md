# AI PowerPoint Generator

An AI-powered web application that automatically generates professional PowerPoint presentations based on a user-provided topic using Google's Gemini AI.

## Features
- Generate presentations automatically using AI.
- Choose the number of slides (3–12).
- Select the target audience.
- Generate slide titles and bullet points.
- Download presentations in `.pptx` format.
- Simple and user-friendly Streamlit interface.

## Technologies Used
- Python
- Streamlit
- Google Gemini AI
- python-pptx
- python-dotenv

## Installation

1. Clone or download this repository.
2. Install the required packages:

   `py -m pip install -r requirements.txt`

3. Create a `.env` file in the project folder.
4. Add your Gemini API key:

   `GEMINI_API_KEY=your_api_key_here`

5. Run the application:

   `streamlit run app.py`

## Project Structure

```text
AI_PowerPoint_Generator/
│
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
└── .env
```

**Note:** Never upload your `.env` file or share your API key publicly.

## Output
The application generates a downloadable PowerPoint presentation (`.pptx`) containing AI-generated slide content.

## Author
Developed as part of an AI/ML Internship Project.