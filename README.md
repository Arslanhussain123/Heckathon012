
# 🧠 Visual Concept Deconstructor

An AI-powered educational application that transforms
complex study material into simple, visual, and interactive learning.

## Features

- Upload PDF, Word, PowerPoint, text, and images
- AI-generated simplified explanations
- English, Urdu, Roman Urdu, and Hindi language options
- Concept relationship maps
- Real-world analogies
- Exactly 3 misconception-focused quiz questions
- AI voice lesson generation
- Downloadable lessons

## Technologies

- Python
- Streamlit
- Google Gemini API
- Edge TTS
- GitHub
- Streamlit Community Cloud

## Local Installation

### 1. Clone the repository

```bash
git clone YOUR_GITHUB_REPOSITORY_URL
cd visual-concept-deconstructor
```

### 2. Install packages

```bash
pip install -r requirements.txt
```

### 3. Add your Gemini API key

Create a `.env` file:

```env
GEMINI_API_KEY=YOUR_API_KEY
GEMINI_MODEL=gemini-2.5-flash
```

### 4. Run the application

```bash
streamlit run app.py
```

## Deployment

Deploy this Streamlit app with
[Streamlit Community Cloud](https://share.streamlit.io/):

1. Push this project to a GitHub repository. Do not commit `.env` or
   `.streamlit/secrets.toml`.
2. In Streamlit Community Cloud, select **Create app**, then choose the
   repository, branch, and `app.py` as the main file.
3. In the app's **Settings → Secrets**, add:

   ```toml
   GEMINI_API_KEY = "your-gemini-api-key"
   GEMINI_MODEL = "gemini-2.5-flash"
   ```

4. Deploy the app. Community Cloud installs dependencies from
   `requirements.txt`.

## Project Goal

Help students understand difficult concepts
through simple explanations, visual maps,
analogies, quizzes, and audio learning.
