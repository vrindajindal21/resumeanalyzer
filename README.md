# Resume Analyzer Pro 🚀

Resume Analyzer Pro is a comprehensive, AI-powered desktop application built with Python and Tkinter that helps job seekers optimize their resumes for Applicant Tracking Systems (ATS) and recruiters. It analyzes resumes in various formats (PDF, DOCX, TXT) and provides detailed feedback, scoring, and optimization recommendations.

## 📸 Screenshots

<div align="center">
  <img src="screenshots/image11.png" width="400" alt="Dashboard Overview">
  <img src="screenshots/image4.png" width="400" alt="Analysis Results">
</div>

## ✨ Key Features

- **👤 User Authentication**: Secure login and registration functionality to manage personal resumes.
- **⚡ ATS Compatibility Check**: In-depth analysis of how well your resume performs against modern Applicant Tracking Systems.
- **📄 Multi-Format Support**: Seamlessly upload and parse resumes in **PDF**, **DOCX**, and **TXT** formats.
- **📊 Visual Score Dashboard**: Real-time visual representation of scores across multiple categories (ATS, Skills, Grammar, Format).
- **🎯 AI-Based Resume Scoring**: Advanced machine learning models categorize and score your resume based on industry standards.
- **🎨 Resume Builder & Formatter**: Tools to help you structure and format your resume for maximum impact.
- **🔍 Job Description Matching**: Compare your resume against specific job descriptions to find gaps and optimize for specific roles.
- **🔑 Keyword Optimizer**: Identify missing industry-specific keywords and identify keyword density.
- **📝 Grammar & Language Analysis**: Automated checking for common grammatical issues and tone analysis.
- **📊 Recruiter Analytics**: Insights into how recruiters might view your resume.
- **🌐 Multilingual Support**: Ability to analyze resumes in multiple languages.
- **📁 Resume History**: Save and manage multiple versions of your resumes.

## 🛠️ Technology Stack

- **Core**: Python
- **GUI**: Tkinter
- **NLP**: NLTK, Spacy, Transformers (Hugging Face)
- **Machine Learning**: Sentence-Transformers, PyTorch, NumPy
- **Data Handling**: Pandas, PDFPlumber, Docx2txt
- **Visualization**: Matplotlib

## 🚀 Getting Started

### Prerequisites

Ensure you have Python 3.8+ installed. You can download it from [python.org](https://www.python.org/).

### Installation

1.  **Clone the repository**:
    ```bash
    git clone https://github.com/vrindajindal21/resumeanalyzer.git
    cd resumeanalyzer
    ```

2.  **Create a virtual environment** (recommended):
    ```bash
    python -m venv venv
    source venv/bin/activate  # On Windows: venv\Scripts\activate
    ```

3.  **Install dependencies**:
    ```bash
    pip install -r requirements.txt
    ```

4.  **Download NLTK Data** (The app performs this automatically on first run, but you can do it manually):
    ```python
    import nltk
    nltk.download('punkt')
    nltk.download('stopwords')
    nltk.download('averaged_perceptron_tagger')
    ```

### Running the Application

Execute the main script:
```bash
python ResumeAnalyzer_AllModules_Active.py
```

## 📂 Project Structure

- `ResumeAnalyzer_AllModules_Active.py`: The main application script containing all modules and UI logic.
- `saved_resumes/`: Directory where analyzed resumes and reports are saved.
- `requirements.txt`: List of Python dependencies.

## 🤝 Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## 📝 License

This project is licensed under the MIT License - see the LICENSE file for details.

---
Developed with ❤️ by [Vrinda Jindal](https://github.com/vrindajindal21)
