import tkinter as tk
from tkinter import filedialog, messagebox, ttk, font, scrolledtext
import os
import docx2txt
import pdfplumber
import requests
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import pandas as pd
import re
from collections import Counter
import nltk
from nltk.corpus import stopwords
from nltk.tokenize import word_tokenize, sent_tokenize
import spacy
import json
import io
from transformers import pipeline, AutoTokenizer, AutoModelForSequenceClassification
from sentence_transformers import SentenceTransformer, util
import torch
import numpy as np
from datetime import datetime
import webbrowser

# Industry-specific keywords and skills
INDUSTRY_KEYWORDS = {
    'Software Development': [
        'python', 'java', 'javascript', 'react', 'node.js', 'sql', 'nosql', 'aws', 'azure',
        'docker', 'kubernetes', 'ci/cd', 'git', 'agile', 'scrum', 'rest api', 'microservices'
    ],
    'Data Science': [
        'machine learning', 'deep learning', 'neural networks', 'pandas', 'numpy', 'scikit-learn',
        'tensorflow', 'pytorch', 'data visualization', 'statistics', 'big data', 'data mining'
    ],
    'Business & Management': [
        'project management', 'team leadership', 'strategic planning', 'business development',
        'stakeholder management', 'risk management', 'budget management', 'kpi', 'roi'
    ],
    'Marketing': [
        'digital marketing', 'seo', 'social media marketing', 'content strategy', 'google analytics',
        'email marketing', 'market research', 'brand management', 'campaign management'
    ],
    'Finance': [
        'financial analysis', 'accounting', 'budgeting', 'forecasting', 'risk assessment',
        'investment analysis', 'portfolio management', 'financial modeling', 'bloomberg'
    ]
}

# Soft skills that are valuable across industries
SOFT_SKILLS = [
    'communication', 'leadership', 'teamwork', 'problem solving', 'critical thinking',
    'time management', 'adaptability', 'creativity', 'emotional intelligence',
    'conflict resolution', 'decision making', 'presentation skills'
]

# Action verbs that make resumes more impactful
ACTION_VERBS = [
    'achieved', 'developed', 'implemented', 'created', 'managed', 'led', 'designed',
    'improved', 'increased', 'reduced', 'negotiated', 'coordinated', 'established'
]

# Download required NLTK data
nltk.download('punkt')
nltk.download('stopwords')
nltk.download('averaged_perceptron_tagger')

class ResumeAnalyzer:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Resume Analyzer Pro")
        self.root.geometry("1200x800")
        self.resume_text = ""
        
        # Set up saved_resumes directory with absolute path
        current_dir = os.path.dirname(os.path.abspath(__file__))
        self.saved_resumes_dir = os.path.join(current_dir, "saved_resumes")
        
        # Create saved_resumes directory if it doesn't exist
        if not os.path.exists(self.saved_resumes_dir):
            os.makedirs(self.saved_resumes_dir)
            print(f"Created saved_resumes directory at: {self.saved_resumes_dir}")
        
        # Initialize modern color scheme
        self.colors = {
            'primary': '#2c3e50',      # Dark blue-gray
            'secondary': '#3498db',     # Bright blue
            'background': '#f5f6fa',    # Light gray-blue
            'text': '#2c3e50',         # Dark blue-gray
            'accent': '#e74c3c',       # Red
            'success': '#2ecc71',      # Green
            'warning': '#f1c40f'       # Yellow
        }
        
        # Configure root window
        self.root.configure(bg=self.colors['background'])
        
        # Configure styles for a modern look
        style = ttk.Style()
        style.configure('Main.TFrame', background=self.colors['background'])
        
        # Header style
        style.configure('Header.TLabel',
                       font=('Helvetica', 24, 'bold'),
                       foreground=self.colors['primary'],
                       background=self.colors['background'])
        
        # Subheader style
        style.configure('SubHeader.TLabel',
                       font=('Helvetica', 16),
                       foreground=self.colors['secondary'],
                       background=self.colors['background'])
        
        # Custom button style
        style.configure('Custom.TButton',
                       font=('Helvetica', 11),
                       padding=12)
        
        # Create main frame
        self.main_frame = ttk.Frame(self.root, style='Main.TFrame')
        self.main_frame.pack(fill='both', expand=True)
        
        # Initialize the resume data
        self.resume_text = None
        self.analysis_results = {}
        
        # Create main interface
        self.create_main_interface()
    
    def create_main_interface(self):
        """Create the main interface with improved UI layout."""
        # Create main container frame
        container = ttk.Frame(self.root)
        container.pack(fill='both', expand=True, padx=30, pady=(20, 10))
        
        # Header
        header = ttk.Label(container, text="Resume Analyzer Pro", 
                          style='Header.TLabel',
                          font=('Helvetica', 24, 'bold'))
        header.pack(pady=(0, 30))
        
        # Create grid frame for buttons
        grid_frame = ttk.Frame(container)
        grid_frame.pack(fill='both', expand=True)
        
        # Configure grid columns to be equal width
        grid_frame.grid_columnconfigure(0, weight=1)
        grid_frame.grid_columnconfigure(1, weight=1)
        
        # Module buttons with icons and improved layout
        modules = [
            ("👤 User Authentication", self.authenticate_user, 0, 0),
            ("⚡ ATS Compatibility Check", self.check_ats, 0, 1),
            ("📄 Resume Upload & Parsing", self.analyze_resume, 1, 0),
            ("📊 Visual Score Dashboard", self.show_dashboard, 1, 1),
            ("🎯 AI-Based Resume Scoring", self.score_resume, 2, 0),
            ("🎨 Resume Builder & Formatter", self.build_resume, 2, 1),
            ("🔍 Job Description Matching", self.match_jd, 3, 0),
            ("🔑 Keyword Optimizer", self.optimize_keywords, 3, 1),
            ("📝 Grammar & Language Analysis", self.check_grammar, 4, 0),
            ("📊 Recruiter Analytics", self.recruiter_analytics, 4, 1),
            ("📊 Section-wise Feedback", self.section_feedback, 5, 0),
            ("🌐 Multilingual Support", self.translate_resume, 5, 1),
            ("📁 View Saved Resumes", self.view_saved_resumes, 6, 0)
        ]
        
        # Create styled buttons
        for text, command, row, col in modules:
            btn = ttk.Button(grid_frame, text=text, command=command, style='Custom.TButton')
            btn.grid(row=row, column=col, pady=5, padx=10, sticky='ew')
        
        # Add Complete Analysis button at bottom
        complete_frame = ttk.Frame(container)
        complete_frame.pack(fill='x', pady=(20, 10))
        
        analyze_all_btn = ttk.Button(complete_frame, 
                                   text="🚀 Complete Analysis", 
                                   command=self.analyze_all,
                                   style='Custom.TButton')
        analyze_all_btn.pack(fill='x')

    def parse_resume(self, file_path):
        """Parse resume from PDF, DOCX, or TXT file."""
        try:
            text = ""
            if file_path.lower().endswith('.pdf'):
                try:
                    with pdfplumber.open(file_path) as pdf:
                        for page in pdf.pages:
                            extracted_text = page.extract_text()
                            if extracted_text:
                                text += extracted_text + "\n"
                except Exception as e:
                    messagebox.showerror("Error", f"Error reading PDF: {str(e)}")
                    return None
            elif file_path.lower().endswith('.docx'):
                try:
                    text = docx2txt.process(file_path)
                except Exception as e:
                    messagebox.showerror("Error", f"Error reading DOCX: {str(e)}")
                    return None
            elif file_path.lower().endswith('.txt'):
                try:
                    with open(file_path, 'r', encoding='utf-8') as file:
                        text = file.read()
                except Exception as e:
                    try:
                        with open(file_path, 'r', encoding='latin-1') as file:
                            text = file.read()
                    except Exception as e2:
                        messagebox.showerror("Error", f"Error reading TXT: {str(e2)}")
                        return None
            else:
                messagebox.showerror("Error", "Unsupported file format. Please upload PDF, DOCX, or TXT files.")
                return None
            
            if not text or text.isspace():
                messagebox.showwarning("Warning", "No text could be extracted from the file.")
                return None
            
            self.resume_text = text.strip()
            return self.resume_text
        except Exception as e:
            messagebox.showerror("Error", f"Error parsing resume: {str(e)}")
            return None

    def analyze_all(self):
        """Perform complete resume analysis and display results in tabs."""
        if not hasattr(self, 'resume_text') or not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first using 'Resume Upload & Parsing'")
            return
            
        # Create results window
        results = tk.Toplevel(self.root)
        results.title("Complete Resume Analysis")
        results.geometry("1000x800")
        
        # Create notebook for tabs
        notebook = ttk.Notebook(results)
        notebook.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Create all analysis tabs
        tabs = {
            'Complete Analysis': ttk.Frame(notebook),
            'Profile Summary': ttk.Frame(notebook),
            'Education': ttk.Frame(notebook),
            'Experience': ttk.Frame(notebook),
            'Skills': ttk.Frame(notebook),
            'ATS Analysis': ttk.Frame(notebook),
            'Recommendations': ttk.Frame(notebook)
        }
        
        for name, tab in tabs.items():
            notebook.add(tab, text=name)
        
        # Extract all information
        personal_details = self.extract_personal_details()
        education_details = self.extract_education()
        experience_details = self.extract_experience()
        skills_details = self.extract_skills_categorized()
        
        # Complete Analysis Tab
        complete_analysis = f"""
COMPREHENSIVE RESUME ANALYSIS REPORT
==================================

1. PERSONAL INFORMATION
----------------------
Name: {personal_details.get('name', 'Not found')}
Email: {personal_details.get('email', 'Not found')}
Phone: {personal_details.get('phone', 'Not found')}

2. EDUCATION SUMMARY
-------------------
"""
        for edu in education_details:
            complete_analysis += f"\n• {edu.get('degree', 'Degree')}"
            complete_analysis += f"\n  Institution: {edu.get('institution', 'Not specified')}"
            complete_analysis += f"\n  Score: {edu.get('score', 'Not specified')}"
            complete_analysis += f"\n  Year: {edu.get('year', 'Not specified')}\n"

        complete_analysis += "\n3. EXPERIENCE OVERVIEW\n--------------------\n"
        for exp in experience_details:
            complete_analysis += f"\n• {exp.get('title', 'Role')}"
            complete_analysis += f"\n  Company: {exp.get('company', 'Not specified')}"
            if exp.get('date'):
                complete_analysis += f"\n  Duration: {exp['date']}"
            complete_analysis += "\n  Key Achievements:"
            for detail in exp.get('details', []):
                complete_analysis += f"\n    - {detail}"
            complete_analysis += "\n"

        complete_analysis += "\n4. SKILLS MATRIX\n--------------\n"
        for category, skills_list in skills_details.items():
            if skills_list:
                complete_analysis += f"\n• {category}:\n"
                for skill in skills_list:
                    complete_analysis += f"  - {skill}\n"

        # Calculate scores
        ats_score = self.analyze_ats()
        format_score = self.analyze_formatting()
        keyword_score = self.analyze_keywords()
        
        complete_analysis += f"""
5. RESUME SCORES
---------------
ATS Compatibility: {ats_score}%
Format Quality: {format_score}%
Keyword Optimization: {keyword_score}%

6. KEY FINDINGS
--------------
{self.get_ats_recommendations()}

7. KEYWORD ANALYSIS
------------------
{self.analyze_keyword_density()}

8. IMPROVEMENT RECOMMENDATIONS
----------------------------
{self.get_detailed_recommendations(personal_details, experience_details, education_details, skills_details)}
"""
        
        self.create_text_widget(tabs['Complete Analysis'], "Complete Resume Analysis", complete_analysis)
        
        # Profile Summary Tab
        profile_text = f"""
Personal Details
---------------
Name: {personal_details.get('name', 'Not found')}
Email: {personal_details.get('email', 'Not found')}
Phone: {personal_details.get('phone', 'Not found')}

Profile Summary
--------------
{self.extract_profile_summary()}
"""
        self.create_text_widget(tabs['Profile Summary'], "Profile Information", profile_text)
        
        # Education Tab
        education_text = "Education Details\n----------------\n\n"
        for edu in education_details:
            education_text += f"Degree: {edu.get('degree', 'Not specified')}\n"
            education_text += f"Institution: {edu.get('institution', 'Not specified')}\n"
            education_text += f"Score: {edu.get('score', 'Not specified')}\n"
            education_text += f"Year: {edu.get('year', 'Not specified')}\n"
            education_text += "-" * 50 + "\n\n"
        self.create_text_widget(tabs['Education'], "Education Details", education_text)
        
        # Experience Tab
        experience_text = "Experience Details\n-----------------\n\n"
        for exp in experience_details:
            experience_text += f"Title: {exp.get('title', 'Not specified')}\n"
            experience_text += f"Company: {exp.get('company', 'Not specified')}\n"
            if exp.get('date'):
                experience_text += f"Duration: {exp['date']}\n"
            experience_text += "\nKey Responsibilities:\n"
            for detail in exp.get('details', []):
                experience_text += f"• {detail}\n"
            experience_text += "-" * 50 + "\n\n"
        self.create_text_widget(tabs['Experience'], "Experience Details", experience_text)
        
        # Skills Tab
        skills_text = "Skills Analysis\n--------------\n\n"
        for category, skills_list in skills_details.items():
            if skills_list:
                skills_text += f"{category}:\n"
                for skill in skills_list:
                    skills_text += f"• {skill}\n"
                skills_text += "\n"
        self.create_text_widget(tabs['Skills'], "Skills Analysis", skills_text)
        
        # ATS Analysis Tab
        ats_text = f"""
ATS Compatibility Analysis
-------------------------
Overall ATS Score: {ats_score}%
Format Score: {format_score}%
Keyword Optimization Score: {keyword_score}%

Key Findings:
{self.get_ats_recommendations()}

Keyword Analysis:
{self.analyze_keyword_density()}
"""
        self.create_text_widget(tabs['ATS Analysis'], "ATS Analysis", ats_text)
        
        # Recommendations Tab
        recommendations = self.get_detailed_recommendations(personal_details, experience_details, education_details, skills_details)
        self.create_text_widget(tabs['Recommendations'], "Recommendations", recommendations)

    def extract_profile_summary(self):
        """Extract profile summary from resume."""
        text = self.resume_text
        
        # Try to find profile summary section
        summary = ""
        summary_keywords = ['profile summary', 'professional summary', 'summary', 'objective']
        
        lines = text.split('\n')
        in_summary = False
        
        for i, line in enumerate(lines):
            line_lower = line.lower()
            
            # Check if this line starts the summary section
            if any(keyword in line_lower for keyword in summary_keywords) and not in_summary:
                in_summary = True
                continue
            
            # Check if we've reached the next section
            if in_summary and any(section in line_lower for section in 
                ['experience', 'education', 'skills', 'projects']):
                break
            
            # Add line to summary if we're in the summary section
            if in_summary and line.strip():
                summary += line + "\n"
        
        return summary.strip() if summary.strip() else "No profile summary found"

    def analyze_keywords(self):
        """Analyze keyword optimization score."""
        if not self.resume_text:
            return 0
            
        score = 100
        text = self.resume_text.lower()
        
        # Check for important keywords
        important_keywords = set([
            'experience', 'education', 'skills', 'projects',
            'achievements', 'responsibilities', 'summary'
        ])
        
        found_keywords = sum(1 for keyword in important_keywords if keyword in text)
        score -= (len(important_keywords) - found_keywords) * 10
        
        # Check for action verbs
        action_verbs = set([
            'developed', 'managed', 'created', 'implemented',
            'designed', 'led', 'coordinated', 'achieved'
        ])
        
        found_verbs = sum(1 for verb in action_verbs if verb in text)
        score -= (len(action_verbs) - found_verbs) * 5
        
        return max(0, score)

    def analyze_ats(self):
        # Implement detailed ATS analysis
        score = 100
        text = self.resume_text.lower()
        
        # Check for essential sections
        sections = ['experience', 'education', 'skills', 'contact']
        for section in sections:
            if section not in text:
                score -= 15
        
        # Check for content length
        words = len(text.split())
        if words < 300:
            score -= 20
        elif words > 1000:
            score -= 10
        
        return max(0, score)

    def analyze_skills_detailed(self):
        # Implement detailed skills analysis
        score = 100
        text = self.resume_text.lower()
        
        # Check for technical skills
        tech_skills = self.extract_technical_skills()
        if len(tech_skills) < 5:
            score -= 20
        
        # Check for soft skills
        soft_skills = self.extract_soft_skills()
        if len(soft_skills) < 3:
            score -= 20
        
        return max(0, score)

    def analyze_grammar(self):
        # Implement grammar analysis
        score = 100
        text = self.resume_text
        
        # Basic checks
        sentences = text.split('.')
        for sentence in sentences:
            if sentence.strip().startswith(('and', 'but', 'or')):
                score -= 5
            
            words = sentence.split()
            if len(words) > 30:  # Too long sentences
                score -= 5
        
        return max(0, score)

    def analyze_formatting(self):
        # Implement formatting analysis
        score = 100
        lines = self.resume_text.split('\n')
        
        # Check section headers
        if not any(line.isupper() for line in lines):
            score -= 20
        
        # Check bullet points
        if not any(line.strip().startswith(('•', '-', '*')) for line in lines):
            score -= 20
        
        # Check spacing
        if any(len(line.strip()) > 0 and len(line) - len(line.lstrip()) > 8 for line in lines):
            score -= 20
        
        return max(0, score)

    def get_strengths(self):
        strengths = []
        text = self.resume_text.lower()
        
        # Check for quantifiable achievements
        if any(char.isdigit() for char in text):
            strengths.append("✓ Contains quantifiable achievements")
        
        # Check for action verbs
        action_verbs = ['developed', 'managed', 'created', 'implemented', 'led']
        if any(verb in text for verb in action_verbs):
            strengths.append("✓ Uses strong action verbs")
        
        # Check for technical skills
        tech_skills = self.extract_technical_skills()
        if len(tech_skills) >= 5:
            strengths.append("✓ Good range of technical skills")
        
        return "\n".join(strengths) if strengths else "No major strengths identified"

    def get_improvements(self):
        improvements = []
        text = self.resume_text.lower()
        
        # Check content length
        if len(text.split()) < 300:
            improvements.append("➤ Add more detailed content")
        
        # Check for passive voice
        passive_indicators = ['was', 'were', 'being', 'been']
        if any(word in text for word in passive_indicators):
            improvements.append("➤ Reduce use of passive voice")
        
        # Check for technical skills
        if len(self.extract_technical_skills()) < 5:
            improvements.append("➤ Add more specific technical skills")
        
        return "\n".join(improvements) if improvements else "No major improvements needed"

    def get_quick_action(self, score, category):
        if score >= 80:
            return f"{category} score is good"
        elif score >= 60:
            return f"Improve {category.lower()} score with minor updates"
        else:
            return f"Significant improvement needed in {category.lower()}"

    def create_complete_dashboard(self, parent, ats_score, skills_score, grammar_score, format_score):
        fig, ax = plt.subplots(figsize=(10, 5))
        
        # Data
        categories = ['ATS', 'Skills', 'Grammar', 'Format']
        scores = [ats_score, skills_score, grammar_score, format_score]
        colors = ['#2ecc71' if score >= 80 else '#f1c40f' if score >= 60 else '#e74c3c' for score in scores]
        
        # Create bar chart
        bars = ax.bar(categories, scores, color=colors)
        
        # Customize chart
        ax.set_ylim(0, 100)
        ax.set_title('Resume Analysis Dashboard')
        
        # Add value labels
        for bar in bars:
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height,
                   f'{int(height)}%', ha='center', va='bottom')
        
        # Create canvas
        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(side=tk.BOTTOM, fill=tk.BOTH, expand=True)

    def extract_technical_skills(self):
        text = self.resume_text.lower()
        tech_skills = set()
        
        # Add your own comprehensive list of technical skills
        common_tech = ['python', 'java', 'javascript', 'sql', 'aws', 'docker', 'kubernetes',
                      'react', 'angular', 'node.js', 'machine learning', 'data analysis']
        
        for skill in common_tech:
            if skill in text:
                tech_skills.add(skill)
        
        return list(tech_skills)

    def extract_soft_skills(self):
        text = self.resume_text.lower()
        soft_skills = set()
        
        # Add your own comprehensive list of soft skills
        common_soft = ['leadership', 'communication', 'teamwork', 'problem solving',
                      'project management', 'time management', 'analytical']
        
        for skill in common_soft:
            if skill in text:
                soft_skills.add(skill)
        
        return list(soft_skills)

    def create_text_widget(self, parent, title, content):
        """Create a scrolled text widget with title."""
        # Create frame for the section
        frame = ttk.Frame(parent)
        frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Add title
        title_label = ttk.Label(frame, 
                              text=title,
                              style='SubHeader.TLabel',
                              font=('Helvetica', 12, 'bold'))
        title_label.pack(pady=(5, 10))
        
        # Create text widget with scrollbar
        text_frame = ttk.Frame(frame)
        text_frame.pack(fill='both', expand=True)
        
        scrollbar = ttk.Scrollbar(text_frame)
        scrollbar.pack(side='right', fill='y')
        
        text_widget = tk.Text(text_frame, 
                            wrap=tk.WORD,
                            yscrollcommand=scrollbar.set,
                            font=('Helvetica', 10),
                            padx=10,
                            pady=10)
        text_widget.pack(side='left', fill='both', expand=True)
        
        # Configure scrollbar
        scrollbar.config(command=text_widget.yview)
        
        # Insert content
        text_widget.insert('1.0', content)
        text_widget.config(state='disabled')  # Make read-only
        
        return text_widget

    # Implement other module functions
    def authenticate_user(self):
        """Implement user authentication with login/register functionality."""
        auth_window = tk.Toplevel(self.root)
        auth_window.title("User Authentication")
        auth_window.geometry("400x500")
        
        # Create notebook for login/register tabs
        notebook = ttk.Notebook(auth_window)
        notebook.pack(pady=10, expand=True)
        
        # Login tab
        login_frame = ttk.Frame(notebook)
        notebook.add(login_frame, text="Login")
        
        # Register tab
        register_frame = ttk.Frame(notebook)
        notebook.add(register_frame, text="Register")
        
        # Login Form
        ttk.Label(login_frame, text="Login", font=('Helvetica', 16, 'bold')).pack(pady=10)
        
        ttk.Label(login_frame, text="Email:").pack(pady=5)
        login_email = ttk.Entry(login_frame, width=30)
        login_email.pack(pady=5)
        
        ttk.Label(login_frame, text="Password:").pack(pady=5)
        login_password = ttk.Entry(login_frame, width=30, show="*")
        login_password.pack(pady=5)
        
        def handle_login():
            email = login_email.get()
            password = login_password.get()
            
            if not email or not password:
                messagebox.showerror("Error", "Please fill in all fields")
                return
            
            # Here you would typically verify against a database
            # For demo, we'll just check if email contains @ and password length
            if '@' in email and len(password) >= 6:
                self.current_user = {'email': email}
                messagebox.showinfo("Success", "Login successful!")
                auth_window.destroy()
            else:
                messagebox.showerror("Error", "Invalid credentials")
        
        ttk.Button(login_frame, text="Login", command=handle_login).pack(pady=20)
        
        # Register Form
        ttk.Label(register_frame, text="Register", font=('Helvetica', 16, 'bold')).pack(pady=10)
        
        ttk.Label(register_frame, text="Full Name:").pack(pady=5)
        reg_name = ttk.Entry(register_frame, width=30)
        reg_name.pack(pady=5)
        
        ttk.Label(register_frame, text="Email:").pack(pady=5)
        reg_email = ttk.Entry(register_frame, width=30)
        reg_email.pack(pady=5)
        
        ttk.Label(register_frame, text="Password:").pack(pady=5)
        reg_password = ttk.Entry(register_frame, width=30, show="*")
        reg_password.pack(pady=5)
        
        ttk.Label(register_frame, text="Confirm Password:").pack(pady=5)
        reg_confirm = ttk.Entry(register_frame, width=30, show="*")
        reg_confirm.pack(pady=5)
        
        def handle_register():
            name = reg_name.get()
            email = reg_email.get()
            password = reg_password.get()
            confirm = reg_confirm.get()
            
            if not all([name, email, password, confirm]):
                messagebox.showerror("Error", "Please fill in all fields")
                return
            
            if password != confirm:
                messagebox.showerror("Error", "Passwords do not match")
                return
            
            if '@' not in email:
                messagebox.showerror("Error", "Invalid email format")
                return
            
            if len(password) < 6:
                messagebox.showerror("Error", "Password must be at least 6 characters")
                return
            
            # Here you would typically save to a database
            self.current_user = {'email': email, 'name': name}
            messagebox.showinfo("Success", "Registration successful!")
            auth_window.destroy()
        
        ttk.Button(register_frame, text="Register", command=handle_register).pack(pady=20)

    def analyze_resume(self):
        file_path = filedialog.askopenfilename(
            filetypes=[
                ("All supported formats", "*.pdf;*.docx;*.txt"),
                ("PDF files", "*.pdf"),
                ("Word files", "*.docx"),
                ("Text files", "*.txt")
            ]
        )
        if not file_path:
            return
            
        # Show loading message
        loading_window = tk.Toplevel(self.root)
        loading_window.title("Processing")
        loading_window.geometry("300x100")
        loading_label = ttk.Label(loading_window, text="Processing resume...\nPlease wait...")
        loading_label.pack(pady=20)
        loading_window.update()
        
        try:
            resume_text = self.parse_resume(file_path)
            loading_window.destroy()
            
            if resume_text:
                self.analyze_all()  # Show complete analysis
                
        except Exception as e:
            loading_window.destroy()
            messagebox.showerror("Error", f"An error occurred: {str(e)}")

    def score_resume(self):
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        self.analyze_all()

    def check_grammar(self):
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        score = self.analyze_grammar()
        messagebox.showinfo("Grammar Score", f"Grammar Score: {score}%")

    def section_feedback(self):
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        self.show_section_feedback()

    def check_ats(self):
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        score = self.analyze_ats()
        messagebox.showinfo("ATS Score", f"ATS Compatibility Score: {score}%")

    def show_dashboard(self):
        """Display visual score dashboard with detailed metrics."""
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        
        # Create dashboard window
        dashboard = tk.Toplevel(self.root)
        dashboard.title("Resume Score Dashboard")
        dashboard.geometry("1200x800")
        dashboard.configure(bg=self.colors['background'])
        
        # Create main frame
        main_frame = ttk.Frame(dashboard, style='Main.TFrame')
        main_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Header
        ttk.Label(main_frame, 
                 text="Resume Analysis Dashboard", 
                 style='Header.TLabel').pack(pady=(0, 20))
        
        # Calculate scores
        ats_score = self.analyze_ats()
        format_score = self.analyze_formatting()
        skills_score = len(self.extract_skills_categorized()['Technical Skills']) * 5
        skills_score = min(skills_score, 100)
        grammar_score = self.analyze_grammar()
        overall_score = (ats_score + format_score + skills_score + grammar_score) / 4
        
        # Create figure with subplots
        fig = plt.Figure(figsize=(12, 8), facecolor=self.colors['background'])
        
        # Score Breakdown Bar Chart (top left)
        ax1 = fig.add_subplot(221)
        categories = ['ATS', 'Format', 'Skills', 'Grammar']
        scores = [ats_score, format_score, skills_score, grammar_score]
        colors = ['#2ecc71' if score >= 80 else '#f1c40f' if score >= 60 else '#e74c3c' for score in scores]
        bars = ax1.bar(categories, scores, color=colors)
        ax1.set_title('Score Breakdown', color=self.colors['primary'], pad=20)
        ax1.set_ylim(0, 100)
        for bar in bars:
            height = bar.get_height()
            ax1.text(bar.get_x() + bar.get_width()/2., height,
                    f'{int(height)}%', ha='center', va='bottom')
        ax1.set_facecolor(self.colors['background'])
        
        # Overall Score Display (top right)
        ax2 = fig.add_subplot(222)
        self.create_circular_progress(ax2, overall_score)
        ax2.set_title('Overall Score', color=self.colors['primary'], pad=20)
        ax2.set_facecolor(self.colors['background'])
        
        # Skills Distribution Pie Chart (bottom left)
        ax3 = fig.add_subplot(223)
        skills = self.extract_skills_categorized()
        skill_counts = {k: len(v) for k, v in skills.items() if v}
        if skill_counts:
            labels = list(skill_counts.keys())
            sizes = list(skill_counts.values())
            ax3.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90,
                   colors=plt.cm.Pastel1(np.linspace(0, 1, len(labels))))
            ax3.set_title('Skills Distribution', color=self.colors['primary'], pad=20)
        ax3.set_facecolor(self.colors['background'])
        
        # Progress Over Time Line Chart (bottom right)
        ax4 = fig.add_subplot(224)
        dates = ['Week 1', 'Week 2', 'Week 3', 'Week 4']
        progress = [65, 75, 85, overall_score]
        ax4.plot(dates, progress, marker='o', color=self.colors['secondary'], linewidth=2)
        ax4.set_title('Progress Over Time', color=self.colors['primary'], pad=20)
        ax4.set_ylim(0, 100)
        ax4.grid(True, linestyle='--', alpha=0.7)
        ax4.set_facecolor(self.colors['background'])
        
        # Adjust layout
        fig.tight_layout(pad=3.0)
        
        # Create canvas
        canvas = FigureCanvasTkAgg(fig, master=main_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(side=tk.TOP, fill=tk.BOTH, expand=1)
        
        # Add detailed analysis in a scrolled text widget with custom styling
        analysis_frame = ttk.Frame(main_frame, style='Main.TFrame')
        analysis_frame.pack(fill='both', expand=True, pady=10)
        
        ttk.Label(analysis_frame, 
                 text="Detailed Analysis", 
                 style='SubHeader.TLabel').pack(pady=(0, 10))
        
        analysis_text = scrolledtext.ScrolledText(analysis_frame, 
                                                height=10,
                                                font=('Helvetica', 11),
                                                bg='white',
                                                wrap=tk.WORD)
        analysis_text.pack(fill='both', expand=True)
        
        # Add analysis details with improved formatting
        analysis = f"""📊 DETAILED ANALYSIS REPORT
═══════════════════════

🎯 Overall Score: {overall_score:.1f}%
{('✅ Excellent' if overall_score >= 80 else '📌 Good' if overall_score >= 60 else '⚠️ Needs Improvement')}

🤖 ATS Compatibility: {ats_score}%
{self.get_ats_recommendations()}

📝 Format Quality: {format_score}%
• {'✅ Good structure' if format_score >= 80 else '⚠️ Structure needs improvement'}
• {'✅ Consistent formatting' if format_score >= 80 else '⚠️ Inconsistent formatting'}
• {'✅ Appropriate length' if format_score >= 80 else '⚠️ Length needs adjustment'}

🔧 Skills Coverage: {skills_score}%
• Technical Skills: {len(skills['Technical Skills'])}
• Soft Skills: {len(skills['Soft Skills'])}
• Tools & Technologies: {len(skills['Tools & Technologies'])}

📚 Grammar & Language: {grammar_score}%
• {'✅ Excellent writing' if grammar_score >= 80 else '📌 Good writing' if grammar_score >= 60 else '⚠️ Needs improvement'}
• {'✅ No major issues' if grammar_score >= 80 else '📌 Some issues found' if grammar_score >= 60 else '⚠️ Several issues found'}

💡 Recommendations:
{self.get_improvements()}
"""
        analysis_text.insert('1.0', analysis)
        analysis_text.config(state='disabled')

    def create_circular_progress(self, ax, value):
        """Create a circular progress indicator for the overall score."""
        # Create circle
        circle = plt.Circle((0.5, 0.5), 0.4, fill=False, color='gray', linewidth=3)
        ax.add_artist(circle)
        
        # Create progress arc
        theta = np.linspace(0, 2 * np.pi * value/100, 100)
        x = 0.5 + 0.4 * np.cos(theta)
        y = 0.5 + 0.4 * np.sin(theta)
        
        color = '#2ecc71' if value >= 80 else '#f1c40f' if value >= 60 else '#e74c3c'
        ax.plot(x, y, color=color, linewidth=4)
        
        # Add text
        ax.text(0.5, 0.5, f'{int(value)}%', 
                ha='center', va='center',
                fontsize=24, fontweight='bold',
                color=self.colors['primary'])
        
        # Set limits and remove axes
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        ax.axis('off')

    def build_resume(self):
        """Implement resume builder with templates and formatting options."""
        if not hasattr(self, 'current_user'):
            messagebox.showinfo("Login Required", "Please login first")
            self.authenticate_user()
            return
        
        builder = tk.Toplevel(self.root)
        builder.title("Resume Builder")
        builder.geometry("1000x700")
        
        # Create notebook for different sections
        notebook = ttk.Notebook(builder)
        notebook.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Create frames for each section
        personal_frame = ttk.Frame(notebook)
        education_frame = ttk.Frame(notebook)
        experience_frame = ttk.Frame(notebook)
        skills_frame = ttk.Frame(notebook)
        template_frame = ttk.Frame(notebook)
        preview_frame = ttk.Frame(notebook)
        
        notebook.add(personal_frame, text='Personal Info')
        notebook.add(education_frame, text='Education')
        notebook.add(experience_frame, text='Experience')
        notebook.add(skills_frame, text='Skills')
        notebook.add(template_frame, text='Template')
        notebook.add(preview_frame, text='Preview')
        
        # Personal Information Section
        ttk.Label(personal_frame, text="Personal Information", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        personal_fields = {}
        required_fields = ['Full Name', 'Email', 'Phone']
        for field in ['Full Name', 'Email', 'Phone', 'Location', 'LinkedIn']:
            frame = ttk.Frame(personal_frame)
            frame.pack(fill='x', padx=20, pady=5)
            label_text = f"{field}:" + (" *" if field in required_fields else "")
            ttk.Label(frame, text=label_text).pack(side='left')
            entry = ttk.Entry(frame, width=40)
            entry.pack(side='left', padx=10)
            personal_fields[field] = entry
        
        # Education Section
        ttk.Label(education_frame, text="Education", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        education_entries = []
        def add_education():
            frame = ttk.Frame(education_frame)
            frame.pack(fill='x', padx=20, pady=10)
            
            fields = {}
            for field in ['Degree', 'Institution', 'Year', 'Score']:
                field_frame = ttk.Frame(frame)
                field_frame.pack(fill='x', pady=2)
                ttk.Label(field_frame, text=f"{field}:").pack(side='left')
                entry = ttk.Entry(field_frame, width=40)
                entry.pack(side='left', padx=10)
                fields[field] = entry
            
            education_entries.append(fields)
            
            ttk.Button(frame, text="Remove", 
                      command=lambda: [frame.destroy(), education_entries.remove(fields)]).pack(pady=5)
        
        ttk.Button(education_frame, text="Add Education", command=add_education).pack(pady=10)
        
        # Experience Section
        ttk.Label(experience_frame, text="Experience", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        experience_entries = []
        def add_experience():
            frame = ttk.Frame(experience_frame)
            frame.pack(fill='x', padx=20, pady=10)
            
            fields = {}
            for field in ['Title', 'Company', 'Duration', 'Location']:
                field_frame = ttk.Frame(frame)
                field_frame.pack(fill='x', pady=2)
                ttk.Label(field_frame, text=f"{field}:").pack(side='left')
                entry = ttk.Entry(field_frame, width=40)
                entry.pack(side='left', padx=10)
                fields[field] = entry
            
            # Description text area
            desc_frame = ttk.Frame(frame)
            desc_frame.pack(fill='x', pady=2)
            ttk.Label(desc_frame, text="Description:").pack(side='left')
            desc = tk.Text(desc_frame, height=4, width=40)
            desc.pack(side='left', padx=10)
            fields['Description'] = desc
            
            experience_entries.append(fields)
            
            ttk.Button(frame, text="Remove", 
                      command=lambda: [frame.destroy(), experience_entries.remove(fields)]).pack(pady=5)
        
        ttk.Button(experience_frame, text="Add Experience", command=add_experience).pack(pady=10)
        
        # Skills Section
        ttk.Label(skills_frame, text="Skills", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        skills_entries = {}
        for category in ['Technical Skills', 'Soft Skills', 'Tools & Technologies']:
            frame = ttk.Frame(skills_frame)
            frame.pack(fill='x', padx=20, pady=10)
            ttk.Label(frame, text=f"{category}:").pack(anchor='w')
            text = tk.Text(frame, height=4, width=50)
            text.pack(pady=5)
            text.insert('1.0', "Enter skills separated by commas")
            skills_entries[category] = text
        
        # Template Selection
        ttk.Label(template_frame, text="Select Template", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        template_var = tk.StringVar(value="professional")
        templates = {
            'professional': 'Professional Template',
            'modern': 'Modern Template',
            'creative': 'Creative Template',
            'simple': 'Simple Template'
        }
        
        for value, text in templates.items():
            ttk.Radiobutton(template_frame, text=text, value=value, variable=template_var).pack(pady=5)
        
        # Color Scheme Selection
        ttk.Label(template_frame, text="\nSelect Color Scheme", font=('Helvetica', 12, 'bold')).pack(pady=10)
        
        color_var = tk.StringVar(value="blue")
        colors = {
            'blue': 'Professional Blue',
            'gray': 'Modern Gray',
            'green': 'Fresh Green',
            'maroon': 'Classic Maroon'
        }
        
        for value, text in colors.items():
            ttk.Radiobutton(template_frame, text=text, value=value, variable=color_var).pack(pady=5)
        
        # Preview Section
        preview_text = scrolledtext.ScrolledText(preview_frame, wrap=tk.WORD, width=80, height=30)
        preview_text.pack(padx=10, pady=10, fill='both', expand=True)
        
        def update_preview():
            try:
                preview_text.delete('1.0', tk.END)
                resume_data = collect_resume_data()
                formatted_text = self.format_resume_for_preview(resume_data)
                preview_text.insert('1.0', formatted_text)
            except Exception as e:
                preview_text.insert('1.0', f"Error generating preview: {str(e)}")
        
        def collect_resume_data():
            return {
                'personal': {field: entry.get() for field, entry in personal_fields.items()},
                'education': [{field: entry.get() for field, entry in edu.items()} for edu in education_entries],
                'experience': [{field: (entry.get('1.0', tk.END) if isinstance(entry, tk.Text) else entry.get()) 
                              for field, entry in exp.items()} for exp in experience_entries],
                'skills': {category: text.get('1.0', tk.END).strip() for category, text in skills_entries.items()},
                'template': template_var.get(),
                'color_scheme': color_var.get()
            }
        
        def validate_resume_data(data):
            # Check required fields
            for field in required_fields:
                if not data['personal'][field].strip():
                    return False, f"Please fill in the required field: {field}"
            
            # Check if at least one education entry exists
            if not data['education']:
                return False, "Please add at least one education entry"
            
            # Check if at least one skill exists
            if not any(data['skills'].values()):
                return False, "Please add at least one skill"
            
            return True, "Validation successful"
        
        def generate_resume():
            resume_data = collect_resume_data()
            is_valid, message = validate_resume_data(resume_data)
            
            if not is_valid:
                messagebox.showerror("Validation Error", message)
                return
            
            if messagebox.askyesno("Confirm Save", "Do you want to save this resume?"):
                try:
                    self.format_resume(resume_data)
                    messagebox.showinfo("Success", "Resume saved successfully!")
                except Exception as e:
                    messagebox.showerror("Error", f"Failed to save resume: {str(e)}")
        
        # Add preview button
        ttk.Button(preview_frame, text="Update Preview", command=update_preview).pack(pady=10)
        
        # Add generate button at the bottom
        ttk.Button(builder, text="Generate Resume", command=generate_resume).pack(pady=20)

    def format_resume_for_preview(self, data):
        """Format resume for preview with selected template and styling."""
        formatted_text = []
        
        # Template-specific formatting
        if data['template'] == 'professional':
            formatted_text.append(f"{data['personal']['Full Name'].upper():^80}\n")
            formatted_text.append("=" * 80 + "\n")
        elif data['template'] == 'modern':
            formatted_text.append(f"\n{data['personal']['Full Name'].upper():^80}\n")
            formatted_text.append("-" * 80 + "\n")
        else:
            formatted_text.append(f"{data['personal']['Full Name'].upper()}\n")
            formatted_text.append("-" * 40 + "\n")
        
        # Contact Information
        contact_info = []
        if data['personal']['Email']:
            contact_info.append(f"Email: {data['personal']['Email']}")
        if data['personal']['Phone']:
            contact_info.append(f"Phone: {data['personal']['Phone']}")
        if data['personal']['Location']:
            contact_info.append(f"Location: {data['personal']['Location']}")
        if data['personal']['LinkedIn']:
            contact_info.append(f"LinkedIn: {data['personal']['LinkedIn']}")
        
        formatted_text.append(" | ".join(contact_info) + "\n\n")
        
        # Education
        formatted_text.append("EDUCATION\n")
        formatted_text.append("=" * 40 + "\n")
        for edu in data['education']:
            formatted_text.append(f"{edu['Degree']}\n")
            formatted_text.append(f"{edu['Institution']}\n")
            formatted_text.append(f"{edu['Year']} | {edu['Score']}\n\n")
        
        # Experience
        formatted_text.append("EXPERIENCE\n")
        formatted_text.append("=" * 40 + "\n")
        for exp in data['experience']:
            formatted_text.append(f"{exp['Title']}\n")
            formatted_text.append(f"{exp['Company']} | {exp['Location']}\n")
            formatted_text.append(f"{exp['Duration']}\n")
            formatted_text.append(f"{exp['Description']}\n\n")
        
        # Skills
        formatted_text.append("SKILLS\n")
        formatted_text.append("=" * 40 + "\n")
        for category, skills in data['skills'].items():
            if skills.strip():
                formatted_text.append(f"{category}:\n")
                formatted_text.append(f"{skills}\n\n")
        
        return "".join(formatted_text)

    def view_saved_resumes(self):
        """Open a window to view and manage saved resumes."""
        viewer = tk.Toplevel(self.root)
        viewer.title("Saved Resumes")
        viewer.geometry("800x600")

        # Create main frame
        main_frame = ttk.Frame(viewer)
        main_frame.pack(fill='both', expand=True, padx=10, pady=5)

        # Add title
        title_label = ttk.Label(main_frame, text="Your Saved Resumes", font=('Helvetica', 14, 'bold'))
        title_label.pack(pady=10)

        # Create frame for resume list
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill='both', expand=True, padx=5, pady=5)

        # Add scrollbar
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side='right', fill='y')

        # Create resume list
        resume_list = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, font=('Helvetica', 10))
        resume_list.pack(side='left', fill='both', expand=True)
        scrollbar.config(command=resume_list.yview)

        # Add buttons frame
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=10)

        def refresh_list():
            resume_list.delete(0, tk.END)
            if os.path.exists(self.saved_resumes_dir):
                files = sorted(os.listdir(self.saved_resumes_dir), reverse=True)
                for file in files:
                    if file.endswith('.txt'):
                        resume_list.insert(tk.END, file)

        def view_resume():
            selection = resume_list.curselection()
            if not selection:
                messagebox.showinfo("Info", "Please select a resume to view")
                return
            
            filename = resume_list.get(selection[0])
            file_path = os.path.join(self.saved_resumes_dir, filename)
            
            # Create resume viewer window
            resume_window = tk.Toplevel(viewer)
            resume_window.title(f"Viewing: {filename}")
            resume_window.geometry("700x800")
            
            # Add text widget with scrollbar
            text_frame = ttk.Frame(resume_window)
            text_frame.pack(fill='both', expand=True, padx=10, pady=5)
            
            text_scroll = ttk.Scrollbar(text_frame)
            text_scroll.pack(side='right', fill='y')
            
            text_widget = tk.Text(text_frame, wrap=tk.WORD, yscrollcommand=text_scroll.set)
            text_widget.pack(side='left', fill='both', expand=True)
            text_scroll.config(command=text_widget.yview)
            
            # Load and display resume content
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    content = f.read()
                    text_widget.insert('1.0', content)
                text_widget.config(state='disabled')  # Make read-only
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load resume: {str(e)}")

        def delete_resume():
            selection = resume_list.curselection()
            if not selection:
                messagebox.showinfo("Info", "Please select a resume to delete")
                return
            
            filename = resume_list.get(selection[0])
            if messagebox.askyesno("Confirm Delete", f"Are you sure you want to delete {filename}?"):
                try:
                    os.remove(os.path.join(self.saved_resumes_dir, filename))
                    refresh_list()
                    messagebox.showinfo("Success", "Resume deleted successfully")
                except Exception as e:
                    messagebox.showerror("Error", f"Failed to delete resume: {str(e)}")

        # Add buttons
        ttk.Button(button_frame, text="View Resume", command=view_resume).pack(side='left', padx=5)
        ttk.Button(button_frame, text="Delete Resume", command=delete_resume).pack(side='left', padx=5)
        ttk.Button(button_frame, text="Refresh List", command=refresh_list).pack(side='left', padx=5)

        # Initial population of the list
        refresh_list()

    def match_jd(self):
        """Match resume against a job description."""
        if not hasattr(self, 'resume_text') or not self.resume_text:
            messagebox.showerror("Error", "Please upload a resume first!")
            return
        
        # Create a dialog to get job description
        jd_window = tk.Toplevel(self.root)
        jd_window.title("Enter Job Description")
        jd_window.geometry("600x400")
        
        # Add text area for job description
        jd_text = tk.Text(jd_window, height=15, width=60)
        jd_text.pack(padx=10, pady=10)
        
        def analyze_match():
            job_description = jd_text.get("1.0", tk.END).strip()
            if not job_description:
                messagebox.showerror("Error", "Please enter a job description!")
                return
                
            # Calculate match score
            match_score = self.calculate_match_score(self.resume_text, job_description)
            
            # Show results
            results_window = tk.Toplevel(self.root)
            results_window.title("Job Description Match Results")
            results_window.geometry("800x600")
            
            # Create notebook for tabbed interface
            notebook = ttk.Notebook(results_window)
            notebook.pack(fill='both', expand=True, padx=10, pady=5)
            
            # Summary tab
            summary_frame = ttk.Frame(notebook)
            notebook.add(summary_frame, text='Summary')
            
            # Add match score
            score_label = tk.Label(summary_frame, 
                                 text=f"Overall Match Score: {match_score}%",
                                 font=("Arial", 14, "bold"))
            score_label.pack(pady=20)
            
            # Add detailed analysis
            details_text = tk.Text(summary_frame, height=20, width=70)
            details_text.pack(padx=10, pady=10)
            
            # Add scrollbar
            scrollbar = tk.Scrollbar(summary_frame, command=details_text.yview)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            details_text.config(yscrollcommand=scrollbar.set)
            
            # Insert analysis details
            details = self.get_match_details(self.resume_text, job_description)
            details_text.insert(tk.END, details)
            details_text.config(state='disabled')
            
            jd_window.destroy()
        
        # Add analyze button
        analyze_btn = tk.Button(jd_window, text="Analyze Match", command=analyze_match)
        analyze_btn.pack(pady=10)

    def calculate_match_score(self, resume_text, job_description):
        """Calculate the match score between resume and job description."""
        # Convert texts to lowercase for comparison
        resume_lower = resume_text.lower()
        jd_lower = job_description.lower()
        
        # Extract keywords from job description
        jd_words = set(word.lower() for word in nltk.word_tokenize(jd_lower)
                      if word.isalnum() and word.lower() not in stopwords.words('english'))
        
        # Count matching keywords
        matches = sum(1 for word in jd_words if word in resume_lower)
        
        # Calculate percentage match
        match_percentage = (matches / len(jd_words)) * 100 if jd_words else 0
        return round(match_percentage, 2)

    def get_match_details(self, resume_text, job_description):
        """Get detailed analysis of the match."""
        details = []
        
        # Convert texts to lowercase for comparison
        resume_lower = resume_text.lower()
        jd_lower = job_description.lower()
        
        # Extract keywords from job description
        jd_words = set(word.lower() for word in nltk.word_tokenize(jd_lower)
                      if word.isalnum() and word.lower() not in stopwords.words('english'))
        
        # Find matching and missing keywords
        matching_keywords = [word for word in jd_words if word in resume_lower]
        missing_keywords = [word for word in jd_words if word not in resume_lower]
        
        # Add match statistics
        details.append("Match Analysis:\n")
        details.append(f"Total keywords in job description: {len(jd_words)}")
        details.append(f"Matching keywords found: {len(matching_keywords)}")
        details.append(f"Missing keywords: {len(missing_keywords)}\n")
        
        # Add matching keywords section
        if matching_keywords:
            details.append("\nMatching Keywords:")
            details.append(", ".join(matching_keywords))
        
        # Add missing keywords section with recommendations
        if missing_keywords:
            details.append("\nMissing Keywords (Consider adding these to your resume):")
            details.append(", ".join(missing_keywords))
            
        # Add recommendations
        details.append("\nRecommendations:")
        if len(matching_keywords) < len(jd_words) * 0.7:
            details.append("- Consider updating your resume to include more relevant keywords")
            details.append("- Focus on adding missing technical skills and experience")
            details.append("- Highlight projects or experiences related to the missing keywords")
        else:
            details.append("- Your resume matches well with the job description")
            details.append("- Consider reorganizing content to emphasize matching keywords")
            
        return "\n".join(details)

    def extract_personal_details(self):
        """Extract personal details from resume with improved accuracy."""
        text = self.resume_text
        lines = text.split('\n')
        details = {
            'name': '',
            'email': '',
            'phone': '',
            'location': '',
            'linkedin': ''
        }
        
        # Extract name (usually in all caps at the top)
        for line in lines[:3]:
            if line.strip().isupper() and not any(x in line.lower() for x in ['resume', 'cv']):
                details['name'] = line.strip()
                break
        
        # Extract email (looking for specific patterns including student emails)
        email_patterns = [
            r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b',
            r'[mM]\d{2}[a-zA-Z]+\d{4}@[a-zA-Z.]+\.[a-zA-Z]{2,}'  # College email pattern
        ]
        for pattern in email_patterns:
            email_match = re.search(pattern, text)
            if email_match:
                details['email'] = email_match.group()
                break
        
        # Extract phone (handle international and local formats)
        phone_patterns = [
            r'\b\d{10}\b',
            r'\b(?:\+\d{1,3}[-.]?)?\(?\d{3}\)?[-.]?\d{3}[-.]?\d{4}\b',
            r'\b\d{4}[-. ]?\d{3}[-. ]?\d{3}\b'
        ]
        for pattern in phone_patterns:
            phone_match = re.search(pattern, text)
            if phone_match:
                details['phone'] = phone_match.group()
                break
        
        return details

    def extract_experience(self):
        """Extract experience and internship details with improved accuracy."""
        text = self.resume_text
        experiences = []
        
        # Split text into sections
        sections = text.split('\n')
        in_experience_section = False
        current_exp = None
        current_section = None
        
        # Keywords to identify experience sections
        exp_keywords = ['experience', 'internship', 'work history', 'employment']
        section_end_keywords = ['education', 'skills', 'projects', 'achievements', 'certifications']
        
        # Regular expressions for date patterns
        date_patterns = [
            r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s*(?:\'?\d{2}|\d{4})',
            r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s*\d{4}\s*(?:-|–|to)\s*(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s*\d{4}',
            r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s*\d{4}\s*(?:-|–|to)\s*[Pp]resent',
            r'\d{4}\s*(?:-|–|to)\s*\d{4}',
            r'\d{4}\s*(?:-|–|to)\s*[Pp]resent'
        ]
        
        for i, line in enumerate(sections):
            line = line.strip()
            if not line:
                continue
                
            line_lower = line.lower()
            
            # Check if this line starts a new experience section
            if any(keyword in line_lower for keyword in exp_keywords):
                in_experience_section = True
                current_section = line
                continue
            
            # Check if we're leaving the experience section
            if in_experience_section and any(keyword in line_lower for keyword in section_end_keywords):
                if current_exp:
                    experiences.append(current_exp)
                in_experience_section = False
                current_exp = None
                continue
            
            if in_experience_section:
                # Check if this line contains a date
                has_date = any(re.search(pattern, line) for pattern in date_patterns)
                
                # If we find a date or a line starts with a bullet/dash, it's likely a new entry
                if has_date or line.startswith(('•', '-', '*', '→')):
                    if current_exp:
                        experiences.append(current_exp)
                    current_exp = {
                        'title': '',
                        'company': '',
                        'date': '',
                        'details': [],
                        'type': 'internship' if 'internship' in current_section.lower() else 'experience'
                    }
                    
                    # Extract date if present
                    for pattern in date_patterns:
                        date_match = re.search(pattern, line)
                        if date_match:
                            current_exp['date'] = date_match.group().strip()
                            # Remove the date from the line for further processing
                            line = re.sub(pattern, '', line).strip()
                            break
                    
                    # The remaining text is likely company/title
                    if line:
                        # Try to split company and title if separated by |, -, or similar
                        parts = re.split(r'\s*[|─-]\s*', line)
                        if len(parts) > 1:
                            current_exp['company'] = parts[0].strip()
                            current_exp['title'] = parts[1].strip()
                        else:
                            # If no clear separator, assume it's the title
                            current_exp['title'] = line.strip()
                
                # If line starts with bullet/dash, it's a detail
                elif line.startswith(('•', '-', '*', '→')):
                    if current_exp:
                        detail = line.lstrip('•-*→ \t')
                        if detail:
                            current_exp['details'].append(detail)
                
                # If it's a regular line without bullet/date
                elif line and current_exp:
                    # If title/company is empty, this might be it
                    if not current_exp['title'] and not current_exp['company']:
                        parts = re.split(r'\s*[|─-]\s*', line)
                        if len(parts) > 1:
                            current_exp['company'] = parts[0].strip()
                            current_exp['title'] = parts[1].strip()
                        else:
                            # Check if this line looks like a title/company
                            if not any(char.isdigit() for char in line) and len(line.split()) <= 8:
                                if not current_exp['company']:
                                    current_exp['company'] = line
                                elif not current_exp['title']:
                                    current_exp['title'] = line
                    else:
                        # Add as detail if it seems like one
                        if len(line) > 20 or any(word in line_lower for word in ['developed', 'managed', 'created', 'led', 'implemented']):
                            current_exp['details'].append(line)
        
        # Don't forget to add the last experience
        if current_exp:
            experiences.append(current_exp)
        
        # Post-process experiences
        for exp in experiences:
            # Clean up details
            exp['details'] = [detail for detail in exp['details'] if detail and len(detail.strip()) > 10]
            
            # If no explicit title/company split was found, try to infer it
            if exp['title'] and not exp['company']:
                parts = exp['title'].split(' at ')
                if len(parts) == 2:
                    exp['title'], exp['company'] = parts[0].strip(), parts[1].strip()
            
            # Remove any bullet points or dashes that might have slipped through
            exp['title'] = exp['title'].lstrip('•-*→ \t')
            exp['company'] = exp['company'].lstrip('•-*→ \t')
            
            # Ensure unique details
            exp['details'] = list(dict.fromkeys(exp['details']))
        
        return experiences

    def extract_education(self):
        """Extract education details with improved accuracy."""
        text = self.resume_text
        education = []
        
        # Find education section
        edu_section = ''
        lines = text.split('\n')
        in_edu_section = False
        
        for i, line in enumerate(lines):
            line_lower = line.lower()
            
            # Detect education section start
            if 'education' in line_lower and not in_edu_section:
                in_edu_section = True
                continue
            
            # Detect education section end
            if in_edu_section and any(section in line_lower for section in 
                ['experience', 'projects', 'skills', 'certifications', 'internship']):
                break
            
            if in_edu_section and line.strip():
                edu_section += line + '\n'
        
        # Parse education entries
        if edu_section:
            current_edu = {}
            lines = edu_section.split('\n')
            
            for line in lines:
                if not line.strip():
                    continue
                    
                # Look for degree patterns
                degree_patterns = [
                    r'master of\s+[\w\s]+',
                    r'bachelor of\s+[\w\s]+',
                    r'[mb]\.?tech',
                    r'[mb]\.?[sc]\.?a?',
                    r'class\s+xii',
                    r'class\s+x'
                ]
                
                for pattern in degree_patterns:
                    match = re.search(pattern, line.lower())
                    if match:
                        if current_edu:
                            education.append(current_edu)
                        current_edu = {'degree': line.strip()}
                        break
                
                # Look for percentage/CGPA
                score_patterns = [
                    r'cgpa:?\s*\d+\.?\d*',
                    r'percentage:?\s*\d+\.?\d*%?'
                ]
                for pattern in score_patterns:
                    match = re.search(pattern, line.lower())
                    if match and current_edu:
                        current_edu['score'] = match.group()
                
                # Look for year
                year_match = re.search(r'\b20\d{2}\b', line)
                if year_match and current_edu:
                    current_edu['year'] = year_match.group()
                
                # Look for institution
                if 'school' in line.lower() or 'college' in line.lower() or 'university' in line.lower():
                    if current_edu:
                        current_edu['institution'] = line.strip()
            
            if current_edu:
                education.append(current_edu)
        
        return education

    def extract_skills_categorized(self):
        """Extract and categorize skills with improved accuracy."""
        text = self.resume_text.lower()
        skills = {
            'Technical Skills': [],
            'Soft Skills': [],
            'Software Skills': [],
            'Domain Knowledge': [],
            'Languages': [],
            'Tools & Technologies': []
        }

        # Define comprehensive skill sets
        technical_skills = {
            # HR & Management
            'hr strategy', 'market analysis', 'sales strategy', 'financial accounting',
            'search engine optimization', 'data sampling', 'hr analytics', 'hris',
            'data analysis', 'business intelligence', 'performance management',
            'recruitment', 'talent acquisition', 'employee relations', 'strategic planning',
            'business development', 'stakeholder management', 'risk management',
            'budget management', 'kpi', 'roi', 'market research', 'brand management',
            'campaign management', 'digital marketing', 'content strategy',
            
            # HR Specific
            'employee database management', 'hr processes', 'exit interviews',
            'employee retention', 'recruitment', 'selection process',
            'performance evaluations', 'employee documentation',
            'hr operations', 'data accessibility', 'compliance',
            'employee experience', 'onboarding', 'feedback management'
        }

        software_skills = {
            # Common Software
            'excel', 'powerpoint', 'word', 'powerbi', 'tableau', 'spss',
            'sap', 'workday', 'ats', 'hris', 'microsoft office',
            
            # HR Software
            'peoplesoft', 'workday', 'bamboo hr', 'zenefits', 'namely',
            'oracle hcm', 'kronos', 'ultipro', 'adp workforce now',
            'greenhouse', 'icims', 'lever', 'jobvite', 'taleo'
        }

        soft_skills = {
            # General Soft Skills
            'teamwork', 'problem solving', 'communication', 'leadership',
            'analytical', 'critical thinking', 'time management',
            'project management', 'presentation', 'negotiation',
            'conflict resolution', 'decision making', 'adaptability',
            'student leadership', 'volunteer work', 'avid learner',
            
            # HR Specific Soft Skills
            'employee relations', 'conflict resolution', 'interpersonal skills',
            'organizational skills', 'attention to detail', 'confidentiality',
            'cultural awareness', 'change management', 'consulting'
        }

        tools_tech = {
            'ats', 'hris', 'powerbi', 'tableau', 'analytics tools',
            'recruitment software', 'performance management systems',
            'database management', 'digital systems', 'automated workflows',
            'feedback systems', 'onboarding tools', 'hr automation'
        }

        # Find skills section
        lines = text.split('\n')
        in_skills_section = False
        current_category = None

        # First pass: Extract explicitly mentioned skills
        for line in lines:
            line_lower = line.lower()
            
            # Detect start of skills section
            if 'key skills' in line_lower or 'skills' in line_lower:
                in_skills_section = True
                continue
            
            if in_skills_section:
                # Detect end of skills section
                if any(section in line_lower for section in 
                    ['experience', 'education', 'certifications', 'positions', 'internship']):
                    break
                
                # Detect skill categories
                if 'technical skills' in line_lower:
                    current_category = 'Technical Skills'
                    continue
                elif 'soft skills' in line_lower:
                    current_category = 'Soft Skills'
                    continue
                elif any(x in line_lower for x in ['software', "software's known"]):
                    current_category = 'Software Skills'
                    continue
                
                # Extract skills from line
                if line.strip():
                    # Split by multiple delimiters
                    skills_in_line = re.split(r'[,|│•I]', line.strip())
                    for skill in skills_in_line:
                        skill = skill.strip()
                        if not skill or any(x in skill.lower() for x in ['skills:', 'technical:', 'soft:']):
                            continue
                        
                        # Clean up skill text
                        skill = re.sub(r'^\W+|\W+$', '', skill)  # Remove leading/trailing special chars
                        skill = re.sub(r'\s+', ' ', skill)  # Normalize whitespace
                        skill_lower = skill.lower()
                        
                        # Categorize the skill
                        if current_category:
                            if skill and skill not in skills[current_category]:
                                skills[current_category].append(skill)
                        else:
                            # Auto-categorize based on predefined sets
                            if skill_lower in technical_skills or any(tech in skill_lower for tech in ['strategy', 'analysis', 'management']):
                                if skill not in skills['Technical Skills']:
                                    skills['Technical Skills'].append(skill)
                            elif skill_lower in software_skills or any(sw in skill_lower for sw in ['software', 'system', 'tool']):
                                if skill not in skills['Software Skills']:
                                    skills['Software Skills'].append(skill)
                            elif skill_lower in soft_skills or any(soft in skill_lower for soft in ['communication', 'teamwork', 'leadership']):
                                if skill not in skills['Soft Skills']:
                                    skills['Soft Skills'].append(skill)
                            elif skill_lower in tools_tech:
                                if skill not in skills['Tools & Technologies']:
                                    skills['Tools & Technologies'].append(skill)
                            else:
                                if skill not in skills['Domain Knowledge']:
                                    skills['Domain Knowledge'].append(skill)

        # Second pass: Look for skills in the entire resume
        # This helps catch skills mentioned in experience or other sections
        text_blocks = re.split(r'\n\s*\n', text)  # Split into paragraphs
        for block in text_blocks:
            block_lower = block.lower()
            
            # Look for technical skills
            for skill in technical_skills:
                if skill in block_lower and skill not in [s.lower() for s in skills['Technical Skills']]:
                    skills['Technical Skills'].append(skill.title())
            
            # Look for software skills
            for skill in software_skills:
                if skill in block_lower and skill not in [s.lower() for s in skills['Software Skills']]:
                    skills['Software Skills'].append(skill.title())
            
            # Look for soft skills
            for skill in soft_skills:
                if skill in block_lower and skill not in [s.lower() for s in skills['Soft Skills']]:
                    skills['Soft Skills'].append(skill.title())
            
            # Look for tools and technologies
            for skill in tools_tech:
                if skill in block_lower and skill not in [s.lower() for s in skills['Tools & Technologies']]:
                    skills['Tools & Technologies'].append(skill.title())

        # Clean up and format skills
        for category in skills:
            # Remove duplicates while preserving case
            unique_skills = []
            seen = set()
            for skill in skills[category]:
                if skill.lower() not in seen:
                    seen.add(skill.lower())
                    unique_skills.append(skill)
            skills[category] = sorted(unique_skills)  # Sort alphabetically

        return skills

    def analyze_skills(self):
        """Analyze extracted skills and provide detailed breakdown."""
        skills = self.extract_skills_categorized()
        
        analysis = "SKILLS ANALYSIS\n==============\n\n"
        
        # Analyze each skill category
        for category, skill_list in skills.items():
            analysis += f"{category}:\n{'-' * len(category)}\n"
            if skill_list:
                for skill in skill_list:
                    analysis += f"• {skill}\n"
            else:
                analysis += "No skills found in this category\n"
            analysis += "\n"
        
        # Add skill statistics
        total_skills = sum(len(skills_list) for skills_list in skills.values())
        analysis += f"\nSkill Statistics:\n----------------\n"
        analysis += f"Total Skills: {total_skills}\n"
        for category, skill_list in skills.items():
            percentage = (len(skill_list) / total_skills * 100) if total_skills > 0 else 0
            analysis += f"{category}: {len(skill_list)} ({percentage:.1f}%)\n"
        
        return analysis

    def create_skills_section(self, parent_frame):
        """Create and display skills section in the GUI."""
        skills = self.extract_skills_categorized()
        
        # Create a frame for skills
        skills_frame = ttk.LabelFrame(parent_frame, text="Skills Analysis", padding="10")
        skills_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Create text widget for displaying skills
        text_widget = scrolledtext.ScrolledText(skills_frame, height=20, width=70)
        text_widget.pack(fill='both', expand=True)
        
        # Insert skills analysis
        analysis = self.analyze_skills()
        text_widget.insert('1.0', analysis)
        text_widget.config(state='disabled')  # Make read-only

    def get_ats_recommendations(self):
        """Generate ATS-specific recommendations."""
        recommendations = []
        text = self.resume_text.lower()
        
        # Check for contact information
        if not re.search(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', text):
            recommendations.append("• Add a professional email address")
        
        # Check for phone number
        if not re.search(r'\b(?:\+\d{1,3}[-.]?)?\(?\d{3}\)?[-.]?\d{3}[-.]?\d{4}\b', text):
            recommendations.append("• Include a phone number")
        
        # Check for section headers
        if not any(header in text for header in ['experience', 'education', 'skills']):
            recommendations.append("• Add clear section headers (Experience, Education, Skills)")
        
        # Check for dates
        if not re.search(r'\b(19|20)\d{2}\b', text):
            recommendations.append("• Include dates for work experience and education")
        
        return "\n".join(recommendations) if recommendations else "No major ATS issues found."

    def get_detailed_recommendations(self, personal_details, experiences, education, skills):
        """Generate detailed recommendations based on all sections."""
        recommendations = []
        
        # Personal details recommendations
        if not personal_details.get('linkedin'):
            recommendations.append("• Add your LinkedIn profile URL")
        if not personal_details.get('location'):
            recommendations.append("• Include your location (City, State)")
        
        # Experience recommendations
        if not experiences:
            recommendations.append("• Add detailed work experience section")
        else:
            if len(experiences) < 2:
                recommendations.append("• Consider adding more work experiences")
            if not any('description' in exp and len(exp['description'].split()) > 20 for exp in experiences):
                recommendations.append("• Add more detailed descriptions of your work experiences")
        
        # Education recommendations
        if not education:
            recommendations.append("• Add education section with degrees and institutions")
        
        # Skills recommendations
        tech_skills = skills.get('Technical Skills', [])
        soft_skills = skills.get('Soft Skills', [])
        
        if len(tech_skills) < 5:
            recommendations.append("• Add more technical skills relevant to your field")
        if len(soft_skills) < 3:
            recommendations.append("• Include more soft skills (e.g., leadership, communication)")
        
        return "Recommendations for Improvement:\n" + "\n".join(recommendations)

    def analyze_keyword_density(self):
        """Analyze keyword density in the resume."""
        text = self.resume_text.lower()
        words = word_tokenize(text)
        words = [word for word in words if word.isalnum() and word not in stopwords.words('english')]
        
        # Calculate word frequencies
        word_freq = Counter(words)
        total_words = len(words)
        
        # Get top keywords
        top_keywords = word_freq.most_common(10)
        
        result = "Top Keywords by Frequency:\n"
        for word, count in top_keywords:
            percentage = (count / total_words) * 100
            result += f"• {word}: {count} times ({percentage:.1f}%)\n"
        
        return result

    def optimize_keywords(self):
        """Optimize resume keywords based on industry standards."""
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        
        # Create optimization window
        optim = tk.Toplevel(self.root)
        optim.title("Keyword Optimization")
        optim.geometry("800x600")
        
        # Create notebook for tabs
        notebook = ttk.Notebook(optim)
        notebook.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Create tabs
        current_tab = ttk.Frame(notebook)
        suggestions_tab = ttk.Frame(notebook)
        industry_tab = ttk.Frame(notebook)
        
        notebook.add(current_tab, text='Current Keywords')
        notebook.add(suggestions_tab, text='Suggestions')
        notebook.add(industry_tab, text='Industry Analysis')
        
        # Current Keywords Tab
        current_frame = ttk.Frame(current_tab)
        current_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        current_text = scrolledtext.ScrolledText(current_frame, height=20, width=70)
        current_text.pack(fill='both', expand=True)
        
        # Extract and display current keywords
        skills = self.extract_skills_categorized()
        current_analysis = "Current Keywords Analysis\n=====================\n\n"
        
        for category, keywords in skills.items():
            if keywords:
                current_analysis += f"{category}:\n"
                current_analysis += "\n".join(f"• {keyword}" for keyword in keywords)
                current_analysis += "\n\n"
        
        current_text.insert('1.0', current_analysis)
        current_text.config(state='disabled')
        
        # Suggestions Tab
        suggestions_frame = ttk.Frame(suggestions_tab)
        suggestions_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        suggestions_text = scrolledtext.ScrolledText(suggestions_frame, height=20, width=70)
        suggestions_text.pack(fill='both', expand=True)
        
        # Generate suggestions based on industry standards
        suggestions = "Recommended Keywords\n===================\n\n"
        
        # Add missing common keywords from INDUSTRY_KEYWORDS
        current_keywords = set(k.lower() for keywords in skills.values() for k in keywords)
        for industry, keywords in INDUSTRY_KEYWORDS.items():
            missing = [k for k in keywords if k not in current_keywords]
            if missing:
                suggestions += f"{industry} Keywords to Consider:\n"
                suggestions += "\n".join(f"• {keyword}" for keyword in missing)
                suggestions += "\n\n"
        
        # Add missing soft skills
        missing_soft = [skill for skill in SOFT_SKILLS if skill not in current_keywords]
        if missing_soft:
            suggestions += "Soft Skills to Consider:\n"
            suggestions += "\n".join(f"• {skill}" for skill in missing_soft)
            suggestions += "\n\n"
        
        # Add missing action verbs
        missing_verbs = [verb for verb in ACTION_VERBS if verb not in current_keywords]
        if missing_verbs:
            suggestions += "Action Verbs to Consider:\n"
            suggestions += "\n".join(f"• {verb}" for verb in missing_verbs)
            suggestions += "\n\n"
        
        suggestions_text.insert('1.0', suggestions)
        suggestions_text.config(state='disabled')
        
        # Industry Analysis Tab
        industry_frame = ttk.Frame(industry_tab)
        industry_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        industry_text = scrolledtext.ScrolledText(industry_frame, height=20, width=70)
        industry_text.pack(fill='both', expand=True)
        
        # Analyze industry alignment
        industry_analysis = "Industry Alignment Analysis\n========================\n\n"
        
        for industry, keywords in INDUSTRY_KEYWORDS.items():
            matched = [k for k in keywords if k in current_keywords]
            match_percentage = len(matched) / len(keywords) * 100
            
            industry_analysis += f"{industry} Alignment: {match_percentage:.1f}%\n"
            industry_analysis += "Matched Keywords:\n"
            industry_analysis += "\n".join(f"• {keyword}" for keyword in matched)
            industry_analysis += "\n\n"
        
        industry_text.insert('1.0', industry_analysis)
        industry_text.config(state='disabled')

    def recruiter_analytics(self):
        """Analyze resume from a recruiter's perspective."""
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        
        # Create analytics window
        analytics = tk.Toplevel(self.root)
        analytics.title("Recruiter Analytics")
        analytics.geometry("800x600")
        
        # Create notebook for tabs
        notebook = ttk.Notebook(analytics)
        notebook.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Create tabs
        overview_tab = ttk.Frame(notebook)
        impact_tab = ttk.Frame(notebook)
        readability_tab = ttk.Frame(notebook)
        
        notebook.add(overview_tab, text='Overview')
        notebook.add(impact_tab, text='Impact Analysis')
        notebook.add(readability_tab, text='Readability')
        
        # Overview Tab
        overview_frame = ttk.Frame(overview_tab)
        overview_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        overview_text = scrolledtext.ScrolledText(overview_frame, height=20, width=70)
        overview_text.pack(fill='both', expand=True)
        
        # Generate overview analysis
        overview = "Resume Overview Analysis\n=====================\n\n"
        
        # Basic statistics
        words = self.resume_text.split()
        sentences = [s.strip() for s in self.resume_text.split('.') if s.strip()]
        bullet_points = sum(1 for line in self.resume_text.split('\n') if line.strip().startswith(('•', '-', '*')))
        
        overview += f"Document Statistics:\n------------------\n"
        overview += f"• Word Count: {len(words)}\n"
        overview += f"• Sentence Count: {len(sentences)}\n"
        overview += f"• Average Sentence Length: {len(words)/len(sentences):.1f} words\n"
        overview += f"• Bullet Points: {bullet_points}\n\n"
        
        # Section analysis
        sections = {
            'Contact Information': any(x in self.resume_text.lower() for x in ['email', 'phone', 'address']),
            'Professional Summary': any(x in self.resume_text.lower() for x in ['summary', 'objective', 'profile']),
            'Work Experience': any(x in self.resume_text.lower() for x in ['experience', 'work history']),
            'Education': any(x in self.resume_text.lower() for x in ['education', 'academic']),
            'Skills': any(x in self.resume_text.lower() for x in ['skills', 'competencies'])
        }
        
        overview += f"Section Coverage:\n----------------\n"
        for section, present in sections.items():
            overview += f"• {section}: {'✓' if present else '✗'}\n"
        
        overview_text.insert('1.0', overview)
        overview_text.config(state='disabled')
        
        # Impact Analysis Tab
        impact_frame = ttk.Frame(impact_tab)
        impact_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        impact_text = scrolledtext.ScrolledText(impact_frame, height=20, width=70)
        impact_text.pack(fill='both', expand=True)
        
        # Analyze impact words and phrases
        impact = "Impact Analysis\n==============\n\n"
        
        # Check for action verbs
        action_verbs_used = [verb for verb in ACTION_VERBS if verb in self.resume_text.lower()]
        impact += f"Action Verbs Used ({len(action_verbs_used)}):\n"
        impact += "\n".join(f"• {verb}" for verb in action_verbs_used)
        impact += "\n\n"
        
        # Check for quantifiable achievements
        numbers = re.findall(r'\d+(?:\.\d+)?%?', self.resume_text)
        impact += f"Quantifiable Metrics ({len(numbers)}):\n"
        for number in numbers[:10]:  # Show first 10 numbers
            context = re.findall(r'[^.]*' + number + r'[^.]*\.?', self.resume_text)
            if context:
                impact += f"• ...{context[0].strip()}...\n"
        
        impact_text.insert('1.0', impact)
        impact_text.config(state='disabled')
        
        # Readability Tab
        readability_frame = ttk.Frame(readability_tab)
        readability_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        readability_text = scrolledtext.ScrolledText(readability_frame, height=20, width=70)
        readability_text.pack(fill='both', expand=True)
        
        # Analyze readability
        readability = "Readability Analysis\n===================\n\n"
        
        # Length analysis
        if len(words) < 300:
            readability += "❌ Resume is too short (less than 300 words)\n"
        elif len(words) > 700:
            readability += "⚠️ Resume might be too long (over 700 words)\n"
        else:
            readability += "✓ Resume length is good\n"
        
        # Sentence length analysis
        avg_sentence_length = len(words)/len(sentences)
        if avg_sentence_length > 25:
            readability += "❌ Sentences are too long (average > 25 words)\n"
        elif avg_sentence_length < 10:
            readability += "⚠️ Sentences might be too short (average < 10 words)\n"
        else:
            readability += "✓ Sentence length is appropriate\n"
        
        # Bullet point analysis
        if bullet_points < 5:
            readability += "❌ Too few bullet points (less than 5)\n"
        elif bullet_points > 30:
            readability += "⚠️ Too many bullet points (over 30)\n"
        else:
            readability += "✓ Good use of bullet points\n"
        
        # Format consistency
        inconsistencies = []
        if any(line.isupper() and len(line) > 3 for line in self.resume_text.split('\n')):
            if not all(line.isupper() for line in self.resume_text.split('\n') if line.strip() and len(line) > 3):
                inconsistencies.append("Inconsistent use of uppercase text")
        
        if inconsistencies:
            readability += "\nFormat Inconsistencies:\n"
            readability += "\n".join(f"• {issue}" for issue in inconsistencies)
        else:
            readability += "\n✓ Format appears consistent"
        
        readability_text.insert('1.0', readability)
        readability_text.config(state='disabled')

    def translate_resume(self):
        """Translate resume to different languages."""
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
        
        # Create translation window
        trans = tk.Toplevel(self.root)
        trans.title("Resume Translation")
        trans.geometry("800x600")
        
        # Create main frame
        main_frame = ttk.Frame(trans)
        main_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Add language selection
        lang_frame = ttk.LabelFrame(main_frame, text="Select Target Language")
        lang_frame.pack(fill='x', padx=5, pady=5)
        
        languages = {
            'es': 'Spanish',
            'fr': 'French',
            'de': 'German',
            'it': 'Italian',
            'pt': 'Portuguese',
            'nl': 'Dutch',
            'ru': 'Russian',
            'zh': 'Chinese',
            'ja': 'Japanese',
            'ko': 'Korean'
        }
        
        lang_var = tk.StringVar(value='es')
        
        # Create grid of language options
        row = 0
        col = 0
        for code, name in languages.items():
            ttk.Radiobutton(lang_frame, text=name, value=code, variable=lang_var).grid(
                row=row, column=col, padx=5, pady=5, sticky='w'
            )
            col += 1
            if col > 2:  # 3 columns
                col = 0
                row += 1
        
        # Add preview frame
        preview_frame = ttk.LabelFrame(main_frame, text="Translation Preview")
        preview_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Add text widgets for original and translated text
        text_frame = ttk.Frame(preview_frame)
        text_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Original text
        original_frame = ttk.LabelFrame(text_frame, text="Original Text")
        original_frame.pack(side='left', fill='both', expand=True, padx=5)
        
        original_text = scrolledtext.ScrolledText(original_frame, height=15, width=40)
        original_text.pack(fill='both', expand=True, padx=5, pady=5)
        original_text.insert('1.0', self.resume_text)
        original_text.config(state='disabled')
        
        # Translated text
        translated_frame = ttk.LabelFrame(text_frame, text="Translated Text")
        translated_frame.pack(side='right', fill='both', expand=True, padx=5)
        
        translated_text = scrolledtext.ScrolledText(translated_frame, height=15, width=40)
        translated_text.pack(fill='both', expand=True, padx=5, pady=5)
        
        def translate():
            try:
                # For now, just show a message since we don't have actual translation API
                translated_text.delete('1.0', tk.END)
                translated_text.insert('1.0', 
                    f"Translation to {languages[lang_var.get()]} would appear here.\n\n" +
                    "Note: To implement actual translation, you would need to:\n" +
                    "1. Set up a translation API (e.g., Google Cloud Translation)\n" +
                    "2. Handle API authentication\n" +
                    "3. Process the text in chunks if needed\n" +
                    "4. Handle formatting preservation"
                )
                
                messagebox.showinfo("Info", 
                    "This is a demo version.\n" +
                    "To enable actual translation, please set up a translation API."
                )
            except Exception as e:
                messagebox.showerror("Error", f"Translation failed: {str(e)}")
        
        def save_translation():
            try:
                translated = translated_text.get('1.0', tk.END).strip()
                if not translated:
                    messagebox.showinfo("Info", "Please translate the resume first")
                    return
                
                file_path = filedialog.asksaveasfilename(
                    defaultextension=".txt",
                    filetypes=[("Text files", "*.txt")],
                    initialfile=f"resume_{languages[lang_var.get()].lower()}.txt"
                )
                
                if file_path:
                    with open(file_path, 'w', encoding='utf-8') as f:
                        f.write(translated)
                    messagebox.showinfo("Success", f"Translation saved to:\n{file_path}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save translation: {str(e)}")
        
        # Add buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=10)
        
        ttk.Button(button_frame, text="Translate", command=translate).pack(side='left', padx=5)
        ttk.Button(button_frame, text="Save Translation", command=save_translation).pack(side='left', padx=5)

    def format_resume(self, data):
        """Format and save resume with selected template."""
        try:
            # Generate formatted text
            formatted_text = self.format_resume_for_preview(data)
            
            # Create filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"resume_{timestamp}.txt"
            filepath = os.path.join(self.saved_resumes_dir, filename)
            
            # Save the file
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write(formatted_text)
            
            # Show success message with options
            if messagebox.askyesno("Success", 
                                 f"Resume saved successfully as:\n{filename}\n\nWould you like to view it?"):
                self.show_resume_preview(filepath)
            
            return True
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save resume: {str(e)}")
            return False

    def generate_resume(self):
        """Generate and save resume from builder data."""
        resume_data = self.collect_resume_data()
        is_valid, message = self.validate_resume_data(resume_data)
        
        if not is_valid:
            messagebox.showerror("Validation Error", message)
            return
        
        if messagebox.askyesno("Confirm Save", "Do you want to save this resume?"):
            try:
                if self.format_resume(resume_data):
                    messagebox.showinfo("Success", "Resume saved successfully!")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save resume: {str(e)}")

    def collect_resume_data(self):
        """Collect all resume data from the builder form."""
        data = {
            'personal': {},
            'education': [],
            'experience': [],
            'skills': {},
            'template': 'professional',  # Default template
            'color_scheme': 'blue'       # Default color scheme
        }
        return data

    def validate_resume_data(self, data):
        """Validate the resume data before saving."""
        # Check required fields
        if not data['personal']:
            return False, "Please fill in personal information"
        
        # Check if at least one education entry exists
        if not data['education']:
            return False, "Please add at least one education entry"
        
        # Check if at least one skill exists
        if not any(data['skills'].values()):
            return False, "Please add at least one skill"
        
        return True, "Validation successful"

    def show_resume_preview(self, filepath):
        """Show preview of the saved resume."""
        preview_window = tk.Toplevel(self.root)
        preview_window.title("Resume Preview")
        preview_window.geometry("800x600")
        
        # Create text widget with scrollbar
        text_frame = ttk.Frame(preview_window)
        text_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        scrollbar = ttk.Scrollbar(text_frame)
        scrollbar.pack(side='right', fill='y')
        
        text_widget = tk.Text(text_frame, wrap=tk.WORD, yscrollcommand=scrollbar.set)
        text_widget.pack(side='left', fill='both', expand=True)
        scrollbar.config(command=text_widget.yview)
        
        # Read and display the content
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                content = f.read()
                text_widget.insert('1.0', content)
            text_widget.config(state='disabled')  # Make read-only
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load resume: {str(e)}")
            preview_window.destroy()
            return
        
        # Add buttons
        button_frame = ttk.Frame(preview_window)
        button_frame.pack(fill='x', pady=10, padx=10)
        
        ttk.Button(button_frame, 
                  text="Open in Default Editor",
                  command=lambda: os.startfile(filepath),
                  style='Custom.TButton').pack(side='left', padx=5)
        
        ttk.Button(button_frame,
                  text="Open Containing Folder",
                  command=lambda: self.open_saved_resumes_directory(),
                  style='Custom.TButton').pack(side='left', padx=5)

    def open_saved_resumes_directory(self):
        """Open the saved resumes directory in file explorer."""
        try:
            os.startfile(self.saved_resumes_dir)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open directory: {str(e)}")

    def show_section_feedback(self):
        """Show detailed feedback for each resume section."""
        if not self.resume_text:
            messagebox.showinfo("Info", "Please upload a resume first")
            return
            
        # Create feedback window
        feedback = tk.Toplevel(self.root)
        feedback.title("Section-wise Feedback")
        feedback.geometry("800x600")
        
        # Create notebook for sections
        notebook = ttk.Notebook(feedback)
        notebook.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Create tabs for each section
        sections = {
            'Personal Info': ttk.Frame(notebook),
            'Profile Summary': ttk.Frame(notebook),
            'Education': ttk.Frame(notebook),
            'Experience': ttk.Frame(notebook),
            'Skills': ttk.Frame(notebook)
        }
        
        for name, tab in sections.items():
            notebook.add(tab, text=name)
        
        # Get section data
        personal_details = self.extract_personal_details()
        education_details = self.extract_education()
        experience_details = self.extract_experience()
        skills_details = self.extract_skills_categorized()
        
        # Personal Info Feedback
        personal_feedback = """Section Analysis: Personal Information
==================================

"""
        if personal_details.get('name'):
            personal_feedback += "✓ Name is present\n"
        else:
            personal_feedback += "❌ Name is missing\n"
            
        if personal_details.get('email'):
            personal_feedback += "✓ Email is present\n"
        else:
            personal_feedback += "❌ Email is missing\n"
            
        if personal_details.get('phone'):
            personal_feedback += "✓ Phone number is present\n"
        else:
            personal_feedback += "❌ Phone number is missing\n"
            
        self.create_text_widget(sections['Personal Info'], "Personal Information Analysis", personal_feedback)
        
        # Profile Summary Feedback
        summary = self.extract_profile_summary()
        summary_feedback = """Section Analysis: Profile Summary
=================================

"""
        if summary != "No profile summary found":
            words = len(summary.split())
            summary_feedback += f"✓ Profile summary is present ({words} words)\n"
            if words < 50:
                summary_feedback += "⚠️ Summary might be too short (recommended: 50-200 words)\n"
            elif words > 200:
                summary_feedback += "⚠️ Summary might be too long (recommended: 50-200 words)\n"
            else:
                summary_feedback += "✓ Summary length is good\n"
        else:
            summary_feedback += "❌ No profile summary found\n"
            summary_feedback += "⚠️ A strong profile summary can improve your resume\n"
            
        self.create_text_widget(sections['Profile Summary'], "Profile Summary Analysis", summary_feedback)
        
        # Education Feedback
        education_feedback = """Section Analysis: Education
============================

"""
        if education_details:
            education_feedback += f"✓ Found {len(education_details)} education entries\n\n"
            for edu in education_details:
                education_feedback += "Entry Analysis:\n"
                education_feedback += "-" * 20 + "\n"
                if edu.get('degree'):
                    education_feedback += "✓ Degree is specified\n"
                else:
                    education_feedback += "❌ Degree is missing\n"
                    
                if edu.get('institution'):
                    education_feedback += "✓ Institution is specified\n"
                else:
                    education_feedback += "❌ Institution is missing\n"
                    
                if edu.get('year'):
                    education_feedback += "✓ Year is specified\n"
                else:
                    education_feedback += "❌ Year is missing\n"
                    
                education_feedback += "\n"
        else:
            education_feedback += "❌ No education details found\n"
            education_feedback += "⚠️ Education section is crucial for your resume\n"
            
        self.create_text_widget(sections['Education'], "Education Analysis", education_feedback)
        
        # Experience Feedback
        experience_feedback = """Section Analysis: Experience
=============================

"""
        if experience_details:
            experience_feedback += f"✓ Found {len(experience_details)} experience entries\n\n"
            for exp in experience_details:
                experience_feedback += "Entry Analysis:\n"
                experience_feedback += "-" * 20 + "\n"
                if exp.get('title'):
                    experience_feedback += "✓ Job title is specified\n"
                else:
                    experience_feedback += "❌ Job title is missing\n"
                    
                if exp.get('company'):
                    experience_feedback += "✓ Company name is specified\n"
                else:
                    experience_feedback += "❌ Company name is missing\n"
                    
                if exp.get('date'):
                    experience_feedback += "✓ Duration is specified\n"
                else:
                    experience_feedback += "❌ Duration is missing\n"
                    
                details = exp.get('details', [])
                if details:
                    experience_feedback += f"✓ Found {len(details)} responsibility/achievement points\n"
                    if len(details) < 3:
                        experience_feedback += "⚠️ Consider adding more details (recommended: 3-6 points)\n"
                else:
                    experience_feedback += "❌ No responsibilities or achievements listed\n"
                    
                experience_feedback += "\n"
        else:
            experience_feedback += "❌ No experience details found\n"
            experience_feedback += "⚠️ Experience section is crucial for your resume\n"
            
        self.create_text_widget(sections['Experience'], "Experience Analysis", experience_feedback)
        
        # Skills Feedback
        skills_feedback = """Section Analysis: Skills
========================

"""
        if skills_details:
            total_skills = sum(len(skills) for skills in skills_details.values())
            skills_feedback += f"✓ Found {total_skills} total skills\n\n"
            
            for category, skills in skills_details.items():
                if skills:
                    skills_feedback += f"{category}:\n"
                    skills_feedback += "-" * len(category) + "\n"
                    skills_feedback += f"✓ Found {len(skills)} skills\n"
                    if len(skills) < 3:
                        skills_feedback += f"⚠️ Consider adding more {category.lower()}\n"
                    skills_feedback += "\n"
                else:
                    skills_feedback += f"❌ No {category.lower()} found\n\n"
        else:
            skills_feedback += "❌ No skills section found\n"
            skills_feedback += "⚠️ Skills section is crucial for your resume\n"
            
        self.create_text_widget(sections['Skills'], "Skills Analysis", skills_feedback)

if __name__ == "__main__":
    app = ResumeAnalyzer()
    app.root.mainloop()