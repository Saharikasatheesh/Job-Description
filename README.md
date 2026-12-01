# Automated Job Description Generator

## Project Overview
The Automated Job Description Generator is a web-based application built using **Python, Streamlit, and Ollama LLM** to automate the creation of job descriptions for multiple job roles.

Users can upload an Excel file containing job roles, required years of experience, and relevant skills. The application processes the input and uses an LLM to generate customized, structured job descriptions for each role.

All generated job descriptions are compiled into a single ZIP file, making them easy to download and use.

## How It Works
1. **Excel Upload:** Upload an Excel file containing job roles, experience requirements, and required skills.
2. **Data Processing:** The application reads and processes the Excel data.
3. **LLM Integration:** Ollama generates a customized job description for each role based on the provided requirements.
4. **Bulk Generation:** Job descriptions are generated for all the roles included in the uploaded Excel file.
5. **ZIP Download:** All generated job descriptions are packaged into a single ZIP file for easy downloading.

## Technologies Used
- Python
- Streamlit
- Ollama (LLM Integration)
- Pandas
- Excel Processing

## LLM Integration
The application currently uses **Ollama** for local LLM-based job description generation. Since generation happens through the locally running model, processing time may vary depending on the model and system resources, particularly when generating multiple job descriptions.

The application can also be integrated with **Google Vertex AI** as an alternative LLM provider. However, Vertex AI usage may incur API costs depending on the selected model and usage.

## Key Features
- Excel-based bulk job input
- Automated job description generation
- LLM-powered content generation
- Customised descriptions based on role, experience, and skills
- Downloadable ZIP containing all generated job descriptions

## Project Objective
To simplify and automate the job description creation process, reduce repetitive manual effort, and generate consistent, role-specific job descriptions using Generative AI.
