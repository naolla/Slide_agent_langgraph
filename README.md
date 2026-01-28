# AI-Powered Slide Generation Tool

This project provides a Python-based tool for generating and manipulating Microsoft PowerPoint (PPTX) files using AI. It's designed to be used with LangGraph to allow large language models to create, read, and edit slides.

## Installation

This project uses [uv](https://github.com/astral-sh/uv) as its package manager.

## Setup

1. **Install dependencies**

   ```bash
   uv sync

2. **Environment variables**

    Use .env to

    Add your OpenAI API key:

    ```
    OPENAI_API_KEY="your_openai_api_key"
    ```


3. **Usage**

    To run the project, navigate to the backend app folder and start the application:

    ```
    cd apps/backend/app
    python -m uv run main.py
    ```
