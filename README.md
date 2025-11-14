# Excel Colour Shortname Generator

This project processes Excel files containing colour records and generates unique 3-4 letter shortnames using Gemini AI.

## Features

- Reads Excel files from the `source` folder
- Generates unique 3-4 letter shortnames in ALL CAPS using Gemini AI
- Prevents duplicate shortnames by tracking existing ones
- Creates processed output files in the `output` folder
- Moves original files to the `processed` folder after completion

## Setup

1. Install dependencies (already installed in this project):
   - openpyxl
   - google-generativeai

2. Set up your Gemini API key:
   - The API key is securely stored in Replit Secrets as `GEMINI_API_KEY`
   - Get your API key from: https://ai.google.dev/
   - For local development: Copy `.env.example` to `.env` and add your key
   - **IMPORTANT**: Never commit `.env` to version control

## Usage

1. Place your Excel file(s) in the `source` folder
2. Run the processing script:
   ```bash
   python process_colours.py
   ```
3. Find the processed files in the `output` folder
4. Original files will be moved to the `processed` folder

## Folder Structure

- `source/` - Place Excel files here for processing
- `output/` - Processed files with generated shortnames are saved here
- `processed/` - Original source files are moved here after processing

## Excel File Format

The Excel file should contain:
- A column named `name` with the colour names
- A column named `short_name` (will be created if it doesn't exist)

## How It Works

1. The script scans the `source` folder for Excel files
2. For each file, it reads the existing shortnames to prevent duplicates
3. For each colour without a shortname, it uses Gemini AI to generate a unique 3-4 letter code
4. The AI is provided with the list of existing shortnames to ensure uniqueness
5. Processed files are saved with a timestamp in the `output` folder
6. Source files are moved to `processed` folder to prevent reprocessing

## Notes

- Processing 400+ colours may take several minutes due to AI generation time
- Failed generations are marked as "ERROR" in the output file
- The script includes retry logic (5 attempts per colour) for robustness
