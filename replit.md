# Overview

This is a batch processing tool that generates unique 3-4 letter shortnames for colors listed in Excel files using Google's Gemini AI. The application reads Excel files from a source folder, generates shortnames for colors that don't already have them, and outputs processed files while moving originals to an archive folder.

**Current Status**: Fully functional and ready to use. The Excel file "Colours REX_1763086588554.xlsx" is in the source folder ready for processing.

# User Preferences

Preferred communication style: Simple, everyday language.

# Recent Changes

**2024-11-14**: Initial implementation completed
- Created `process_colours.py` - main batch processing script
- Set up three-folder workflow: source/ → output/ + processed/
- Integrated Gemini AI (gemini-2.5-flash model) for shortname generation
- Implemented duplicate prevention using in-memory set tracking
- Added retry logic (5 attempts) for failed generations
- Secured API key using Replit Secrets Manager (GEMINI_API_KEY)
- Created demo workflow for monitoring
- Added comprehensive documentation in README.md

# System Architecture

## Application Flow

**Problem**: Need to generate consistent, unique, and memorable shortnames for color records in bulk Excel files.

**Solution**: Batch processing pipeline with three-stage folder structure (source → output + processed archive).

The application follows a linear batch processing pattern:
1. Read Excel files from `source/` folder
2. Extract existing shortnames to prevent duplicates
3. Use Gemini AI API to generate shortnames for missing entries
4. Write processed files to `output/` folder
5. Archive original files to `processed/` folder

**Rationale**: This folder-based workflow provides clear separation of concerns and makes the processing state visible through the file system itself.

## AI Integration

**Problem**: Need intelligent, context-aware shortname generation that considers color semantics.

**Solution**: Google Gemini AI (gemini-2.5-flash model) via google-generativeai SDK.

The system uses prompt engineering to enforce constraints:
- 3-4 letter length requirement
- ALL CAPS format
- Uniqueness checking against existing shortnames
- Retry mechanism (max 5 attempts) for handling duplicate generations

**Rationale**: Gemini provides natural language understanding of color names to generate meaningful abbreviations, superior to simple algorithmic truncation.

## Data Processing

**Problem**: Need to read, modify, and write Excel files while preserving formatting and structure.

**Solution**: openpyxl library for Excel file manipulation.

The application:
- Locates the `name` column containing color names
- Finds or creates a `short_name` column
- Preserves all existing data and formatting
- Only modifies empty shortname cells

**Rationale**: openpyxl provides robust Excel handling without requiring Microsoft Excel installation, making the solution portable.

## State Management

**Problem**: Prevent duplicate shortnames both within a file and across processing runs.

**Solution**: In-memory set-based tracking of existing shortnames per file.

The system:
- Scans existing shortnames at file load time
- Maintains a set of used shortnames during processing
- Passes this context to the AI for each generation request
- Updates the set as new shortnames are generated

**Alternatives Considered**: Persistent database tracking across files was considered but rejected to keep the tool simple and stateless.

**Pros**: Simple, no external dependencies, fresh start per file
**Cons**: Cannot prevent duplicates across different Excel files

## Configuration Management

**Problem**: Secure API key storage without hardcoding credentials.

**Solution**: Environment variable-based configuration with fallback chain.

Priority order:
1. Replit Secrets (production)
2. `.env` file (local development)
3. System environment variables

The `.env.example` file provides a template without exposing actual credentials.

**Rationale**: Environment variables are industry standard for secrets management and work across deployment environments.

# External Dependencies

## AI Service

- **Google Gemini AI API** (gemini-2.5-flash model)
  - Purpose: Natural language-based shortname generation
  - Authentication: API key via `GEMINI_API_KEY` environment variable
  - Obtain key from: https://ai.google.dev/
  - Used through `google-generativeai` Python SDK

## Python Libraries

- **openpyxl**: Excel file reading/writing (.xlsx format)
- **google-generativeai**: Official Google Gemini AI SDK

## File System Structure

The application expects and maintains three directories:
- `source/`: Input Excel files to be processed
- `output/`: Generated files with completed shortnames
- `processed/`: Archive of original source files after processing

## Environment Variables

- `GEMINI_API_KEY` (required): Authentication token for Gemini AI API