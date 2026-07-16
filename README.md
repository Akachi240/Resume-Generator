# Resume Generator

Generate a professional DOCX resume programmatically using Node.js and the `docx` library.

## Overview

This project generates a beautifully formatted resume for **Chukwuma Akachi Blessing** as a Word document (.docx) with professional styling, including:

- Light blue shaded section headings
- Two-column bullet layouts
- Role and date alignments
- Proper typography and spacing
- Contact information with icons

## Installation

```bash
npm install
```

## Usage

Generate the resume:

```bash
npm start
```

or

```bash
npm run build
```

This will create `Chukwuma_Akachi_Blessing_Resume.docx` in the project root.

## Contents

The resume includes:

- **Professional Summary** - Overview of skills and achievements
- **Core Competencies** - Two-column layout of key skills
- **Education & Scholarships** - Academic credentials and programs
- **Leadership & Professional Experience** - Work history and roles
- **Technical Projects** - Notable projects and initiatives
- **Languages** - Language proficiencies

## Dependencies

- **docx** (^8.12.0) - For creating Word documents

## Customization

Edit `generate-resume.js` to modify:

- Personal information (name, phone, email, links)
- Section content and bullet points
- Colors (SHADE variable for heading background)
- Formatting and spacing

## Output

The generated file is a professional-grade Word document ready for printing or digital distribution.
