# Classic Resume Builder

A browser-based resume builder that follows the uploaded reference's traditional single-column style:
- Centered name and contact details
- Compact uppercase section headings with thin horizontal rules
- Dense, clean education and experience entries
- Simple bullet lists for projects, achievements and certifications
- Editable section headings and ordering
- Custom sections with user-entered content
- Font family, font size and color controls
- Adjustable spacing after section headings and content, and between resume entries
- Optional technology-stack labels for projects
- Website addresses in the resume preview and PDF/DOCX exports are blue and clickable

## Requirements
- Node.js 18.18+ (Node.js 20 LTS recommended)
- npm

## Run in VS Code
1. Extract the ZIP.
2. Open the extracted `classic-resume-builder` folder in VS Code.
3. Open Terminal → New Terminal.
4. Run:

   ```bash
   npm install
   npm run dev
   ```

5. Open the local URL printed by Vite (usually `http://localhost:5173`).

## Export
Use the buttons at the top right:
- **Download PDF** creates an A4 PDF.
- **Download DOCX** creates an editable Microsoft Word document.

The app runs locally in your browser. Resume data is not uploaded to a server. Refreshing the page resets the editor to the sample content; use the downloads to keep your resume.

## Customize
Use the **Design** tab to adjust the font family, body font size, text colors, and spacing after section headings/content or between entries. In **Sections**, rename headings, move sections up or down, remove or restore built-in sections, and add custom sections with one item per line. The preview and PDF/DOCX exports follow the selected headings and order. The personal name/contact header stays at the top.

Edit `src/main.jsx` to change the starter content. Edit `src/styles.css` to adjust the on-screen preview.

## Notes
- This is a starter application, not a hosted service.
- The live preview is an approximate on-screen representation; PDF and DOCX are independently generated for reliable file export.
- For best results, keep bullet descriptions concise. Long resumes may flow onto additional pages.
