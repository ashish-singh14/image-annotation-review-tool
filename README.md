# Image Annotation Review Tool

A web-based tool for reviewing and comparing image annotations from Excel files.

## Features

- Upload Excel files with embedded images
- 5-panel image comparison layout
- Zoom and pan functionality on all images
- Navigation through annotation rows
- Display of keypoint data and worker metrics

## Usage

1. Open the app in a web browser
2. Upload your Excel file with embedded images
3. Navigate through rows using Previous/Next buttons
4. Zoom and pan images for detailed review
5. View annotation metrics in the Row Information section

## File Structure

- `index.html` - Main application interface
- `script.js` - Application logic and Excel processing
- `styles.css` - Styling and layout
- `README.md` - This documentation

## Deployment

This is a static web application that can be hosted on any static hosting service:

- Netlify (recommended)
- Vercel
- GitHub Pages
- Surge.sh

Simply upload the HTML, CSS, and JS files to your chosen hosting platform.

## Browser Requirements

- Modern web browser with JavaScript enabled
- Support for File API and Canvas (all modern browsers)
- No server-side requirements

## Excel File Format

Expected format:
- Row 1: Legend (ignored)
- Row 2: Headers (Original Image, Initial Annotated, Worker 1, Worker 2, Comparison, etc.)
- Row 3+: Data with embedded images and annotation metrics