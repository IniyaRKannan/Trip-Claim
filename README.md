# Trip-Claim
I built a web app to simplify business trip expense claims. Users can upload up to 10 receipt photos, which are automatically cropped in the browser, analyzed with the Gemini API to extract the date, amount, and category, organized into separate categorized PDFs along with a summary sheet, and emailed in one step.
# TripClaim

A lightweight web app to simplify business trip expense claims. Users can upload up to 10 receipt photos, which are automatically cropped in the browser, analyzed with the Gemini API to extract the date, vendor, amount, and category, organized into separate categorized PDFs along with a summary sheet, and emailed in one step.

## How It Works
1. **Frontend (`index.html`, `style.css`):** Handles image uploads (up to 10 receipts), auto-cropping and compression in the browser using OpenCV.js and jscanify, and sends the images to the backend.
2. **Backend (`Code.gs`):** Runs on Google Apps Script, calls the Gemini API (`gemini-3.1-flash-lite`) to extract structured receipt details, groups them by Date and Category, generates tight-margin PDFs + a summary PDF via Google Docs, emails them using `MailApp`, and cleans up temporary Drive files.

## Setup
1. Deploy `Code.gs` as a Web App in **Google Apps Script**.
2. Add your API key under **Project Settings → Script Properties** as `GEMINI_API_KEY`.
3. Copy your deployed `/exec` URL and paste it into `SCRIPT_URL` inside `index.html`.
4. Open `index.html` in a browser (or host it on Netlify / GitHub Pages).
