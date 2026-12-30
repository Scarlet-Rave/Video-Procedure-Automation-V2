# Video Procedure Automation V2

**This application converts instructional videos into PowerPoint procedures in English and Malay.**

Upload a video and select one of two slide designs. TwelveLabs, an online AI service, analyses the video and writes each step in both languages, with start and end times. The application then adds the steps to the slides and prepares the file for download.

I developed this project during my internship. Its previous name was Video-to-SOW.

This is the second of three versions. [V1](https://github.com/Scarlet-Rave/Video-Procedure-Automation-V1) supported Malay only, and [V3](https://github.com/Scarlet-Rave/Video-Procedure-Automation-V3) added a dashboard.

## Screenshots

The screenshots use sample data instead of real AI results. This repository provides the source code only. The application is not hosted for public use.

![The V2 application after processing a sample video](docs/screenshots/app.png)

![A PowerPoint slide created by the application](docs/screenshots/generated-slide.png)

## Getting started

**Requirements:** Python and a [TwelveLabs](https://www.twelvelabs.io/) API key.

1. Download the project and install the required packages:

   ```bash
   git clone https://github.com/Scarlet-Rave/Video-Procedure-Automation-V2.git
   cd Video-Procedure-Automation-V2
   pip install -r requirements.txt
   ```

2. Create a file called `.env` and add your API key. Do not upload this file to GitHub.

   ```text
   TWELVE_API_KEY=your_api_key_here
   ```

3. Start the application:

   ```bash
   streamlit run app.py
   ```

## Important notes

- Videos are sent to TwelveLabs for processing. Only use videos that you have permission to share.
- Each video can be up to 200 MB and 1 hour long, with a resolution of at least 360p.
- The AI may miss steps or describe them incorrectly. Review the result before you use it.
- The steps cannot be edited in the application. Please edit them in the completed PowerPoint file.
- This version is for testing only. It does not verify the security certificate (`verify=False`) when it connects to TwelveLabs.
- The slide templates are sample designs. You can replace them with your own.

## Project structure

| Section | File Location |
| --- | --- |
| Page text and buttons | The top of `app.py` |
| Instructions given to the AI | `ask_for_steps_bilingual` in `app.py` |
| How the slides are completed | `fill_pptx` in `app.py` |
| Slide designs and their previews | `Templates/` |

When you edit a template, keep the shape names that start with `SECTION:Step`. The application uses these names to place the text correctly.

**Built with:** Python, Streamlit, TwelveLabs, python-docx and python-pptx.
