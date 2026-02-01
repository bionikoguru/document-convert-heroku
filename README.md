# Document Converter - Heroku Deployment Package

## What's Included

This package contains everything needed to deploy your Document Converter to Heroku:

- **app.py** - Your Flask application with document conversion functionality
- **requirements.txt** - Python dependencies (Flask, gunicorn, PyPDF2, python-docx, etc.)
- **Procfile** - Tells Heroku how to run your app
- **runtime.txt** - Specifies Python 3.11.9
- **.gitignore** - Files to exclude from Git

## Features

Your Document Converter includes:
- Support for 6 document formats (DOCX, PDF, XLSX, PPTX, MD, TXT)
- LLM-optimized markdown output
- File accumulation (upload multiple files before converting)
- Memory limit tracking (100MB limit with visual indicator)
- Clean, professional interface

## Deployment

Follow the comprehensive guide: **HEROKU_DEPLOYMENT_GUIDE_WINDOWS.md**

The guide covers:
- Installing Heroku CLI
- Creating your Heroku account
- Deploying your app
- Getting your permanent URL
- Updating your app in the future

## Quick Start (After Following Guide)

```bash
# Login to Heroku
heroku login

# Create app
heroku create your-app-name

# Deploy
git push heroku main
```

## Support

For issues or questions, refer to the troubleshooting section in the deployment guide.

---

**Created by Manus AI**  
**Optimized for Heroku deployment**
