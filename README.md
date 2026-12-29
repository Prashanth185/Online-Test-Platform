# Online Test Platform

An online test platform with proctoring features, built with Flask (backend) and real-time monitoring capabilities.

## Features

- 📝 Multiple question types support (Excel, PDF, DOCX)
- 📹 Real-time proctoring with video recording
- 🔒 Secure test environment with tab-switch detection
- 📊 Automatic result generation and export
- ⏱️ Configurable test duration and access windows
- 🎯 Technical and Aptitude sections

## Tech Stack

**Backend:**
- Python 3.11+
- Flask
- Flask-SocketIO (Real-time communication)
- Pandas (Data processing)
- PDFPlumber & python-docx (Document parsing)

## Deployment

### Deploy on Render (Backend)

1. Go to [Render Dashboard](https://dashboard.render.com/)
2. Click "New +" → "Web Service"
3. Connect your GitHub repository: `https://github.com/Prashanth185/Online-Test-Platform`
4. Configure:
   - **Name:** `online-test-platform`
   - **Environment:** Python
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `cd backend && gunicorn --worker-class eventlet -w 1 --bind 0.0.0.0:$PORT app:app`
   - **Plan:** Free (or your choice)
5. Click "Create Web Service"
6. Wait for deployment to complete (~5-10 minutes)
7. Your backend will be available at: `https://online-test-platform.onrender.com`

### Environment Variables (Optional)

You can add these in Render's Environment section:
- `FLASK_ENV=production`
- `MAX_CONTENT_LENGTH=314572800` (300MB)

## Local Development

### Prerequisites
- Python 3.11 or higher
- pip

### Setup

1. Clone the repository:
```bash
git clone https://github.com/Prashanth185/Online-Test-Platform.git
cd Online-Test-Platform
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

3. Run the backend:
```bash
cd backend
python app.py
```

The server will start on `http://localhost:5000`

## Project Structure

```
online-test-platform/
├── backend/
│   ├── app.py              # Main Flask application
│   ├── uploads/            # Test files and results
│   └── ...
├── requirements.txt        # Python dependencies
├── render.yaml            # Render deployment config
└── README.md              # This file
```

## API Endpoints

- `GET /api/test-settings` - Get test configuration
- `POST /api/upload` - Upload test questions
- `GET /api/questions` - Get test questions
- `POST /api/submit` - Submit test answers
- `GET /api/results` - Get all results
- WebSocket events for real-time proctoring

## Notes

- The free tier on Render may have cold starts (first request after inactivity takes ~30 seconds)
- File uploads are limited to 300MB
- Proctoring data is stored in the `uploads/proctoring` folder

## License

MIT License

## Author

Prashanth185
