"""
WSGI entry point for Render deployment
"""
import sys
import os

# Add backend directory to path
backend_dir = os.path.join(os.path.dirname(__file__), 'backend')
sys.path.insert(0, backend_dir)

# Change working directory to backend
os.chdir(backend_dir)

# Import the Flask app
from app import app, socketio

if __name__ == "__main__":
    # For socketio, we need to use socketio.run instead of app.run
    socketio.run(app, host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
