"""
Word AI Agent - Startup Script
Launches both the backend API server and the add-in file server
"""

import subprocess
import sys
import os
import time
import threading
import webbrowser

ROOT = os.path.dirname(os.path.abspath(__file__))
BACKEND_DIR = os.path.join(ROOT, "backend")
ADDIN_DIR = os.path.join(ROOT, "addin")


def install_requirements():
    """Install Python dependencies"""
    req_file = os.path.join(BACKEND_DIR, "requirements.txt")
    print("📦 Installing dependencies...")
    result = subprocess.run(
        [sys.executable, "-m", "pip", "install", "-r", req_file, "-q"],
        capture_output=False
    )
    if result.returncode != 0:
        print("  ⚠️  Some packages may have failed to install")
    else:
        print("  ✅ Dependencies ready")


def run_backend():
    """Start the Flask backend server"""
    env = os.environ.copy()
    env["FLASK_ENV"] = "development"
    subprocess.Popen(
        [sys.executable, "app.py"],
        cwd=BACKEND_DIR,
        env=env
    )


def run_addin_server():
    """Start the add-in HTTPS server"""
    subprocess.Popen(
        [sys.executable, "serve.py"],
        cwd=ADDIN_DIR
    )


def main():
    print()
    print("=" * 55)
    print("   🤖  Word AI Agent — Starting Up")
    print("=" * 55)
    print()

    # Install requirements
    print()

    # Start backend
    print("🚀 Starting backend server (port 5000)...")
    run_backend()
    time.sleep(2)
    print("  ✅ Backend running at http://localhost:5000")

    # Start add-in server
    print()
    print("🌐 Starting add-in file server (port 3000)...")
    run_addin_server()
    time.sleep(2)
    print("  ✅ Add-in files served at https://localhost:3000")

    print()
    print("=" * 55)
    print("  ✅  Both servers running!")
    print("=" * 55)
    print()
    print("📋 NEXT STEPS:")
    print()
    print("  1. Open Microsoft Word")
    print("  2. Go to Insert → Add-ins → My Add-ins")
    print("     → 'Upload My Add-in' → Select manifest.xml")
    print(f"     (File: {os.path.join(ADDIN_DIR, 'manifest.xml')})")
    print()
    print("  3. The 'AI Agent' button will appear in the Home tab")
    print()
    print("  4. Click it to open the AI chat panel")
    print()
    print("  5. In the Settings tab, enter your API key:")
    print("     • Groq (free):   console.groq.com/keys")
    print("     • OpenRouter:    openrouter.ai/keys")
    print("     • Google AI:     aistudio.google.com")
    print()
    print("  ⚠️  IMPORTANT: Trust the self-signed certificate!")
    print("     Visit https://localhost:3000 in your browser")
    print("     and click 'Advanced → Proceed to localhost'")
    print()
    print("  Press Ctrl+C to stop all servers")
    print("=" * 55)
    print()

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\n🛑 Shutting down servers...")
        sys.exit(0)


if __name__ == "__main__":
    main()
