"""
Launch Flask app + ngrok tunnel to get a public live link.
Run: python tunnel.py
"""
import os
import sys
import threading
import time

# Check if authtoken is provided
authtoken = os.getenv("NGROK_AUTHTOKEN", "")

try:
    from pyngrok import ngrok, conf
except ImportError:
    print("Installing pyngrok...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pyngrok"])
    from pyngrok import ngrok, conf

if authtoken:
    ngrok.set_auth_token(authtoken)

# Start tunnel on port 5000
print("Starting ngrok tunnel on port 5000...")
try:
    tunnel = ngrok.connect(5000, "http")
    public_url = tunnel.public_url
    print("\n" + "=" * 60)
    print(f"  LIVE PUBLIC URL: {public_url}")
    print("=" * 60)
    print(f"\n  Share this link with anyone!")
    print(f"  Local:  http://127.0.0.1:5000")
    print(f"  Public: {public_url}")
    print("\n  Press CTRL+C to stop\n")

    # Keep alive
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\nShutting down tunnel...")
        ngrok.disconnect(tunnel.public_url)
        ngrok.kill()

except Exception as e:
    print(f"Error starting tunnel: {e}")
    print("\nTo fix this, get a free ngrok token:")
    print("1. Go to https://ngrok.com → Sign up free")
    print("2. Copy your authtoken from the dashboard")
    print("3. Run: python tunnel.py  (with NGROK_AUTHTOKEN env var set)")
