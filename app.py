from flask import Flask
import subprocess
import threading

app = Flask(__name__)

def run_bot():
    subprocess.run(["python", "forex_bot_v3.py"])

@app.route('/')
def home():
    return "🤖 Forex Bot Cloud is Running! 🚀"

@app.route('/health')
def health():
    return {"status": "online", "bot": "running"}

if __name__ == '__main__':
    # Start bot in background thread
    bot_thread = threading.Thread(target=run_bot, daemon=True)
    bot_thread.start()
    
    # Run Flask server
    app.run(host='0.0.0.0', port=5000)