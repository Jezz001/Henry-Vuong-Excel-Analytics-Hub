import http.server
import socketserver
import webbrowser
import os
import sys

PORT = 8000
DIRECTORY = os.path.dirname(os.path.abspath(__file__))

class Handler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=DIRECTORY, **kwargs)

def run_server():
    os.chdir(DIRECTORY)
    # Fix Windows console encoding if needed
    if sys.platform == 'win32':
        sys.stdout.reconfigure(encoding='utf-8')

    with socketserver.TCPServer(("", PORT), Handler) as httpd:
        url = f"http://localhost:{PORT}"
        print("==================================================")
        print("Excel Analytics Hub Web App Visualizer")
        print(f"Server URL: {url}")
        print("==================================================")
        
        # Auto open browser
        try:
            webbrowser.open(url)
        except Exception:
            pass
            
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nStopped server successfully.")
            sys.exit(0)

if __name__ == '__main__':
    run_server()
