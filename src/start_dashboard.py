"""
Start Dashboard Server
======================
Simple HTTP server to serve the ARGUS dashboard.
This avoids CORS issues when loading the JSON data file.

Usage: python start_dashboard.py
Then open http://localhost:8080 in your browser
"""

import http.server
import socketserver
import webbrowser
import os

PORT = 8080

# Change to the directory containing the dashboard files
os.chdir(os.path.dirname(os.path.abspath(__file__)))

Handler = http.server.SimpleHTTPRequestHandler

# Add MIME types for JSON
Handler.extensions_map.update({
    '.json': 'application/json',
})

print("=" * 60)
print("ARGUS Fabric Inspection Dashboard Server")
print("=" * 60)
print(f"\nStarting server at http://localhost:{PORT}")
print("Press Ctrl+C to stop the server\n")

# Open browser automatically
webbrowser.open(f'http://localhost:{PORT}/dashboard.html')

with socketserver.TCPServer(("", PORT), Handler) as httpd:
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
