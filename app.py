"""
GST Reconciliation Web App & Server
Serves the reconciliation interface natively using Python's built-in HTTP server.
"""

import os
import sys
import json
import base64
import urllib.parse
from http.server import HTTPServer, SimpleHTTPRequestHandler
from socketserver import ThreadingMixIn
import traceback

from gst_recon_agent import reconcile_sheets, generate_blank_templates, export_result_excel

PORT = 5000

def get_html_page():
    if os.path.exists('index.html'):
        with open('index.html', 'r', encoding='utf-8') as f:
            return f.read()
    return "<h1>GST Reconciliation Agent</h1>"

class ReconHandler(SimpleHTTPRequestHandler):
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        
        if parsed.path == '/' or parsed.path == '/index.html':
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(get_html_page().encode('utf-8'))
            return

        elif parsed.path == '/api/download-template1':
            f1, _ = generate_blank_templates()
            with open(f1, 'rb') as f:
                content = f.read()
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', 'attachment; filename="1st_Excel_GSTR_Template.xlsx"')
            self.send_header('Content-Length', str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        elif parsed.path == '/api/download-template2':
            _, f2 = generate_blank_templates()
            with open(f2, 'rb') as f:
                content = f.read()
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', 'attachment; filename="2nd_Excel_Tally_Template.xlsx"')
            self.send_header('Content-Length', str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        elif parsed.path == '/api/download-result':
            result_file = 'Reconciliation_Result.xlsx'
            if os.path.exists(result_file):
                with open(result_file, 'rb') as f:
                    content = f.read()
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', 'attachment; filename="Reconciliation_Result.xlsx"')
                self.send_header('Content-Length', str(len(content)))
                self.end_headers()
                self.wfile.write(content)
            else:
                self.send_response(404)
                self.end_headers()
            return

        else:
            super().do_GET()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == '/api/reconcile-upload':
            try:
                content_length = int(self.headers.get('Content-Length', 0))
                body = self.rfile.read(content_length).decode('utf-8')
                data = json.loads(body)
                
                sheet1_b64 = data.get('sheet1_data', '')
                sheet2_b64 = data.get('sheet2_data', '')
                
                os.makedirs('temp_uploads', exist_ok=True)
                path1 = os.path.join('temp_uploads', 'uploaded_sheet1.xlsx')
                path2 = os.path.join('temp_uploads', 'uploaded_sheet2.xlsx')
                
                with open(path1, 'wb') as f:
                    f.write(base64.b64decode(sheet1_b64))
                with open(path2, 'wb') as f:
                    f.write(base64.b64decode(sheet2_b64))
                    
                res = reconcile_sheets(path1, path2)
                export_result_excel(res, 'Reconciliation_Result.xlsx')
                
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps(res).encode('utf-8'))
            except Exception as e:
                traceback.print_exc()
                self.send_response(500)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps({'error': str(e)}).encode('utf-8'))
            return

class ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True

def run_server(port=PORT):
    server_address = ('', port)
    httpd = ThreadedHTTPServer(server_address, ReconHandler)
    print(f"GST Reconciliation Server running at http://localhost:{port}")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServer shutting down gracefully.")
        httpd.server_close()

if __name__ == '__main__':
    run_server(PORT)
