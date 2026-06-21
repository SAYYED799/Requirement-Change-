import http.server  
import socketserver  
class NoCacheHandler(http.server.SimpleHTTPRequestHandler):  
    def end_headers(self):  
        self.send_header('Cache-Control', 'no-store, no-cache, must-revalidate')  
        super().end_headers()  
socketserver.TCPServer.allow_reuse_address = True  
httpd = socketserver.TCPServer(('', 3005), NoCacheHandler)  
httpd.serve_forever()  
