"""
Simple HTTPS server to serve the Office Add-in files locally.
Office Add-ins require HTTPS even for localhost.
This script generates a self-signed certificate and serves the addin files.
"""

import http.server
import ssl
import os
import subprocess
import sys
import threading


ADDIN_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "addin")
PORT = 3000
CERT_FILE = "localhost.pem"
KEY_FILE = "localhost-key.pem"


def generate_cert():
    """Generate a self-signed certificate for localhost"""
    if os.path.exists(CERT_FILE) and os.path.exists(KEY_FILE):
        print("  ✅ Certificate already exists")
        return True

    print("  🔐 Generating self-signed certificate...")
    try:
        result = subprocess.run([
            "openssl", "req", "-x509", "-newkey", "rsa:2048",
            "-keyout", KEY_FILE, "-out", CERT_FILE,
            "-days", "365", "-nodes",
            "-subj", "/CN=localhost",
            "-addext", "subjectAltName=DNS:localhost,IP:127.0.0.1"
        ], capture_output=True, text=True)

        if result.returncode == 0:
            print("  ✅ Certificate generated")
            return True
        else:
            print(f"  ⚠️  openssl error: {result.stderr}")
            return False
    except FileNotFoundError:
        print("  ⚠️  openssl not found — trying alternative method...")
        try:
            # Try using Python's ssl module for cert generation
            from cryptography import x509
            from cryptography.x509.oid import NameOID
            from cryptography.hazmat.primitives import hashes, serialization
            from cryptography.hazmat.primitives.asymmetric import rsa
            from cryptography.x509 import SubjectAlternativeName, DNSName, IPAddress
            import ipaddress
            import datetime

            key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
            subject = issuer = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "localhost")])
            cert = (
                x509.CertificateBuilder()
                .subject_name(subject)
                .issuer_name(issuer)
                .public_key(key.public_key())
                .serial_number(x509.random_serial_number())
                .not_valid_before(datetime.datetime.utcnow())
                .not_valid_after(datetime.datetime.utcnow() + datetime.timedelta(days=365))
                .add_extension(x509.SubjectAlternativeName([
                    x509.DNSName("localhost"),
                    x509.IPAddress(ipaddress.IPv4Address("127.0.0.1")),
                ]), critical=False)
                .sign(key, hashes.SHA256())
            )

            with open(KEY_FILE, "wb") as f:
                f.write(key.private_bytes(
                    serialization.Encoding.PEM,
                    serialization.PrivateFormat.TraditionalOpenSSL,
                    serialization.NoEncryption()
                ))
            with open(CERT_FILE, "wb") as f:
                f.write(cert.public_bytes(serialization.Encoding.PEM))

            print("  ✅ Certificate generated via cryptography library")
            return True

        except ImportError:
            print("  ⚠️  Could not generate cert. Install: pip install cryptography")
            print("  ℹ️  OR run: openssl req -x509 -newkey rsa:2048 -keyout localhost-key.pem -out localhost.pem -days 365 -nodes -subj '/CN=localhost'")
            return False


class AddInHandler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ADDIN_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        self.send_header("Cache-Control", "no-cache")
        super().end_headers()

    def log_message(self, format, *args):
        pass  # Suppress request logs for cleanliness

    def translate_path(self, path):
        """Map root to taskpane.html"""
        # Strip query parameters for our check
        clean_path = path.split('?')[0].split('#')[0]
        if clean_path == "/" or clean_path == "" or clean_path == "/taskpane.html":
            path = "/taskpane/taskpane.html"
        return super().translate_path(path)


def serve():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    cert_ok = generate_cert()

    httpd = http.server.ThreadingHTTPServer(("localhost", PORT), AddInHandler)

    if cert_ok and os.path.exists(CERT_FILE):
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.load_cert_chain(CERT_FILE, KEY_FILE)
        httpd.socket = context.wrap_socket(httpd.socket, server_side=True)
        print(f"  🌐 Add-in server: https://localhost:{PORT}/taskpane/taskpane.html")
    else:
        print(f"  🌐 Add-in server (HTTP): http://localhost:{PORT}/taskpane/taskpane.html")
        print("  ⚠️  Note: Office Add-ins need HTTPS. Consider using http-server with --ssl.")

    httpd.serve_forever()


if __name__ == "__main__":
    serve()
