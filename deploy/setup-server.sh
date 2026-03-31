#!/bin/sh
# setup-server.sh — Deploy Word add-in static files on FreeBSD with nginx + self-signed SSL
# Run as root on the target server
#
# Usage: sh setup-server.sh <server-address>
#   e.g. sh setup-server.sh 206.2.234.69

set -e

SERVER="$1"
if [ -z "$SERVER" ]; then
    echo "Usage: $0 <server-address>"
    echo "  e.g. $0 206.2.234.69"
    exit 1
fi

CERT_DIR="/usr/local/etc/nginx/ssl"
WEB_ROOT="/usr/local/www/word-addin"
NGINX_CONF_DIR="/usr/local/etc/nginx/conf.d"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
ADDIN_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"

# 1. Generate self-signed certificate with SAN for the server address
echo "==> Generating self-signed SSL certificate for $SERVER..."
mkdir -p "$CERT_DIR"
openssl req -x509 -nodes -days 3650 -newkey rsa:2048 \
    -keyout "$CERT_DIR/word-addin.key" \
    -out "$CERT_DIR/word-addin.crt" \
    -subj "/CN=$SERVER" \
    -addext "subjectAltName=IP:$SERVER"
chmod 600 "$CERT_DIR/word-addin.key"
echo "    Certificate: $CERT_DIR/word-addin.crt"
echo "    Key:         $CERT_DIR/word-addin.key"

# 2. Create web root and copy add-in files
echo "==> Copying add-in files to $WEB_ROOT..."
mkdir -p "$WEB_ROOT/src/taskpane"
mkdir -p "$WEB_ROOT/assets"

cp "$ADDIN_DIR/src/taskpane/taskpane.html" "$WEB_ROOT/src/taskpane/"
cp "$ADDIN_DIR/src/taskpane/taskpane.js"   "$WEB_ROOT/src/taskpane/"
cp "$ADDIN_DIR/assets/"*.png               "$WEB_ROOT/assets/"
chown -R www:www "$WEB_ROOT"

# 3. Generate manifest with server address substituted
echo "==> Generating manifest.xml with server=$SERVER..."
sed "s/__SERVER__/$SERVER/g" "$ADDIN_DIR/manifest.xml" > "$WEB_ROOT/manifest.xml"

# 4. Install nginx config with server address substituted
echo "==> Installing nginx config..."
mkdir -p "$NGINX_CONF_DIR"
sed "s/__SERVER__/$SERVER/g" "$SCRIPT_DIR/nginx-word-addin.conf" > "$NGINX_CONF_DIR/word-addin.conf"

# Ensure main nginx.conf includes conf.d/*.conf
if ! grep -q 'include.*conf\.d' /usr/local/etc/nginx/nginx.conf; then
    echo "    WARNING: Add 'include conf.d/*.conf;' inside the http {} block in"
    echo "    /usr/local/etc/nginx/nginx.conf"
fi

# 5. Test and reload nginx
echo "==> Testing nginx configuration..."
nginx -t
echo "==> Reloading nginx..."
service nginx reload

# 6. Export cert for Windows clients
EXPORT_PATH="/tmp/word-addin.crt"
cp "$CERT_DIR/word-addin.crt" "$EXPORT_PATH"
echo ""
echo "============================================"
echo "  Deployment complete!"
echo "============================================"
echo ""
echo "Verify by browsing to:"
echo "  https://$SERVER/src/taskpane/taskpane.html"
echo ""
echo "WINDOWS CLIENT SETUP:"
echo "  1. Copy the certificate to your Windows machine:"
echo "     scp root@$SERVER:$EXPORT_PATH ."
echo ""
echo "  2. Import the certificate into Trusted Root CAs:"
echo "     - Double-click word-addin.crt"
echo "     - Click 'Install Certificate'"
echo "     - Choose 'Local Machine' -> 'Place all certificates in the following store'"
echo "     - Browse -> 'Trusted Root Certification Authorities' -> OK -> Finish"
echo ""
echo "  3. Copy the generated manifest for sideloading:"
echo "     scp root@$SERVER:$WEB_ROOT/manifest.xml ."
echo ""
echo "  4. Sideload the manifest in Word:"
echo "     - File -> Options -> Trust Center -> Trust Center Settings"
echo "     - Trusted Add-in Catalogs -> add a shared folder containing manifest.xml"
echo "     - Or: Developer tab -> Add-ins -> My Add-ins -> Upload My Add-in"
echo ""
