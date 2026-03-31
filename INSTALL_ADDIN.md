# Legal Text Cleanup — Word Add-in Installation

## Server Deployment (FreeBSD)

1. Copy the `word-cleaner/` directory to the server:
   ```
   scp -r src-tauri/word-cleaner user@<server>:/tmp/
   ```

2. Run the setup script as root:
   ```
   sudo sh /tmp/word-cleaner/deploy/setup-server.sh <server-address>
   ```
   This generates a self-signed SSL cert, copies add-in files to
   `/usr/local/www/word-addin/`, installs the nginx config, and reloads nginx.

3. Ensure `/usr/local/etc/nginx/nginx.conf` includes:
   ```
   include conf.d/*.conf;
   ```
   inside the `http {}` block.

4. Fix file ownership so nginx can serve the files:
   ```
   chown -R www:www /usr/local/www/word-addin
   ```

5. Verify by browsing to `https://<server-address>/src/taskpane/taskpane.html`.

## Windows Client Setup

### 1. Trust the self-signed certificate

Word uses an embedded browser that checks the Windows certificate store.
The add-in **will not load** unless the server's certificate is trusted.

1. Copy the certificate from the server:
   ```
   scp user@<server>:/usr/local/etc/nginx/ssl/word-addin.crt .
   ```

2. Double-click `word-addin.crt` on your Windows machine.

3. Click **Install Certificate**.

4. Select **Local Machine**, click Next.

5. Choose **Place all certificates in the following store** → Browse →
   **Trusted Root Certification Authorities** → OK → Next → Finish.

6. Verify: open `https://<server-address>/src/taskpane/taskpane.html` in
   Chrome or Edge — it should load without a certificate warning.

### 2. Sideload the manifest in Word

Word loads add-in manifests from a local folder, not from a URL.

1. Copy the generated manifest (with the server address filled in)
   to a local folder, e.g. `C:\WordAddins\`:
   ```
   scp user@<server>:/usr/local/www/word-addin/manifest.xml C:\WordAddins\
   ```

2. In Word: **File → Options → Trust Center → Trust Center Settings →
   Trusted Add-in Catalogs**.

3. In the **Catalog Url** box, enter the folder path (e.g. `\\.\C:\WordAddins`)
   and click **Add catalog**. Check **Show in Menu**.

4. Click OK, then restart Word.

5. Go to **Insert → My Add-ins → Shared Folder** tab — select
   **Legal Text Cleanup** and click Add.

6. The "Legal Cleanup" button should appear on the Home tab.
