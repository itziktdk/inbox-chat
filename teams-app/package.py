"""Package the Teams app: substitute HOST_URL into manifest, then zip up
manifest + icons into teams-app.zip ready for sideloading.

Usage:
  python package.py https://my-tunnel.ngrok.app
"""
import sys, json, zipfile
from pathlib import Path
from urllib.parse import urlparse

HERE = Path(__file__).resolve().parent

def main():
    if len(sys.argv) < 2:
        print("Usage: python package.py <HOST_URL>")
        print("Example: python package.py https://abc123.ngrok.app")
        sys.exit(1)
    host_url = sys.argv[1].rstrip('/')
    host_domain = urlparse(host_url).hostname
    if not host_domain:
        print(f"Invalid URL: {host_url}")
        sys.exit(1)

    tpl = (HERE / "manifest.template.json").read_text(encoding="utf-8")
    manifest = tpl.replace("{{HOST_URL}}", host_url).replace("{{HOST_DOMAIN}}", host_domain)
    # Validate JSON
    json.loads(manifest)

    (HERE / "manifest.json").write_text(manifest, encoding="utf-8")

    out = HERE / "inbox-chat-teams-app.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("manifest.json", manifest)
        z.write(HERE / "color.png", "color.png")
        z.write(HERE / "outline.png", "outline.png")

    print(f"Packaged: {out}")
    print(f"Host URL substituted: {host_url}")
    print(f"Host domain (validDomains): {host_domain}")
    print("\nUpload steps:")
    print("  1. In Microsoft Teams, open Apps")
    print("  2. Click 'Manage your apps' → 'Upload an app' → 'Upload a custom app'")
    print("  3. Select the .zip above")
    print("  4. Pin it to your sidebar — it appears as 'Inbox Chat'")
    print("\nIf 'Upload a custom app' is missing, your tenant has blocked sideloading.")
    print("Ask your admin to enable 'AllowCustomApps' in Teams app setup policies.")

if __name__ == "__main__":
    main()
