"""Build a clean standalone .vsix package for Excel Native Viewer."""

import json
import os
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
PKG = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))

DIST_DIR = ROOT / "dist"
DIST_DIR.mkdir(parents=True, exist_ok=True)
VSIX_PATH = DIST_DIR / f"{PKG['name']}-{PKG['version']}.vsix"

INCLUDE_FILES = [
    "package.json",
    "README.md",
    "CHANGELOG.md",
    "LICENSE",
    "extension.js",
]
INCLUDE_DIRS = [
    "lib",
    "media",
]

CONTENT_TYPES_XML = """<?xml version="1.0" encoding="utf-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension=".json" ContentType="application/json" />
  <Default Extension=".js" ContentType="application/javascript" />
  <Default Extension=".css" ContentType="text/css" />
  <Default Extension=".png" ContentType="image/png" />
  <Default Extension=".svg" ContentType="image/svg+xml" />
  <Default Extension=".md" ContentType="text/markdown" />
  <Default Extension=".vsixmanifest" ContentType="text/xml" />
  <Override PartName="/extension/LICENSE" ContentType="text/plain" />
</Types>"""

MANIFEST_XML = f"""<?xml version="1.0" encoding="utf-8"?>
<PackageManifest Version="2.0.0" xmlns="http://schemas.microsoft.com/developer/vsx-schema/2011" xmlns:d="http://schemas.microsoft.com/developer/vsx-schema-design/2011">
  <Metadata>
    <Identity Language="en-US" Id="{escape(PKG['name'])}" Version="{escape(PKG['version'])}" Publisher="{escape(PKG['publisher'])}" />
    <DisplayName>{escape(PKG['displayName'])}</DisplayName>
    <Description xml:space="preserve">{escape(PKG['description'])}</Description>
    <Categories>Visualization,Other</Categories>
    <Icon>extension/media/icon.png</Icon>
    <License>extension/LICENSE</License>
  </Metadata>
  <Installation>
    <InstallationTarget Id="Microsoft.VisualStudio.Code" />
  </Installation>
  <Dependencies />
  <Assets>
    <Asset Type="Microsoft.VisualStudio.Code.Manifest" Path="extension/package.json" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Icons.Default" Path="extension/media/icon.png" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.Details" Path="extension/README.md" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.License" Path="extension/LICENSE" Addressable="true" />
  </Assets>
</PackageManifest>"""


def github_base():
    """(raw_base, blob_base) for the repository in package.json, e.g. https://github.com/owner/repo."""
    url = (PKG.get("repository") or {}).get("url", "")
    m = re.search(r"github\.com[/:]([^/]+)/([^/.]+)", url)
    if not m:
        return None
    owner, repo = m.group(1), m.group(2)
    branch = "main"
    return (
        f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/",
        f"https://github.com/{owner}/{repo}/blob/{branch}/",
    )


def absolutize_readme(text):
    """Like vsce: relative images/links do not resolve in the VS Code extension page or the Marketplace,
    so point them at the GitHub repository (images -> raw files, links -> GitHub pages)."""
    bases = github_base()
    if not bases:
        return text
    raw, blob = bases

    def is_relative(u):
        return not re.match(r"^([a-z][a-z0-9+.-]*:|#|/)", u, re.I)

    def html_attr(m):
        attr, url = m.group(1), m.group(2)
        if not is_relative(url):
            return m.group(0)
        return f'{attr}="{(raw if attr == "src" else blob) + url}"'

    def md_link(m):
        bang, label, url = m.group(1), m.group(2), m.group(3)
        if not is_relative(url):
            return m.group(0)
        return f"{bang}[{label}]({(raw if bang else blob) + url})"

    text = re.sub(r'\b(src|href)="([^"]+)"', html_attr, text)
    text = re.sub(r"(!?)\[([^\]]*)\]\(([^)\s]+)\)", md_link, text)
    return text


def regenerate_icon():
    try:
        import make_icon  # noqa: E402  (scripts/ is on sys.path when run as a script)

        make_icon.main()
    except ImportError as exc:
        print(f"Icon not regenerated ({exc}); using the committed media/icon.png")


def build_vsix() -> Path:
    regenerate_icon()
    with zipfile.ZipFile(VSIX_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("extension.vsixmanifest", MANIFEST_XML)

        for nls in sorted(ROOT.glob("package.nls*.json")):
            zf.write(nls, f"extension/{nls.name}")

        for rel in INCLUDE_FILES:
            src = ROOT / rel
            if not src.is_file():
                continue
            if rel == "README.md":
                zf.writestr(f"extension/{rel}", absolutize_readme(src.read_text(encoding="utf-8")))
            else:
                zf.write(src, f"extension/{rel}")

        for folder in INCLUDE_DIRS:
            base = ROOT / folder
            if not base.is_dir():
                continue
            for dirpath, _, filenames in os.walk(base):
                for fn in sorted(filenames):
                    full = Path(dirpath) / fn
                    rel = full.relative_to(ROOT).as_posix()
                    zf.write(full, f"extension/{rel}")

    print(f"Built VSIX: {VSIX_PATH} ({VSIX_PATH.stat().st_size} bytes)")
    return VSIX_PATH


if __name__ == "__main__":
    build_vsix()
