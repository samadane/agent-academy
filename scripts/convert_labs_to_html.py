"""
Convert all Agent Academy lab index.md files into styled HTML files.
Uses the AIWorkshopTheme color palette for consistent branding.
Outputs to docs/html/ mirroring the source folder structure.
"""

import os
import re
import glob
import markdown
from pathlib import Path

DOCS_ROOT = r"c:\repos\agent-academy\docs"
OUTPUT_ROOT = os.path.join(DOCS_ROOT, "html")

# AIWorkshopTheme palette
CSS = """
:root {
    --dk1: #080808;
    --lt1: #FFFFFF;
    --dk2: #243A5E;
    --lt2: #E6E6E6;
    --accent1: #0078D4;
    --accent2: #2A446F;
    --accent3: #C03BC4;
    --accent4: #FFB900;
    --accent5: #FF9349;
    --accent6: #9BF00B;
}

* { box-sizing: border-box; margin: 0; padding: 0; }

body {
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    color: var(--dk1);
    background: var(--lt1);
    line-height: 1.7;
    max-width: 960px;
    margin: 0 auto;
    padding: 2rem 2.5rem 4rem;
}

/* Top accent bar */
body::before {
    content: '';
    display: block;
    position: fixed;
    top: 0; left: 0; right: 0;
    height: 4px;
    background: var(--accent1);
    z-index: 1000;
}

h1 {
    font-family: 'Segoe UI Semibold', 'Segoe UI', sans-serif;
    font-weight: 600;
    color: var(--dk2);
    font-size: 2.2rem;
    margin: 1.5rem 0 1rem;
    padding-bottom: 0.4rem;
    border-bottom: 3px solid var(--accent1);
}

h2 {
    font-family: 'Segoe UI Semibold', 'Segoe UI', sans-serif;
    font-weight: 600;
    color: var(--dk2);
    font-size: 1.6rem;
    margin: 2rem 0 0.8rem;
    padding-bottom: 0.3rem;
    border-bottom: 2px solid var(--lt2);
}

h3 {
    font-family: 'Segoe UI Semibold', 'Segoe UI', sans-serif;
    font-weight: 600;
    color: var(--accent2);
    font-size: 1.25rem;
    margin: 1.5rem 0 0.6rem;
}

h4, h5, h6 {
    font-family: 'Segoe UI Semibold', 'Segoe UI', sans-serif;
    font-weight: 600;
    color: var(--accent2);
    margin: 1.2rem 0 0.5rem;
}

p { margin: 0.6rem 0; }

a {
    color: var(--accent1);
    text-decoration: none;
}
a:hover { text-decoration: underline; }

code {
    background: #f0f0f0;
    padding: 0.15em 0.4em;
    border-radius: 4px;
    font-size: 0.9em;
    font-family: 'Cascadia Code', 'Consolas', monospace;
}

pre {
    background: #1e1e1e;
    color: #d4d4d4;
    border-radius: 8px;
    padding: 1rem 1.2rem;
    overflow-x: auto;
    margin: 1rem 0;
    border-left: 4px solid var(--accent1);
}
pre code {
    background: none;
    padding: 0;
    color: inherit;
}

blockquote {
    border-left: 4px solid var(--accent1);
    background: #f8f9fa;
    padding: 0.8rem 1.2rem;
    margin: 1rem 0;
    border-radius: 0 6px 6px 0;
}

/* GitHub-style admonitions ([!NOTE], [!TIP], [!IMPORTANT], [!WARNING]) */
blockquote p:first-child strong {
    display: inline-block;
    margin-bottom: 0.3rem;
}

table {
    width: 100%;
    border-collapse: collapse;
    margin: 1rem 0;
    font-size: 0.95rem;
}
th {
    background: var(--dk2);
    color: white;
    padding: 0.6rem 0.8rem;
    text-align: left;
    font-family: 'Segoe UI Semibold', 'Segoe UI', sans-serif;
}
td {
    padding: 0.5rem 0.8rem;
    border-bottom: 1px solid var(--lt2);
}
tr:nth-child(even) { background: #f8f9fa; }

ul, ol {
    margin: 0.5rem 0 0.5rem 1.8rem;
}
li { margin: 0.3rem 0; }

img {
    max-width: 100%;
    height: auto;
    border-radius: 8px;
    margin: 1rem 0;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
}

hr {
    border: none;
    border-top: 2px solid var(--lt2);
    margin: 2rem 0;
}

/* Navigation breadcrumb */
.breadcrumb {
    font-size: 0.85rem;
    color: #888;
    margin-bottom: 1.5rem;
    padding-top: 0.5rem;
}
.breadcrumb a { color: var(--accent1); }
.breadcrumb span { margin: 0 0.3rem; color: #ccc; }

/* Footer */
.footer {
    margin-top: 3rem;
    padding-top: 1.5rem;
    border-top: 2px solid var(--lt2);
    font-size: 0.85rem;
    color: #888;
    text-align: center;
}

@media (max-width: 768px) {
    body { padding: 1rem 1.2rem 3rem; }
    h1 { font-size: 1.7rem; }
    h2 { font-size: 1.35rem; }
}
"""

# Map source folders to readable track names
TRACK_NAMES = {
    "recruit": "Recruit",
    "operative": "Operative",
    "commander": "Commander",
    "commander-preview": "Commander (Preview)",
    "special-ops": "Special Ops",
}

def get_track_and_module(rel_path: str):
    """Parse 'recruit/04-creating-a-solution/index.md' into track + module name."""
    parts = Path(rel_path).parts
    track = parts[0] if parts else ""
    track_label = TRACK_NAMES.get(track, track.replace("-", " ").title())
    
    if len(parts) >= 2 and parts[1] != "index.md":
        module_slug = parts[1]
        # Turn '04-creating-a-solution' into 'Module 04: Creating a Solution'
        m = re.match(r"(\d+)-(.*)", module_slug)
        if m:
            num, rest = m.group(1), m.group(2)
            module_label = f"Module {num}: {rest.replace('-', ' ').title()}"
        else:
            module_label = module_slug.replace("-", " ").title()
        return track_label, module_label
    return track_label, None

def fix_md_links(html_content: str) -> str:
    """Rewrite href links from .md files to .html equivalents."""
    def replace_link(match):
        full = match.group(0)
        href = match.group(1)
        # Skip external links
        if href.startswith(("http://", "https://", "mailto:", "#", "data:")):
            return full
        # Replace .md extension with .html
        if href.endswith(".md") or ".md#" in href:
            new_href = re.sub(r'\.md(#|$)', r'.html\1', href)
            return full.replace(href, new_href)
        # Handle index.md inside path-style links like ../04-creating-a-solution/
        # (these are already fine as index.html links)
        return full
    return re.sub(r'<a[^>]+href="([^"]+)"', replace_link, html_content)

def fix_image_paths(html_content: str, md_dir: str, output_dir: str) -> str:
    """Rewrite image src to be relative from the output HTML location."""
    def replace_img(match):
        full = match.group(0)
        src = match.group(1)
        if src.startswith(("http://", "https://", "data:")):
            return full
        # Resolve against the source markdown directory
        abs_img = os.path.normpath(os.path.join(md_dir, src))
        try:
            rel = os.path.relpath(abs_img, output_dir)
            return full.replace(src, rel.replace("\\", "/"))
        except ValueError:
            return full
    return re.sub(r'<img[^>]+src="([^"]+)"', replace_img, html_content)

def strip_frontmatter(text: str) -> str:
    """Remove YAML frontmatter (---...---)."""
    if text.startswith("---"):
        end = text.find("---", 3)
        if end != -1:
            return text[end + 3:].lstrip("\n")
    return text

def convert_md_to_html(md_path: str, rel_path: str, output_path: str):
    with open(md_path, "r", encoding="utf-8") as f:
        md_text = f.read()
    
    md_text = strip_frontmatter(md_text)
    
    # Convert markdown to HTML
    md = markdown.Markdown(extensions=[
        "tables",
        "fenced_code",
        "codehilite",
        "toc",
        "attr_list",
        "md_in_html",
    ], extension_configs={
        "codehilite": {"css_class": "highlight", "guess_lang": False},
        "toc": {"permalink": True},
    })
    body_html = md.convert(md_text)
    
    # Fix image paths and rewrite .md links to .html
    md_dir = os.path.dirname(md_path)
    output_dir = os.path.dirname(output_path)
    body_html = fix_image_paths(body_html, md_dir, output_dir)
    body_html = fix_md_links(body_html)
    
    track_label, module_label = get_track_and_module(rel_path)
    
    # Build breadcrumb
    crumbs = [f'<a href="../index.html">Agent Academy</a>']
    if track_label:
        crumbs.append(f'<a href="../{Path(rel_path).parts[0]}/index.html">{track_label}</a>')
    if module_label:
        crumbs.append(f'{module_label}')
    breadcrumb = ' <span>/</span> '.join(crumbs)
    
    title = module_label or track_label or "Agent Academy"
    if track_label and module_label:
        title = f"{module_label} | {track_label} | Agent Academy"
    elif track_label:
        title = f"{track_label} | Agent Academy"
    
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{title}</title>
    <style>{CSS}</style>
</head>
<body>
    <div class="breadcrumb">{breadcrumb}</div>
    {body_html}
    <div class="footer">
        Copilot Studio Agent Academy &bull; Microsoft &bull;
        <a href="https://aka.ms/agent-academy">aka.ms/agent-academy</a>
    </div>
</body>
</html>"""
    
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)

def main():
    # Find all index.md files under docs/ (excluding the html output dir)
    pattern = os.path.join(DOCS_ROOT, "**", "index.md")
    md_files = sorted(glob.glob(pattern, recursive=True))
    
    converted = 0
    skipped = 0
    
    for md_path in md_files:
        md_path = os.path.normpath(md_path)
        
        # Skip files inside the output directory
        if OUTPUT_ROOT in md_path:
            skipped += 1
            continue
        
        # Skip non-lab pages (our-team, top-level index, includes)
        rel = os.path.relpath(md_path, DOCS_ROOT)
        parts = Path(rel).parts
        if parts[0] in ("includes", "images", "public", "our-team", "html"):
            skipped += 1
            continue
        
        # Build output path: docs/html/<track>/<module>/index.html
        out_rel = rel.replace("index.md", "index.html")
        output_path = os.path.join(OUTPUT_ROOT, out_rel)
        
        convert_md_to_html(md_path, rel, output_path)
        converted += 1
        print(f"  {rel}")
    
    # Also convert DataImport.md if it exists
    data_import = os.path.join(DOCS_ROOT, "operative", "01-get-started", "DataImport.md")
    if os.path.exists(data_import):
        rel = os.path.relpath(data_import, DOCS_ROOT)
        out_path = os.path.join(OUTPUT_ROOT, rel.replace(".md", ".html"))
        convert_md_to_html(data_import, rel, out_path)
        converted += 1
        print(f"  {rel}")
    
    print(f"\nConverted {converted} files to HTML in {OUTPUT_ROOT}")
    if skipped:
        print(f"Skipped {skipped} non-lab files")

if __name__ == "__main__":
    main()
