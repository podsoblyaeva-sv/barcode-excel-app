"""Добавляет запрет автоперевода в настоящий HTML-документ Streamlit."""

from pathlib import Path

import streamlit


index = Path(streamlit.__file__).parent / "static" / "index.html"
html = index.read_text(encoding="utf-8")
html = html.replace('<html lang="en">', '<html lang="ru" translate="no">', 1)
meta = '<meta name="google" content="notranslate" />'
if meta not in html:
    html = html.replace("<head>", f"<head>\n    {meta}", 1)
index.write_text(html, encoding="utf-8")
