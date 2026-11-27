from pathlib import Path
from html.parser import HTMLParser
from urllib.parse import urlsplit, unquote
from collections import Counter
import subprocess, re, json, hashlib, sys

ROOT = Path(__file__).resolve().parents[1]
BASE = '0c6e455ae59e8fd1c63be309cd073696babe18a9'

class Page(HTMLParser):
    def __init__(self, source):
        super().__init__(convert_charrefs=True)
        self.images = []; self.links = []; self.ids = []; self.text = []
        self.attrs = []; self.title = []; self.intitle = False; self.skip = 0
        self.feed(source)
    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in ('script', 'style'): self.skip += 1
        if tag == 'title': self.intitle = True
        if tag == 'img': self.images.append(a.get('src', ''))
        if tag == 'a': self.links.append(a.get('href', ''))
        if a.get('id'): self.ids.append(a['id'])
        self.attrs.append((tag, attrs))
    def handle_endtag(self, tag):
        if tag in ('script', 'style'): self.skip = max(0, self.skip - 1)
        if tag == 'title': self.intitle = False
    def handle_data(self, text):
        if not self.skip: self.text.append(text)
        if self.intitle: self.title.append(text)

def digest(value): return hashlib.sha256(value.encode()).hexdigest()
def baseline(name):
    return subprocess.check_output(['git', 'show', BASE + ':' + name], cwd=ROOT).decode()
def snapshot(name, source):
    p = Page(source)
    badfrag = [h for h in p.links if h.startswith('#') and unquote(h[1:]) not in p.ids]
    missing = []
    for h in p.links:
        url = urlsplit(h)
        if not url.scheme and url.path:
            target = (ROOT / name).parent / unquote(url.path)
            if not target.exists(): missing.append(h)
    return p, {
        'title': ''.join(p.title), 'text_chars': len(' '.join(p.text)),
        'image_count': len(p.images), 'image_hashes': [digest(s) for s in p.images],
        'link_count': len(p.links), 'broken_fragments': badfrag, 'missing_local_links': missing,
        'duplicate_ids': [x for x, n in Counter(p.ids).items() if n > 1],
        'script_hashes': [digest(s) for s in re.findall(r'<script\b[^>]*>.*?</script>', source, re.S)],
        'style_hashes': [digest(s) for s in re.findall(r'<style\b[^>]*>.*?</style>', source, re.S)],
    }

results = {}
for name in sys.argv[1:]:
    old = baseline(name); new = (ROOT / name).read_text()
    op, os = snapshot(name, old); np, ns = snapshot(name, new)
    results[name] = {
        'baseline': os, 'revised': ns,
        'image_payloads_preserved': op.images == np.images,
        'scripts_preserved': os['script_hashes'] == ns['script_hashes'],
        'styles_preserved': os['style_hashes'] == ns['style_hashes'],
        'changed_hrefs': list((Counter(op.links) - Counter(np.links)).elements()),
        'added_hrefs': list((Counter(np.links) - Counter(op.links)).elements()),
        'new_broken_fragments': list((Counter(ns['broken_fragments']) - Counter(os['broken_fragments'])).elements()),
        'new_missing_links': list((Counter(ns['missing_local_links']) - Counter(os['missing_local_links'])).elements()),
    }
out = ROOT / 'editorial-reports' / 'page-checks.json'
out.write_text(json.dumps(results, indent=2))
for name, r in results.items():
    print(name, json.dumps({k: v for k, v in r.items() if k not in ('baseline', 'revised')}, ensure_ascii=False))
print('Details:', out)
