"""Independent preservation check for the accepted local Atom candidate."""
from pathlib import Path
from html.parser import HTMLParser
from collections import Counter
from urllib.parse import unquote
import hashlib
import json
import re
import subprocess
import sys
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
BASE = '0c6e455ae59e8fd1c63be309cd073696babe18a9'
ATOM = '{http://www.w3.org/2005/Atom}'
DC = '{http://purl.org/dc/elements/1.1/}'
VOID = set('area base br col embed hr img input link meta param source track wbr'.split())

class Body(HTMLParser):
    def __init__(self, source):
        super().__init__(convert_charrefs=True)
        self.depth = 0
        self.active = False
        self.finished = False
        self.events = []
        self.text = []
        self.images = []
        self.links = []
        self.ids = []
        self.feed(source)
        assert self.finished, 'Article body missing or unclosed'

    def handle_starttag(self, tag, attrs):
        data = dict(attrs)
        if not self.active:
            if not self.finished and tag == 'div' and data.get('class') == 'article-body':
                self.active = True
                self.depth = 1
            return
        if tag == 'div':
            self.depth += 1
        self.events.append(('open', tag))
        if tag == 'img':
            self.images.append(self.get_starttag_text())
        if tag == 'a':
            self.links.append(data.get('href', ''))
        if data.get('id'):
            self.ids.append(data['id'])

    def handle_endtag(self, tag):
        if not self.active:
            return
        if tag == 'div':
            self.depth -= 1
            if not self.depth:
                self.active = False
                self.finished = True
                return
        if tag not in VOID:
            self.events.append(('close', tag))

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)
        if tag not in VOID:
            self.handle_endtag(tag)

    def handle_data(self, text):
        if self.active:
            self.text.append(text)
            if text.strip():
                self.events.append(('text', text))

    @property
    def normalized_text(self):
        return ' '.join(''.join(self.text).split())

def dates(root):
    return [e.text for e in root.iter() if e.tag in (ATOM + 'published', ATOM + 'updated')]

def digest_payload(content):
    prefix = '<div class="feed-content">\n  <p><em>'
    assert content.startswith(prefix)
    start = content.index('</em></p>\n  ', len(prefix)) + len('</em></p>\n  ')
    end = content.rindex('\n  <hr/>')
    return hashlib.sha256(content[start:end].encode()).hexdigest()[:16]

old = ET.fromstring(subprocess.check_output(['git', 'show', BASE + ':feed.xml'], cwd=ROOT))
candidate = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'feed.xml'
new = ET.fromstring(candidate.read_bytes())
assert dates(old) == dates(new), 'Feed or entry dates changed'
oe, ne = old.findall(ATOM + 'entry'), new.findall(ATOM + 'entry')
assert len(oe) == len(ne) == 11
names = ['licc-blueprint', 'licc', 'smart-assets', 'competitive-topologies', 'sez-stack',
         'sez-in-a-box', 'smart-buildings', 'momentum-monograph', 'prefabricated-construction', 'archai', 'moxie']
report = {'candidate': str(candidate), 'dates_preserved': True, 'entries': {}}
for name, a, b in zip(names, oe, ne):
    assert a.findtext(ATOM + 'id') == b.findtext(ATOM + 'id'), name + ': id changed'
    assert ET.tostring(a.find(ATOM + 'author')) == ET.tostring(b.find(ATOM + 'author'))
    ac, bc = a.findtext(ATOM + 'content'), b.findtext(ATOM + 'content')
    ab, bb = Body(ac), Body(bc)
    assert ab.images == bb.images, name + ': image tag/payload changed'
    old_external = Counter(x for x in ab.links if not x.startswith('#'))
    new_external = Counter(x for x in bb.links if not x.startswith('#'))
    record = {
        'images_preserved': len(bb.images),
        'removed_external_hrefs': list((old_external - new_external).elements()),
        'added_external_hrefs': list((new_external - old_external).elements()),
        'duplicate_ids': [x for x, count in Counter(bb.ids).items() if count > 1],
        'broken_fragments': [x for x in bb.links if x.startswith('#') and unquote(x[1:]) not in bb.ids],
    }
    expected_digest = 'urn:sha256:' + digest_payload(bc)
    assert b.findtext(DC + 'identifier') == expected_digest, name + ': content digest mismatch'
    record['digest_verified'] = expected_digest
    source = ROOT / (name + '.html')
    if name == 'sez-in-a-box':
        source = ROOT / 'editorial-reports' / 'sez-in-a-box-accepted-source.html'
    if source.exists():
        sb = Body(source.read_text())
        assert sb.normalized_text == bb.normalized_text, name + ': prose differs from accepted source'
        assert [e for e in sb.events if e[0] != 'text'] == [e for e in bb.events if e[0] != 'text'], name + ': element structure differs'
        record['source_prose_and_structure_match'] = True
    else:
        record['source_prose_and_structure_match'] = 'MISSING ACCEPTED SOURCE'
    report['entries'][name] = record
out = ROOT / 'editorial-reports' / 'final-feed-verification.json'
out.write_text(json.dumps(report, indent=2) + '\n')
print(json.dumps(report, indent=2))
