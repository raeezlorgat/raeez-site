from pathlib import Path
import re, html, difflib, subprocess, sys

name = sys.argv[1]
new_path = Path(sys.argv[2])
base = subprocess.check_output(['git', 'show', '0c6e455ae59e8fd1c63be309cd073696babe18a9:' + name]).decode()
new = new_path.read_text()
def blocks(source):
    source = re.sub(r'<(script|style)\b[^>]*>.*?</\1>', '', source, flags=re.S)
    texts = []
    for match in re.finditer(r'<(p|h[1-6]|li|td|th)\b[^>]*>(.*?)</\1>', source, re.S):
        text = html.unescape(re.sub(r'<[^>]+>', ' ', match[2]))
        text = ' '.join(text.split())
        if text: texts.append(text)
    return texts
old_blocks, new_blocks = blocks(base), blocks(new)
for tag, a, b, c, d in difflib.SequenceMatcher(None, old_blocks, new_blocks, autojunk=False).get_opcodes():
    if tag == 'equal': continue
    print(f'\n--- {name}: blocks {a+1}:{b} → {c+1}:{d} ({tag})')
    for text in old_blocks[a:b]: print('BEFORE:', text)
    for text in new_blocks[c:d]: print('AFTER:', text)
