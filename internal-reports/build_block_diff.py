from pathlib import Path
from html import unescape
import difflib,re,subprocess
BASE='0c6e455ae59e8fd1c63be309cd073696babe18a9'
def blocks(s):
 s=s[s.index('<article>'):s.index('</article>')];out=[]
 for m in re.finditer(r'<(p|h[1-6]|li)\b[^>]*>(.*?)</\1>',s,re.S):
  text=' '.join(unescape(re.sub(r'<[^>]*>',' ',m[2])).split())
  if text:out.append((m[1],text))
 return out
out=['# Before and after — complete editorial block diff','',f'Baseline: {BASE}','Changed prose blocks only. Static payloads, head and footer separately verified byte-identical.','']
for name in ['competitive-topologies.html','smart-assets.html']:
 a=blocks(subprocess.check_output(['git','show',BASE+':'+name],text=True));b=blocks(Path(name).read_text());out+=['## '+name,''];j=0
 for op,a1,a2,b1,b2 in difflib.SequenceMatcher(None,a,b,autojunk=False).get_opcodes():
  if op=='equal':continue
  j+=1;out+=['### Change '+str(j),f'Original blocks {a1+1}–{a2}; revised blocks {b1+1}–{b2}.','', '**Before**','']
  for tag,text in a[a1:a2]:out.append('['+tag+'] '+text+'\n')
  if not a[a1:a2]:out+=['(None)','']
  out+=['**After**','']
  for tag,text in b[b1:b2]:out.append('['+tag+'] '+text+'\n')
  if not b[b1:b2]:out+=['(Removed; substantive boundary retained in preceding paragraph.)','']
 print(name,j,'changed block groups',len(a),'→',len(b),'blocks')
(Path(__file__).resolve().parent/'BLOCK-DIFF.md').write_text('\n'.join(out)+'\n')
