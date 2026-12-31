"""TLPA numeric to Taiwanese Romanization. Reject unsupported inputs."""
import re
import unicodedata

SUP = '⁰¹²³⁴⁵⁶⁷⁸⁹'
def parse(value):
    s = unicodedata.normalize('NFD',value.lower().strip())
    marks = dict(zip('\u0301\u0300\u0302\u0304\u030d','23578'))
    tones = [marks.get(c,c.translate(str.maketrans(SUP,'0123456789'))) for c in s if c in marks or c.isdigit()]
    root = ''.join(c for c in s if c not in marks and not c.isdigit())
    if len(tones)>1 or not re.fullmatch('[a-z]+',root):
        raise ValueError(value)
    stop = root.endswith(('p','t','k','h'))
    t = tones[0] if tones else ('4' if stop else '1')
    if t not in ('48' if stop else '12357'):
        raise ValueError(value)
    return root,t

def render(tlpa,tailo,change):
    root,t = parse(tlpa)
    root = re.sub('^c','tsh',re.sub('^z','ts',root))
    if parse(tailo)!=(root,t):
        raise ValueError((tlpa,tailo,root,t))
    new = dict(zip('1235748','7127323' if root.endswith('h') else '7127384'))[t]
    return root+SUP[int(t)]+('⁻'+SUP[int(new)] if change else '')

