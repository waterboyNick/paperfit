"""Shared stable reference-key validation, including explicit citation clusters."""
import re

ID = re.compile(r'^[A-Za-z][A-Za-z0-9_]{0,36}$')

def citation_keys(value):
    keys = [value] if isinstance(value, str) else value
    if not isinstance(keys, list) or not keys or not all(isinstance(k, str) and ID.fullmatch(k) for k in keys) or len(keys) != len(set(keys)):
        raise ValueError("Invalid or duplicate citation key in group")
    return tuple(keys)

def cluster_key(value):
    return ",".join(citation_keys(value))

def validate_rendered_cluster(text, numbers):
    """A rendered numeric citation must contain exactly its bound numbers."""
    if not isinstance(text, str) or not re.fullmatch(r'\[\s*[0-9]+(?:\s*(?:,|[-–—])\s*[0-9]+)*\s*\]', text):
        raise ValueError("Unsupported numeric citation rendering")
    out=[]
    for part in text[1:-1].split(","):
        ends=re.split(r'[-–—]',part.strip())
        if len(ends)==1:
            out.append(int(ends[0]))
        elif len(ends)==2:
            a,b=map(int,ends)
            if not 1<=a<=b or b-a>2000:
                raise ValueError("Invalid citation number range")
            out.extend(range(a,b+1))
        else:
            raise ValueError("Invalid citation number range")
    if sorted(out)!=sorted(numbers):
        raise ValueError("Citation rendering differs from stable reference targets")
    return text
