"""Keep stored block results small: attachments travel as links.

hydrate(doc): download every raw attachment that has a url but no contents (in memory).
strip(doc):   before a block hands its result on, drop the contents of every attachment
              that still has a url, so the next block can fetch it again.
"""
import base64

try:
    import requests
except Exception:          # pragma: no cover
    requests = None


def _items(doc):
    v = doc.get("raw_attachments")
    if isinstance(v, list):
        for a in v:
            if isinstance(a, dict):
                yield a


def hydrate(doc, log=print):
    n = 0
    if not isinstance(doc, dict) or requests is None:
        return n
    for a in _items(doc):
        if a.get("url") and not a.get("data_base64"):
            try:
                r = requests.get(a["url"], timeout=120)
                r.raise_for_status()
                a["data_base64"] = base64.b64encode(r.content).decode("ascii")
                a["size_bytes"] = len(r.content)
                n += 1
            except Exception as exc:
                a["fetch_error"] = "%s: %s" % (type(exc).__name__, str(exc)[:160])
                log("WARN: could not download %s: %s" % (a.get("filename"), a["fetch_error"]))
    if n:
        log("attachments downloaded: %d" % n)
    return n


def strip(doc):
    """In place. Returns the number of attachment bodies dropped."""
    n = 0

    def walk(o):
        nonlocal n
        if isinstance(o, dict):
            if o.get("data_base64") and o.get("url"):
                o.pop("data_base64", None)
                o["file_path"] = None
                n += 1
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)

    walk(doc)
    return n
