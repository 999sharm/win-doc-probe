#!/usr/bin/env python3
"""Download a GitHub API URL that 302-redirects to blob storage (no auth on the redirect)."""
import sys
import urllib.request

from gh import token


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def fetch_api_url(url, dest):
    req = urllib.request.Request(url)
    req.add_header("Authorization", "Bearer " + token())
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("User-Agent", "katya-hub")
    opener = urllib.request.build_opener(NoRedirect)
    try:
        r = opener.open(req, timeout=120)
        data, status, loc = r.read(), r.status, None
    except urllib.error.HTTPError as e:
        data, status, loc = e.read(), e.code, e.headers.get("Location")
    print("api status", status, "location:", bool(loc), "bytes", len(data))
    if loc:
        req2 = urllib.request.Request(loc)
        req2.add_header("User-Agent", "katya-hub")
        with urllib.request.urlopen(req2, timeout=180) as r2:
            data = r2.read()
    with open(dest, "wb") as f:
        f.write(data)
    print("saved", dest, len(data), "bytes")


if __name__ == "__main__":
    fetch_api_url(sys.argv[1], sys.argv[2])
