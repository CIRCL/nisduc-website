#!/usr/bin/env python3
"""Check all migrated routes, redirects, legacy anchors, and internal references."""

import argparse
from html.parser import HTMLParser
import json
from pathlib import Path
import re
from urllib.parse import unquote, urljoin, urlsplit

ROOT = Path(__file__).resolve().parents[1]
PAGES_LIMIT = 1_000_000_000


class Page(HTMLParser):
    def __init__(self, path):
        super().__init__(convert_charrefs=True)
        self.anchors = set()
        self.references = []
        self.redirect = None
        self.content = False
        self.feed(path.read_text(encoding="utf-8"))
        self.close()

    def handle_starttag(self, tag, attributes):
        attributes = dict(attributes)
        if attributes.get("id"):
            self.anchors.add(attributes["id"])
        if tag == "a" and attributes.get("name"):
            self.anchors.add(attributes["name"])
        if tag == "main" and attributes.get("id") == "page-content":
            self.content = True
        if tag == "meta" and attributes.get("http-equiv", "").lower() == "refresh":
            match = re.search(r";\s*url\s*=\s*(.+)", attributes.get("content", ""), re.I)
            if match:
                self.redirect = match[1]
                self.references.append(self.redirect)
        for attribute in ("href", "src"):
            if attributes.get(attribute):
                self.references.append(attributes[attribute])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--base-url", required=True, help="The same base URL used by Hugo.")
    args = parser.parse_args()
    base_url = args.base_url.rstrip("/") + "/"
    base = urlsplit(base_url)

    published = {
        file.relative_to(args.directory).as_posix(): file
        for file in args.directory.rglob("*")
        if file.is_file()
    }
    # The historical speaker-generator output consists of legacy HTML snippets.
    pages = {
        name: Page(file)
        for name, file in published.items()
        if name.endswith(".html") and not name.startswith("scripts/2026/output/")
    }
    errors = []

    def resolve(source, ref):
        url = urlsplit(urljoin(urljoin(base_url, source), ref))
        if (url.scheme, url.netloc) != (base.scheme, base.netloc):
            return None, None
        path = unquote(url.path)
        if not path.startswith(base.path):
            errors.append(f"{source}: {ref!r} leaves the site base path")
            return None, None
        relative = path.removeprefix(base.path)
        candidates = [relative] if relative else []
        if not relative or relative.endswith("/"):
            candidates.append(relative + "index.html")
        else:
            candidates.extend((relative + "/index.html", relative + ".html"))
        for candidate in candidates:
            if candidate in published:
                return candidate, unquote(url.fragment)
        errors.append(f"{source}: missing target {ref!r}")
        return None, None

    legacy = json.loads((ROOT / "tests/legacy-routes.json").read_text(encoding="utf-8"))
    for name, expected in legacy.items():
        page = pages.get(name)
        if page is None:
            errors.append(f"Missing legacy page {name}")
            continue
        if "redirect" in expected:
            destination = urljoin(base_url, expected["redirect"].lstrip("/"))
            if not page.redirect or urljoin(urljoin(base_url, name), page.redirect) != destination:
                errors.append(f"{name}: expected redirect to {expected['redirect']}")
        else:
            if not page.content:
                errors.append(f"{name}: missing main content")
            for anchor in set(expected["anchors"]) - page.anchors:
                errors.append(f"{name}: missing legacy anchor #{anchor}")

    for source, page in pages.items():
        for ref in page.references:
            target, fragment = resolve(source, ref)
            if not fragment or target not in pages:
                continue
            visited = {target}
            while target in pages and pages[target].redirect:
                target, _ = resolve(target, pages[target].redirect)
                if target in visited:
                    errors.append(f"{source}: redirect cycle for {ref!r}")
                    break
                visited.add(target)
            if target in pages and fragment not in pages[target].anchors:
                errors.append(f"{source}: missing fragment in {ref!r}")

    archive = ROOT / "assets/archive"
    photos = [source.relative_to(archive).as_posix() for source in archive.rglob("*.jpg")]
    for name in photos:
        if name not in published:
            errors.append(f"Missing full-size photo URL {name}")
        elif published[name].stat().st_size == 0:
            errors.append(f"Empty photograph {name}")

    size = sum(file.stat().st_size for file in published.values())
    if size >= PAGES_LIMIT:
        errors.append(f"Published output is {size:,} bytes and exceeds the GitHub Pages limit")

    if errors:
        print("\n".join(sorted(set(errors))))
        return 1
    print(
        f"Checked {len(legacy)} legacy routes, {len(pages)} HTML pages, "
        f"{sum(len(page.references) for page in pages.values()):,} references, "
        f"and {len(photos)} archived photo URLs. Site size: {size / 1_000_000:.1f} MB."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
