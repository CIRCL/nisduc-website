# NIS Directive User Community

The [NISDUC website](https://www.nisduc.eu/) is built with Hugo. Pages live in `content/` and share the responsive layouts in `layouts/`. The conference archive includes the original programs, speaker biographies, venues, side events, presentation downloads, and photo galleries.

Prebuilt is available at [https://circl.github.io/nisduc-website/](https://circl.github.io/nisduc-website/)

## Develop locally

Use Hugo 0.147.9 and Python 3. No package installation is needed for the site check. On Linux, the following commands install the pinned Hugo release in a local directory and start the development server.

```sh
bash scripts/install-hugo.sh "$PWD/.tools/hugo"
.tools/hugo/hugo server --bind 127.0.0.1 --port 1313 --disableFastRender
```

On other platforms, install [Hugo](https://gohugo.io/installation/) 0.147.9 and run the same server command with `hugo` on your PATH.

Build and test the site before opening a pull request.

```sh
.tools/hugo/hugo --panicOnWarning
python3 tests/check_site.py public --base-url https://www.nisduc.eu/
```

## Edit content and preserve links

- Keep the explicit `url` in each page's Markdown front matter. The old `.html` addresses, directory redirects, and conference anchors are covered by the site check.
- Edit `data/navigation.json` to update the section menus. Keep each conference's subpages in its own directory below `content/`. The 2025 conference uses the historical `forth-conference/` URL for its subpages.
- Add media and documents below `static/`, mirroring the URL they should use. Original 2024 gallery photos are in `assets/archive/`. Hugo generates JPEGs up to 2,400 pixels wide or tall at the original photo URLs so the built site fits within GitHub Pages' limit.
- Use Markdown for prose and simple tables. Some archived tables use merged rows or columns and use HTML within their Markdown page to preserve that structure. The optional speaker scripts remain available under `scripts/`.

## Deploy with GitHub Pages

In the repository's **Settings → Pages**, select **GitHub Actions** as the source. The workflow tests pull requests. A push to `main` or a manual run on `main` builds using the URL supplied by Pages, checks that build, and deploys the same artifact if the checks pass.

Set the Pages custom domain and DNS to serve the site at `www.nisduc.eu` when switching production hosting. The workflow supports the default GitHub Pages project URL as well.
