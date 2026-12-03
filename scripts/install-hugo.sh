#!/usr/bin/env bash
set -euo pipefail

version=0.147.9
destination=${1:?Usage: bash scripts/install-hugo.sh DESTINATION}
case "$(uname -s):$(uname -m)" in
  Linux:x86_64)
    platform=linux-amd64
    checksum=96d367bc839b170cfc34470e41844594f4b7846a39e87850b2cb1f8c81b0d11b
    ;;
  Linux:aarch64)
    platform=linux-arm64
    checksum=f95b663657b2710fc6993aa1b31dd80cfeef57e79c37f6997ab9586a2c5e4987
    ;;
  *)
    printf 'Install Hugo v%s for this platform from https://gohugo.io/installation/\n' "$version" >&2
    exit 1
    ;;
esac

if [[ -x "$destination/hugo" ]] && [[ "$("$destination/hugo" version)" == "hugo v$version-"* ]]; then
  exit 0
fi

scratch=$(mktemp -d)
trap 'rm -rf "$scratch"' EXIT
archive="hugo_${version}_${platform}.tar.gz"
curl --fail --silent --show-error --location \
  "https://github.com/gohugoio/hugo/releases/download/v$version/$archive" \
  --output "$scratch/$archive"
(cd "$scratch" && printf '%s  %s\n' "$checksum" "$archive" | sha256sum --check)
tar -xzf "$scratch/$archive" -C "$scratch" hugo
install -D -m 0755 "$scratch/hugo" "$destination/hugo"
