#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fetch an X post (article or short post) and download its images in reading order.

Usage:
    python fetch_x.py <x-url> --out-dir <work-dir>

Outputs inside <work-dir>:
    raw.json       full fxtwitter API response
    cover.jpg      article cover image, when present
    read-1.jpg ... inline images in reading order
    manifest.json  title, kind, image list, paragraph count
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import urllib.request

API = "https://api.fxtwitter.com"
UA = "Mozilla/5.0"


def fetch_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=40) as resp:
        return json.loads(resp.read().decode("utf-8"))


def parse_target(raw_url):
    s = raw_url.strip().rstrip("/")
    marker = "status/"
    if marker not in s:
        raise ValueError("Expected an X status URL containing /status/<id>")
    tail = s.split(marker, 1)[1].split("?", 1)[0].split("/", 1)[0]
    parts = s.split("x.com/", 1)[-1].split("/")
    handle = parts[0] if parts and parts[0] else ""
    if not handle.isalnum() and "_" not in handle:
        raise ValueError("Cannot determine account handle from URL")
    return handle, tail


def download_image(url, dest):
    """Try proxy variants first; fail loudly if none yields a valid JPEG."""
    if shutil.which("curl") is None:
        raise RuntimeError("curl is required to download images through the proxy")
    variants = [
        "https://images.weserv.nl/?url=" + url + "&w=1280&output=jpg&q=82",
        "https://images.weserv.nl/?url=" + url,
        url,
    ]
    errors = []
    for variant in variants:
        proc = subprocess.run(
            ["curl", "-sL", "--max-time", "45", "-A", UA, "-o", dest,
             "-w", "%{http_code}", variant],
            capture_output=True, text=True,
        )
        code = proc.stdout.strip()
        try:
            with open(dest, "rb") as f:
                head = f.read(3)
            size = os.path.getsize(dest)
        except OSError:
            head, size = b"", 0
        if code == "200" and head == b"\xff\xd8\xff" and size > 2000:
            return size
        errors.append(f"{variant[:90]} -> HTTP {code}, {size} bytes")
    raise RuntimeError("Image download failed; tried:\n  " + "\n  ".join(errors))


def ordered_media_ids(article):
    blocks = article["content"]["blocks"]
    entity_map = {}
    for e in article["content"]["entityMap"]:
        entity_map[e["key"]] = e["value"]
        entity_map[str(e["key"])] = e["value"]
    ids = []
    for b in blocks:
        for er in b.get("entityRanges") or []:
            ent = entity_map.get(er.get("key")) or entity_map.get(str(er.get("key")))
            if ent and ent.get("type") == "MEDIA":
                for item in (ent.get("data") or {}).get("mediaItems") or []:
                    ids.append(item["mediaId"])
    return ids


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("url", help="X status URL")
    ap.add_argument("--out-dir", required=True, help="working directory")
    args = ap.parse_args()

    handle, status_id = parse_target(args.url)
    data = fetch_json(f"{API}/{handle}/status/{status_id}")
    if data.get("code") != 200 or "tweet" not in data:
        raise RuntimeError(f"API error: {data.get('code')} {data.get('message')}")
    tweet = data["tweet"]
    article = tweet.get("article")

    os.makedirs(args.out_dir, exist_ok=True)
    raw_path = os.path.join(args.out_dir, "raw.json")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    files = []
    cover_file = None
    if article:
        title = article.get("title") or ""
        order = ordered_media_ids(article)
        id_to_url = {m["media_id"]: m["media_info"]["original_img_url"]
                     for m in article.get("media_entities", [])}
        for idx, mid in enumerate(order, 1):
            if mid not in id_to_url:
                raise RuntimeError(f"Missing image URL for mediaId {mid}")
            dest = os.path.join(args.out_dir, f"read-{idx}.jpg")
            size = download_image(id_to_url[mid], dest)
            files.append(os.path.basename(dest))
            print(f"read-{idx}.jpg  {size} bytes")
        cover = (article.get("cover_media") or {}).get("media_info", {}).get("original_img_url")
        if cover:
            dest = os.path.join(args.out_dir, "cover.jpg")
            size = download_image(cover, dest)
            cover_file = "cover.jpg"
            print(f"cover.jpg  {size} bytes")
        paragraphs = len(article["content"]["blocks"])
    else:
        title = (tweet.get("text") or "").strip().splitlines()[0][:60]
        paragraphs = len([l for l in (tweet.get("text") or "").splitlines() if l.strip()])

    manifest = {
        "url": args.url,
        "kind": "article" if article else "short",
        "title": title,
        "images": files,
        "cover": cover_file,
        "paragraphs": paragraphs,
        "raw": "raw.json",
    }
    with open(os.path.join(args.out_dir, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    print("MANIFEST", json.dumps(manifest, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
