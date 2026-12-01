#!/usr/bin/env python3
"""Generate photoreal concept renders for the Sightline AI deck via the OpenAI Images API.

Images are cached in ./assets/photos — an existing file is never regenerated unless you
pass --force (or delete it). build_deck.py picks these files up automatically and falls
back to the schematic-only layout when they are missing.

API key: set the OPENAI_API_KEY environment variable before running, e.g.

    export OPENAI_API_KEY="sk-..."        # macOS / Linux
    setx OPENAI_API_KEY "sk-..."          # Windows (then open a new terminal)

Usage:
    python3 generate_images.py            # generate any missing images
    python3 generate_images.py --force    # regenerate all
    python3 generate_images.py hero_pod   # (re)generate just one, by name
"""

import argparse
import base64
import os
import sys
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
PHOTOS = ROOT / "assets" / "photos"
API_URL = "https://api.openai.com/v1/images/generations"
MODEL = os.environ.get("OPENAI_IMAGE_MODEL", "gpt-image-2")  # override if your account differs

STYLE = ("Photorealistic, cinematic, shallow depth of field, deep slate-blue and charcoal "
         "colour grade with warm amber accent light, premium tech-brand product photography. "
         "No text, no logos, no watermarks, no brand names.")

IMAGES = {
    # Title slide (right half, fades into the slide background on its left edge)
    "hero_pod": {
        "size": "1536x1024",
        "prompt": (
            "Studio product shot of a matte black full-face motorcycle helmet in three-quarter "
            "side view, facing right. Clipped to the rear side of the shell is a small, sleek, "
            "palm-sized matte charcoal sensor pod (about the size of an action-camera mount) "
            "with a tiny glossy camera lens on its front edge and a thin glowing amber status "
            "light. The helmet's clear outer visor is unmodified. Dark slate gradient "
            "background, soft rim lighting, subtle amber glow reflected on the shell. "
            "The helmet occupies the right two-thirds of the frame, with empty dark space on "
            "the left. " + STYLE),
    },
    # Challenge slide (wide strip under the street map)
    "street_couriers": {
        "size": "1536x1024",
        "prompt": (
            "Dense city street at dusk seen from a low angle: several food-delivery couriers "
            "on electric scooters and e-bikes filtering between cars and a parked white box "
            "truck near an intersection. Wet asphalt reflecting amber streetlights and red "
            "brake lights, slight motion blur on traffic, tense crowded atmosphere. Faces not "
            "identifiable, riders wear generic plain helmets and plain jackets. " + STYLE),
    },
}


def generate(name, spec, key):
    print(f"  generating {name} ({spec['size']}) …", flush=True)
    resp = requests.post(
        API_URL,
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
        json={"model": MODEL, "prompt": spec["prompt"], "size": spec["size"],
              "quality": "high", "n": 1},
        timeout=300,
    )
    if resp.status_code != 200:
        try:
            msg = resp.json().get("error", {}).get("message", resp.text)
        except ValueError:
            msg = resp.text
        raise RuntimeError(f"{name}: HTTP {resp.status_code} — {msg}")
    data = resp.json()["data"][0]
    if "b64_json" in data:
        raw = base64.b64decode(data["b64_json"])
    else:  # some models return a temporary URL instead
        raw = requests.get(data["url"], timeout=120).content
    out = PHOTOS / f"{name}.png"
    out.write_bytes(raw)
    print(f"  wrote {out.relative_to(ROOT)}")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("names", nargs="*", help=f"subset of: {', '.join(IMAGES)}")
    ap.add_argument("--force", action="store_true", help="regenerate even if cached")
    args = ap.parse_args()

    key = os.environ.get("OPENAI_API_KEY", "").strip()
    if not key:
        sys.exit("OPENAI_API_KEY is not set. Run:  export OPENAI_API_KEY=\"sk-...\"  "
                 "and try again.")

    unknown = set(args.names) - set(IMAGES)
    if unknown:
        sys.exit(f"Unknown image name(s): {', '.join(sorted(unknown))}")

    PHOTOS.mkdir(parents=True, exist_ok=True)
    targets = args.names or list(IMAGES)
    failed = 0
    for name in targets:
        if (PHOTOS / f"{name}.png").exists() and not (args.force or args.names):
            print(f"  cached  {name} (use --force to regenerate)")
            continue
        try:
            generate(name, IMAGES[name], key)
        except Exception as exc:  # keep going so one bad prompt doesn't block the rest
            failed += 1
            print(f"  FAILED  {exc}", file=sys.stderr)
    print("Done. Now run:  python3 build_deck.py")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
