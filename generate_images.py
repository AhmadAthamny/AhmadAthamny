#!/usr/bin/env python3
"""Generate photoreal concept renders for the Sightline AI deck via the OpenAI Images API.

Images are cached in ./assets/photos — an existing file is never regenerated unless you
pass --force or name it explicitly. Images with a "ref" are produced with the edits
endpoint from the referenced image, so the device design stays consistent across shots.
build_deck.py picks these files up automatically.

API key: set the OPENAI_API_KEY environment variable before running, e.g.

    export OPENAI_API_KEY="sk-..."        # macOS / Linux
    setx OPENAI_API_KEY "sk-..."          # Windows (then open a new terminal)

Usage:
    python3 generate_images.py                  # generate any missing images
    python3 generate_images.py --force          # regenerate all
    python3 generate_images.py hero_device      # (re)generate just the named image(s)
"""

import argparse
import base64
import os
import sys
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
PHOTOS = ROOT / "assets" / "photos"
API = "https://api.openai.com/v1/images"
MODEL = os.environ.get("OPENAI_IMAGE_MODEL", "gpt-image-2")  # override if your account differs

DEVICE = (
    "a compact, low-profile helmet sensor pod about the size of a matchbox (8 cm long, "
    "4 cm wide, 2.5 cm tall) with a smooth rounded aerodynamic pebble-like shape, matte "
    "graphite-black body and a thin glowing amber light strip along its top edge; a small "
    "round glossy fisheye camera lens at the front end and an identical lens at the rear "
    "end; below each lens a flat smooth dark-tinted rectangular radar window; a row of four "
    "tiny microphone pinholes on each side; it sits on a slim low-profile quick-release "
    "breakaway base clip")

LIGHT = ("Clean bright light-grey seamless studio background, soft diffused daylight, "
         "gentle natural shadow, premium minimalist consumer-electronics product "
         "photography, photorealistic, high detail.")

NO_TEXT = "Absolutely no text, letters, numbers, logos, labels or watermarks anywhere."

IMAGES = {
    # Title slide: the device is the hero, mounted on the crown of a helmet
    "hero_device": {
        "size": "1536x1024",
        "prompt": (
            f"Close-up product photograph of {DEVICE}, mounted on the top centre (crown) of "
            "a glossy white full-face motorcycle helmet. The pod is the hero of the image: "
            "large, razor-sharp and placed in the right half of the frame, seen in a "
            "three-quarter front view so the front lens, radar window and amber light strip "
            "are clearly visible. Only the upper curve of the helmet is in frame, falling "
            "into soft focus below the pod. The left third of the frame is empty background. "
            f"{LIGHT} {NO_TEXT}"),
    },
    # Solution 2a: the same device from every side
    "device_views": {
        "size": "1536x1024",
        "ref": "hero_device",
        "prompt": (
            "Industrial-design product sheet of the exact same sensor pod shown in the "
            "reference image (same shape, materials, lenses, radar windows, amber strip and "
            "clip), WITHOUT the helmet. Show it four times, evenly spaced on one clean "
            "light-grey background in a neat 2x2 grid: top-left a straight front view "
            "(front lens and radar window), top-right a straight rear view (rear lens and "
            "radar window), bottom-left a straight side profile view (microphone pinholes "
            "and breakaway clip), bottom-right a top-down view. Identical scale and lighting "
            f"for all four, generous spacing, studio product render. {NO_TEXT}"),
    },
    # Solution 2b: exploded view
    "exploded_view": {
        "size": "1024x1536",
        "ref": "hero_device",
        "prompt": (
            "Exploded-view technical product render of the exact same sensor pod shown in "
            "the reference image, WITHOUT the helmet. Its components float apart vertically "
            "in one clean, evenly spaced stack, top to bottom: (1) the matte graphite top "
            "shell with the amber light strip; (2) two tiny fisheye camera modules, one at "
            "each end; (3) two small square radar circuit boards with gold antenna patterns, "
            "one facing forward and one facing backward; (4) the main circuit board with a "
            "square AI processor chip and four tiny microphones; (5) a flat rectangular "
            "lithium battery; (6) the base plate with the quick-release breakaway clip. "
            f"Thin faint guide lines between parts. {LIGHT} {NO_TEXT}"),
    },
    # Solution 2c: what the AI model perceives (surround view)
    "surround_view": {
        "size": "1536x1024",
        "prompt": (
            "A clean 3D digital visualization in the style of a modern car's self-driving "
            "display, light theme: a bird's-eye perspective of a city intersection rendered "
            "in soft white and light-grey tones with simple clean lane lines and crosswalks. "
            "In the centre, a motorcycle with its rider rendered as a smooth stylized white "
            "3D model, with faint concentric sensing rings around it. Surrounding traffic "
            "rendered as smooth simplified translucent grey 3D shapes: several cars, a "
            "delivery van, a bus, two cyclists and a few pedestrians on the sidewalks. One "
            "car approaching fast from the right side is highlighted in glowing red with a "
            "motion trail; one van close behind the rider is highlighted in amber. "
            f"Minimalist, elegant, futuristic UI aesthetic, soft shadows. {NO_TEXT}"),
    },
    # Demo: rider's point of view through the visor, alert visible
    "pov_alert": {
        "size": "1536x1024",
        "prompt": (
            "First-person point of view from inside a motorcycle helmet on a sunny day, "
            "looking through the clear visor at a city four-way intersection directly ahead. "
            "The soft dark edges of the helmet's eye opening frame the image. The traffic "
            "light ahead for the rider is green. From the side street on the right, a dark "
            "sedan is speeding toward the intersection, about to run its red light, with "
            "slight motion blur. Floating just above the rider's line of sight, slightly "
            "right of centre, is a single small glowing translucent amber chevron arrow "
            "pointing to the right, like a minimal heads-up display hologram. The rider's "
            "gloved hands rest on the motorcycle handlebars at the bottom of the frame. "
            f"Photorealistic, bright daylight, sharp. {NO_TEXT}"),
    },
    # Demo: outside / aerial view of the same scene
    "aerial_scene": {
        "size": "1536x1024",
        "prompt": (
            "High-angle aerial drone photograph of a sunny city four-way intersection. A "
            "motorcycle rider wearing a white full-face helmet with a small black sensor pod "
            "on top is braking and stopped just before the crosswalk on the road coming from "
            "the bottom of the frame, with a green traffic light. A dark sedan is speeding "
            "through the intersection from right to left, running its red light, with motion "
            "blur. Pedestrians waiting on the corners, crosswalk stripes, a few parked cars, "
            "street trees. Clear uncluttered composition: the rider in the lower centre, the "
            f"speeding car in the centre-right. Photorealistic, bright daylight. {NO_TEXT}"),
    },
    # Challenge slide: daytime courier traffic
    "street_day": {
        "size": "1536x1024",
        "prompt": (
            "Busy city street on a bright sunny day seen from a low angle behind traffic: "
            "several food-delivery couriers on electric scooters and e-bikes with insulated "
            "delivery boxes filtering closely between cars, a bus and a parked white box "
            "truck near an intersection. Tense, crowded, realistic urban atmosphere, natural "
            "daylight, slight motion blur on traffic. Riders seen from behind, faces not "
            "visible, plain generic helmets and jackets. Photorealistic, editorial style. "
            f"{NO_TEXT}"),
    },
}


def _error(resp, name):
    try:
        msg = resp.json().get("error", {}).get("message", resp.text)
    except ValueError:
        msg = resp.text
    return RuntimeError(f"{name}: HTTP {resp.status_code} — {msg}")


def _save(resp, name):
    data = resp.json()["data"][0]
    raw = (base64.b64decode(data["b64_json"]) if "b64_json" in data
           else requests.get(data["url"], timeout=120).content)
    out = PHOTOS / f"{name}.png"
    out.write_bytes(raw)
    print(f"  wrote {out.relative_to(ROOT)}")


def generate(name, spec, key):
    headers = {"Authorization": f"Bearer {key}"}
    ref = spec.get("ref")
    print(f"  generating {name} ({spec['size']}{', from ' + ref if ref else ''}) …", flush=True)
    if not ref:
        resp = requests.post(f"{API}/generations", headers=headers, timeout=300, json={
            "model": MODEL, "prompt": spec["prompt"], "size": spec["size"],
            "quality": "high", "n": 1})
    else:
        ref_path = PHOTOS / f"{ref}.png"
        if not ref_path.exists():
            raise RuntimeError(f"{name}: needs {ref_path.name} first — generate '{ref}'")
        form = {"model": MODEL, "prompt": spec["prompt"], "size": spec["size"],
                "quality": "high", "n": "1", "input_fidelity": "high"}
        for attempt in (1, 2):
            with open(ref_path, "rb") as fh:
                resp = requests.post(f"{API}/edits", headers=headers, timeout=300, data=form,
                                     files={"image": (ref_path.name, fh, "image/png")})
            if resp.status_code == 400 and "input_fidelity" in resp.text and attempt == 1:
                form.pop("input_fidelity")  # model doesn't support it; retry without
                continue
            break
    if resp.status_code != 200:
        raise _error(resp, name)
    _save(resp, name)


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
    failed = 0
    for name in args.names or list(IMAGES):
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
