#!/usr/bin/env python3
"""Generate photoreal concept images for the RideGuard pitch deck via the OpenAI Images API.

Images are cached in ./assets/photos; an existing file is regenerated only with --force
or when named explicitly. Images with a "ref" use the edits endpoint from the referenced
image so the device design stays consistent. build_deck.js picks the files up.

    export OPENAI_API_KEY="sk-..."
    python3 generate_images.py               # missing images only
    python3 generate_images.py device_rear   # (re)generate named image(s)
"""
import argparse, base64, os, sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import requests

ROOT = Path(__file__).resolve().parent
PHOTOS = ROOT / "assets" / "photos"
API = "https://api.openai.com/v1/images"
MODEL = os.environ.get("OPENAI_IMAGE_MODEL", "gpt-image-2")

NO_TEXT = ("Absolutely no text, letters, numbers, logos, brand names, labels or "
           "watermarks anywhere in the image.")
STUDIO = ("Soft muted slate blue-grey seamless studio background, soft diffused light, "
          "gentle shadow, premium consumer-electronics product photography, photorealistic.")
DEVICE = ("a compact clip-on safety unit about the size of a bike computer: a rounded "
          "rectangular matte graphite body with a slim horizontal light bar on top made of "
          "small LED segments glowing green, amber and red from left to right, one small "
          "round button, and a rubber quick-release strap clamp")

IMAGES = {
    "title_rider": {"size": "1536x1024", "prompt": (
        "Cinematic photo of a food-delivery rider on an electric bike with an insulated "
        "delivery box, riding along a modern Mediterranean city street at blue hour, seen "
        "from behind at a three-quarter angle. A small bright red rear safety light on the "
        "seat post is glowing. Car headlights soft and blurred in the traffic behind. "
        "Palm trees and white low-rise buildings, wet asphalt reflections, cool slate-blue "
        "and teal tones with warm amber accents. Rider's face not visible, generic plain "
        f"helmet and jacket. Composition leaves the left half calm and uncluttered. {NO_TEXT}")},
    "street_scooters": {"size": "1536x1024", "prompt": (
        "Editorial photograph of a busy Mediterranean city street in late afternoon: several "
        "delivery couriers on electric scooters and e-bikes with insulated delivery boxes "
        "squeezing between cars, a city bus and a white van close to an intersection. "
        "Tense, crowded and realistic. White low-rise buildings, a few palm trees, slight "
        "motion blur on traffic, muted cool tones. Riders seen from behind, faces not "
        f"visible, generic helmets. Photorealistic. {NO_TEXT}")},
    "device_handlebar": {"size": "1536x1024", "prompt": (
        f"Close-up product photograph of {DEVICE}, mounted in the centre of the handlebar "
        "of a modern black electric bike. The unit is the hero: large and razor-sharp in "
        "the right half of the frame, three-quarter view so the glowing LED light bar is "
        "clearly visible. Handlebar grips falling into soft focus. The left third of the "
        f"frame is empty background. {STUDIO} {NO_TEXT}")},
    "device_rear": {"size": "1024x1024", "ref": "device_handlebar", "prompt": (
        "Product photograph of the matching rear unit from the same product family as the "
        "device in the reference image: same matte graphite material, rounded shape and "
        "rubber strap clamp, mounted on the seat post of a black electric bike, facing the "
        "camera. Its face has a smooth dark flat radar window in the upper half and a wide "
        "glowing red LED tail light in the lower half. Three-quarter view, razor sharp. "
        f"{STUDIO} {NO_TEXT}")},
    # Slide 6, panel 1: the same handlebar unit, LED bar fully red (warning state)
    "rider_alert": {"size": "1536x1024", "ref": "device_handlebar", "prompt": (
        "The exact same handlebar safety unit, handlebar, camera angle, lighting and slate "
        "blue-grey background as the reference image, but now in its danger-warning state: "
        "EVERY LED segment in the light bar glows bright red (no green, no amber), with a soft "
        "red glow spilling onto the matte graphite body. Move in closer so the unit fills the "
        f"centre of the frame with a little space around it. Photorealistic. {NO_TEXT}")},
    # Slide 6, panel 2: fleet dashboard mockup (flat UI, on-brand colours)
    "fleet_dashboard": {"size": "1536x1024", "prompt": (
        "A clean, flat, modern fleet-safety web dashboard UI mockup shown straight-on, filling "
        "the whole frame, no device frame, no browser chrome. Colour palette strictly: deep "
        "slate navy #34475A sidebar strip on the left with a few simple white line icons, light "
        "grey #E3E8ED page background, off-white #F4F6F8 rounded cards, teal #177E72 accents, "
        "one red #C0433E danger colour. Left two thirds: a simple flat stylised city street map "
        "in light greys with white streets and a thin teal route line, with one large red map "
        "pin. Right third, stacked: (1) an alert card with a red dot and the text "
        "\"Near-miss\" in bold red and below it \"Rider #12 · 08:42\" in dark navy; (2) a "
        "safety score card with a teal circular progress ring around the large bold text "
        "\"82/100\" and the small label \"Score\". Those are the ONLY words in the image: no "
        "other text, no logos, no brand names, no placeholder text. Large, minimal, few "
        "elements, generous spacing, crisp vector style.")},
    # Slide 6, panel 3: stylised city hot-spot map
    "city_hotspots": {"size": "1536x1024", "prompt": (
        "A flat, minimal, stylised top-down city map illustration in vector style, filling the "
        "frame: light grey #E3E8ED city blocks, white streets in an irregular grid, one wider "
        "main avenue running diagonally across the map, a couple of soft teal #177E72 park "
        "blocks and a pale blue-grey river edge. Along the main avenue, four glowing translucent "
        "hot-spot circles of different sizes in red #C0433E and orange #F2A33A, like a heat map "
        "of danger points, the largest one red. Deep slate navy #34475A thin outlines. Clean, "
        "calm, generous spacing, no buildings in 3D, no real city, no map tiles. "
        f"{NO_TEXT}")},
    # Demo slide: exploded view of the REAR radar unit + the separate cabled handlebar unit
    "exploded_view": {"size": "1536x1024", "ref": "device_rear", "prompt": (
        "Use the reference image only to match the design language: the rear unit's matte "
        "dark-graphite rounded body, flat dark radar window and red LED tail light. "
        "A clean, photorealistic exploded-view product render of this compact REAR safety unit "
        "for an e-bike, shown at a three-quarter angle, with its internal layers floating apart "
        "in a vertical stack along one axis, evenly spaced with clear gaps. From top to bottom: "
        "(1) the matte dark-graphite rounded-rectangle front cover of the rear unit, with a "
        "smooth flat dark radar window in its upper half and a wide red LED tail light strip in "
        "its lower half, glowing red; NO buttons and NO green or amber lights on this cover; "
        "(2) a small square flat radar sensor board with a grid of tiny gold antenna patches; "
        "(3) a compact green circuit board with a small square processor chip; (4) a small "
        "metal-shielded cellular modem module with a square ceramic GPS antenna beside it; "
        "(5) a tiny motion-sensor chip on a small board; (6) a slim flat rechargeable battery "
        "pack; (7) a matte dark-graphite rear housing with a rubber seat-post strap mount (not a "
        "handlebar clamp). The vertical stack sits in the right half of the frame. "
        "Separately, a smaller handlebar unit floats LOW and to the LEFT of the stack, level "
        "with the rear housing at the bottom of the frame: a matte dark-graphite rounded square "
        "with a horizontal LED bar glowing green, amber and red from left to right and one round "
        "rubber button, linked to the rear housing by a short thin black cable. It is the only "
        "part with green or amber lights and the only part with a button. Nothing sits to the "
        "right of the stack. Premium industrial-design product render, soft studio lighting, "
        "realistic materials, sharp focus. Smooth slate blue-gray gradient background. Leave "
        "empty space on the left third for labels. No text, no labels, no numbers, no logos, "
        "no watermarks, no people, no hands. Landscape.")},
    # Demo slide (final): the exploded column alone, handlebar unit and cable removed
    "exploded_column": {"size": "1536x1024", "ref": "exploded_view", "prompt": (
        "Edit the reference image: completely remove the small separate handlebar unit at the "
        "lower left (the square with the green-amber-red LED bar and round button) and its black "
        "cable, filling that area with the same smooth slate blue-gray background. Keep the "
        "vertical exploded column on the right EXACTLY as it is, same position, size, parts, "
        "lighting and camera angle. Nothing new added. No text, no labels, no logos.")},
    # Demo slide (final v2): device only, cover and base share one footprint, no mount
    "exploded_device": {"size": "1536x1024", "ref": "exploded_column", "prompt": (
        "Match the reference image's style, colours, lighting, camera angle and slate blue-gray "
        "background, but redesign the exploded device so its enclosure is consistent. "
        "Photorealistic exploded-view product render of ONE compact rounded-square electronic "
        "safety device, three-quarter view from slightly above, its layers floating apart in a "
        "vertical stack along one axis, evenly spaced with clear gaps. EVERY layer lies flat and "
        "horizontal, parallel to the others, seen in the same perspective from slightly above, "
        "centred on the same vertical axis. From top to bottom: (1) TOP COVER / LID: a matte "
        "dark-graphite rounded-square lid lying flat like the other layers (about 7 cm x 7 cm, "
        "1 cm deep, NOT standing upright, NOT facing the camera), its top surface showing a "
        "smooth dark radar window over most of it and a wide red LED tail-light strip glowing "
        "red along its front edge; it is the exact lid of the bottom tray, the same outline, "
        "size and corner radius, drawn in the same perspective; (2) a square radar sensor board with a grid of tiny gold antenna "
        "patches; (3) a green circuit board with a square processor chip; (4) a green board with "
        "a metal-shielded cellular modem and a square ceramic GPS antenna; (5) a tiny "
        "motion-sensor chip on a small green board; (6) a slim flat silver battery pack; "
        "(7) BOTTOM HOUSING: an open matte dark-graphite rounded-square tray with exactly the "
        "SAME outline, size and corner radius as the top cover, so the two halves clearly snap "
        "together into one box; inside the tray, small screw posts. Every internal part is "
        "slightly smaller than the cover and fits within its footprint. The bottom housing is "
        "flat underneath: NO clamp, NO strap, NO mount, NO bracket, NO cable, NO handlebar, no "
        "other objects. The stack sits in the right half of the frame, top cover near the top, "
        "bottom housing well above the bottom edge; the left half is empty background for "
        "labels. Premium industrial-design render, soft studio lighting, realistic materials, "
        "sharp focus. No text, no labels, no numbers, no logos, no watermarks, no people.")},
    # Slide 6 (v3): "The left turn" - the moment BEFORE a near-miss, right-hand traffic
    "solution_scene": {"size": "1536x1024", "prompt": (
        "Top-down bird's-eye view of a city street, rendered as a clean, modern 3D "
        "visualization like a self-driving car display, with soft realistic lighting. Colour "
        "palette: slate navy #34475A asphalt, light grey #E3E8ED sidewalks and building roofs, "
        "teal #177E72 accents, warm amber #F2A33A and red #C0433E for danger. "
        "ROAD: right-hand traffic. One straight road runs from the bottom of the frame to the "
        "top; all traffic on it moves UP the frame. On its right edge is a teal bike lane; "
        "immediately to its left is one car lane going the same way. Near the top of the frame "
        "there is a four-way intersection with a crosswalk, and a side street going off to the "
        "LEFT. "
        "BIKE: in the middle of the frame, a delivery rider on an electric bike with an "
        "insulated delivery box rides UP the frame, still inside the teal bike lane, just "
        "starting to drift towards the lane line, front wheel turned only slightly left. A "
        "faint white dashed arrow on the road shows the rider's INTENDED path: from the bike, "
        "across the car lane, and turning left into the side street at the intersection ahead. "
        "CAR: in the car lane, about two to three car lengths BEHIND the bike and slightly to "
        "its left, a dark car is driving fast UP the frame (motion streaks behind it), heading "
        "straight towards the spot the rider is about to cross. The car is outlined with a "
        "glowing red highlight as the detected threat. It does NOT touch the bike; there is "
        "clear road between them. "
        "RADAR: concentric translucent teal radar arcs are emitted from the REAR of the bike "
        "and spread backward and back-left (down the frame), each arc larger and fainter, the "
        "outer arcs reaching the car. No arcs in front of the bike, none from the car. "
        "LIGHTS: a small device on the bike's handlebar glows bright red, and the bike's rear "
        "light glows red towards the car. "
        "CLOUD: from the handlebar device, a thin glowing teal dotted data stream rises "
        "diagonally to a soft white stylised cloud floating in the upper-right corner of the "
        "frame. A few parked cars on the far right, street trees. Keep the bike, car, waves, "
        "dashed path and cloud large and clearly readable. Premium, uncluttered. No text, no "
        "letters, no numbers, no logos, no brand names, no watermarks.")},
    # Slide 7: telemetry flow - riders in a city -> RideGuard cloud -> dashboards
    "telemetry_flow": {"size": "1536x1024", "prompt": (
        "A clean, modern 3D isometric data-flow visualization, same style as a premium "
        "self-driving-car display, soft realistic lighting. Colour palette: slate navy #34475A, "
        "light grey #E3E8ED, teal #177E72 glowing data lines, warm amber #F2A33A and red "
        "#C0433E for danger points. WIDE PANORAMIC COMPOSITION: ALL important content sits "
        "inside the middle horizontal band of the image (between 25% and 75% of the height); "
        "the top quarter and bottom quarter are only a smooth, empty slate-grey gradient "
        "background. Flowing LEFT to RIGHT: "
        "(1) LEFT 40%: an isometric miniature city district of a few blocks with light grey "
        "buildings, trees and streets; on the streets, about ten tiny delivery riders on "
        "e-bikes with teal delivery boxes; from each rider a thin glowing teal data line rises "
        "and curves to the right; two or three of the riders have a small amber or red glow "
        "marking a near-miss. "
        "(2) CENTRE 20%: all the data lines converge into one large, softly glowing white-teal "
        "stylised cloud, clearly the central hub, floating slightly above the city. "
        "(3) RIGHT 40%: from the cloud, three clean glowing teal lines lead to three floating "
        "flat dashboard screens arranged in a vertical column, evenly spaced, each a dark "
        "slate rounded rectangle with a thin teal edge glow: the TOP screen shows a simple map "
        "with small teal rider dots; the MIDDLE screen shows a simple bar chart and a line "
        "chart in teal and amber; the BOTTOM screen shows a simple street map with red and "
        "amber heat-map hot spots. The screens contain only shapes, no words. "
        "Generous spacing, calm, premium, uncluttered. No text, no letters, no numbers, no "
        "logos, no brand names, no watermarks, no people's faces.")},
    "closing_riders": {"size": "1536x1024", "prompt": (
        "Wide cinematic photograph of two delivery riders on electric bikes riding calmly in "
        "a protected bike lane at golden hour in a Mediterranean city, cars passing at a safe "
        "distance, warm sunlight with soft slate-blue shadows, hopeful and calm mood, seen "
        "from behind and slightly to the side, faces not visible, generic helmets and "
        f"delivery boxes. Generous empty sky in the upper half. Photorealistic. {NO_TEXT}")},
}

def generate(name, spec):
    h = {"Authorization": f"Bearer {os.environ['OPENAI_API_KEY']}"}
    ref = spec.get("ref")
    if ref:
        with open(PHOTOS / f"{ref}.png", "rb") as fh:
            r = requests.post(f"{API}/edits", headers=h, timeout=600,
                              data={"model": MODEL, "prompt": spec["prompt"], "size": spec["size"],
                                    "quality": "high", "n": "1"},
                              files={"image": (f"{ref}.png", fh, "image/png")})
    else:
        r = requests.post(f"{API}/generations", headers=h, timeout=600, json={
            "model": MODEL, "prompt": spec["prompt"], "size": spec["size"],
            "quality": "high", "n": 1})
    if r.status_code != 200:
        raise RuntimeError(f"{name}: HTTP {r.status_code} {r.text[:300]}")
    d = r.json()["data"][0]
    raw = base64.b64decode(d["b64_json"]) if "b64_json" in d else requests.get(d["url"]).content
    (PHOTOS / f"{name}.png").write_bytes(raw)
    print("wrote", name, flush=True)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("names", nargs="*")
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    if not os.environ.get("OPENAI_API_KEY"):
        sys.exit("OPENAI_API_KEY is not set")
    PHOTOS.mkdir(parents=True, exist_ok=True)
    todo = [n for n in (a.names or IMAGES)
            if a.names or a.force or not (PHOTOS / f"{n}.png").exists()]
    first = [n for n in todo if not IMAGES[n].get("ref")]
    later = [n for n in todo if IMAGES[n].get("ref")]
    fails = 0
    for batch in (first, later):
        with ThreadPoolExecutor(5) as ex:
            for n, f in [(n, ex.submit(generate, n, IMAGES[n])) for n in batch]:
                try: f.result()
                except Exception as e: fails += 1; print("FAILED", e, file=sys.stderr)
    sys.exit(1 if fails else 0)

if __name__ == "__main__":
    main()
