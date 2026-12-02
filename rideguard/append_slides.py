"""Append slides 14-15 (Q&A, Thank you) from the generated deck to the user's edited deck."""
import re, sys, zipfile, shutil, os
SRC, DST, OUT = sys.argv[1:4]
src = zipfile.ZipFile(SRC)
dst = zipfile.ZipFile(DST)
files = {n: dst.read(n) for n in dst.namelist()}
s = lambda n: files[n].decode("utf-8")

existing = [int(m) for m in re.findall(r"ppt/slides/slide(\d+)\.xml$", "\n".join(files), re.M)]
media_n = max(int(m) for m in re.findall(r"ppt/media/image(\d+)\.", "\n".join(files)))
next_slide = max(existing) + 1
pres = s("ppt/presentation.xml"); prels = s("ppt/_rels/presentation.xml.rels"); ct = s("[Content_Types].xml")
next_rid = max(int(x) for x in re.findall(r'Id="rId(\d+)"', prels)) + 1
next_sid = max(int(x) for x in re.findall(r'<p:sldId id="(\d+)"', pres)) + 1
new_ids = []
for src_n in (14, 15):
    n = next_slide; next_slide += 1
    slide = src.read(f"ppt/slides/slide{src_n}.xml").decode()
    rels = src.read(f"ppt/slides/_rels/slide{src_n}.xml.rels").decode()
    # media: copy each image under a fresh name
    def remap_media(m):
        global media_n
        old = m.group(1); ext = old.rsplit(".", 1)[1]; media_n += 1
        new = f"image{media_n}.{ext}"
        files[f"ppt/media/{new}"] = src.read(f"ppt/media/{old}")
        return f'Target="../media/{new}"'
    rels = re.sub(r'Target="\.\./media/([^"]+)"', remap_media, rels)
    # notes slide
    m = re.search(r'Target="\.\./notesSlides/notesSlide(\d+)\.xml"', rels)
    notes = src.read(f"ppt/notesSlides/notesSlide{m.group(1)}.xml").decode()
    nrels = src.read(f"ppt/notesSlides/_rels/notesSlide{m.group(1)}.xml.rels").decode()
    nrels = re.sub(r'Target="\.\./slides/slide\d+\.xml"', f'Target="../slides/slide{n}.xml"', nrels)
    rels = rels.replace(m.group(0), f'Target="../notesSlides/notesSlide{n}.xml"')
    assert 'slideLayout6.xml' in rels  # "Full bleed" in both decks
    files[f"ppt/slides/slide{n}.xml"] = slide.encode(); files[f"ppt/slides/_rels/slide{n}.xml.rels"] = rels.encode()
    files[f"ppt/notesSlides/notesSlide{n}.xml"] = notes.encode(); files[f"ppt/notesSlides/_rels/notesSlide{n}.xml.rels"] = nrels.encode()
    ct = ct.replace("</Types>", f'<Override PartName="/ppt/slides/slide{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                    f'<Override PartName="/ppt/notesSlides/notesSlide{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></Types>')
    rid = f"rId{next_rid}"; next_rid += 1
    prels = prels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{n}.xml"/></Relationships>')
    pres = pres.replace("</p:sldIdLst>", f'<p:sldId id="{next_sid}" r:id="{rid}"/></p:sldIdLst>')
    new_ids.append(next_sid); next_sid += 1
# a "Closing" section for the two new slides
sec = '<p14:section name="Closing" id="{9A1C3E55-2B7D-4C1A-9E0F-5D6B7C8A9B10}"><p14:sldIdLst>' + "".join(f'<p14:sldId id="{i}"/>' for i in new_ids) + "</p14:sldIdLst></p14:section>"
assert pres.count("</p14:sectionLst>") == 1
pres = pres.replace("</p14:sectionLst>", sec + "</p14:sectionLst>")
files["ppt/presentation.xml"] = pres.encode(); files["ppt/_rels/presentation.xml.rels"] = prels.encode(); files["[Content_Types].xml"] = ct.encode()
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for name in ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]:
        z.writestr(name, files[name])
print("wrote", OUT, "slides added as", list(range(next_slide - 2, next_slide)), "media up to image", media_n)
