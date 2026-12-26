"""Single Router test - one shape centered on page"""
import zipfile, os, copy
from lxml import etree

WORKING = os.path.join(os.path.expanduser("~"), r"OneDrive\Documents2\wp-dmz-simple-for-IPS.vsdx")
STENCIL = r"C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX"
OUTPUT  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples", "single-router-test.vsdx")
os.makedirs(os.path.dirname(OUTPUT), exist_ok=True)

VNS = "http://schemas.microsoft.com/office/visio/2012/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
V   = lambda t: f"{{{VNS}}}{t}"
R   = lambda a: f"{{{RNS}}}{a}"
VMAP = {None: VNS, "r": RNS}
PMAP = {None: PNS}

# Load base
base = {}
with zipfile.ZipFile(WORKING) as z:
    for name in z.namelist():
        base[name] = z.read(name)

# Extract Router master from stencil
with zipfile.ZipFile(STENCIL) as z:
    all_files = set(z.namelist())
    mxml = etree.parse(z.open("visio/masters/masters.xml")).getroot()
    rxml = etree.parse(z.open("visio/masters/_rels/masters.xml.rels")).getroot()
    rid_to_file = {r.get("Id"): r.get("Target").split("/")[-1] for r in rxml}
    router_m_el = router_body = router_rels = None
    router_media = {}
    for m in mxml.findall(V("Master")):
        if (m.get("NameU") or m.get("Name","")) == "Router":
            rel = m.find(V("Rel"))
            rid = rel.get(R("id"))
            fname = rid_to_file[rid]
            router_m_el = copy.deepcopy(m)
            router_body = z.read(f"visio/masters/{fname}")
            rels_path = f"visio/masters/_rels/{fname}.rels"
            if rels_path in all_files:
                router_rels = z.read(rels_path)
                for mrel in etree.fromstring(router_rels):
                    tgt = mrel.get("Target","")
                    mp = "visio/" + tgt.lstrip("../")
                    if mp in all_files:
                        router_media[tgt] = z.read(mp)
            break

# Get natural dims from router master
nat_w, nat_h = 0.65, 0.45
for sh in etree.fromstring(router_body).iter(V("Shape")):
    for cell in sh.findall(V("Cell")):
        if cell.get("N") == "Width":  nat_w = float(cell.get("V", nat_w))
        if cell.get("N") == "Height": nat_h = float(cell.get("V", nat_h))
    break
print(f"Router natural size: {nat_w:.4f} x {nat_h:.4f} inches")

# Scale 2x
w = nat_w * 2.0
h = nat_h * 2.0

# Build masters.xml with just Router as master 1
router_m_el.set("ID", "1")
rel = router_m_el.find(V("Rel"))
if rel is not None: rel.set(R("id"), "rId1")

masters_root = etree.Element(V("Masters"), nsmap=VMAP)
masters_root.append(router_m_el)

master_rels = etree.Element("Relationships", nsmap=PMAP)
etree.SubElement(master_rels, "Relationship", nsmap=PMAP,
    Id="rId1",
    Type="http://schemas.microsoft.com/visio/2010/relationships/master",
    Target="master1.xml")

# Fix media paths in router rels
media_files = {}
if router_rels:
    mr_root = etree.fromstring(router_rels)
    counter = 1
    for mrel in mr_root:
        tgt = mrel.get("Target","")
        new_name = f"image{counter}.emf"
        mrel.set("Target", f"../media/{new_name}")
        media_files[f"visio/media/{new_name}"] = router_media[tgt]
        counter += 1
    router_rels_fixed = etree.tostring(mr_root, xml_declaration=True, encoding="UTF-8", standalone=True)
else:
    router_rels_fixed = None

# Single shape centered on page at (4.25, 5.5)
px, py = 4.25, 5.5
page_root   = etree.Element(V("PageContents"), nsmap=VMAP)
shapes_el   = etree.SubElement(page_root, V("Shapes"))
connects_el = etree.SubElement(page_root, V("Connects"))

sh = etree.SubElement(shapes_el, V("Shape"),
    ID="1", NameU="Router", Name="Router", Type="Foreign", Master="1")
etree.SubElement(sh, V("Cell"), N="PinX",    V=str(px))
etree.SubElement(sh, V("Cell"), N="PinY",    V=str(py))
etree.SubElement(sh, V("Cell"), N="Width",   V=str(round(w,6)))
etree.SubElement(sh, V("Cell"), N="Height",  V=str(round(h,6)))
etree.SubElement(sh, V("Cell"), N="LocPinX", V=str(round(w/2,6)), F="Inh")
etree.SubElement(sh, V("Cell"), N="LocPinY", V=str(round(h/2,6)), F="Inh")
etree.SubElement(sh, V("Cell"), N="ImgWidth",  V=str(round(w,6)), F="Inh")
etree.SubElement(sh, V("Cell"), N="ImgHeight", V=str(round(h,6)), F="Inh")
etree.SubElement(sh, V("Cell"), N="ObjType", V="1")
etree.SubElement(sh, V("Text")).text = "BRANCH-ISR-01\n10.1.1.1 / ISR 4331"

# Update pages.xml
pages_root = etree.fromstring(base["visio/pages/pages.xml"])
for p in pages_root.findall(V("Page")):
    p.set("Name", "Test"); p.set("NameU", "Test")

# Update content types
ct = etree.fromstring(base["[Content_Types].xml"])
for ov in ct.findall("{http://schemas.openxmlformats.org/package/2006/content-types}Override"):
    if "master" in ov.get("PartName","").lower():
        ct.remove(ov)
exts = {d.get("Extension") for d in ct.findall("{http://schemas.openxmlformats.org/package/2006/content-types}Default")}
if "emf" not in exts:
    etree.SubElement(ct, "{http://schemas.openxmlformats.org/package/2006/content-types}Default",
        Extension="emf", ContentType="image/x-emf")
etree.SubElement(ct, "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
    PartName="/visio/masters/master1.xml",
    ContentType="application/vnd.ms-visio.master+xml")

SKIP = {"[Content_Types].xml",
        "visio/pages/page1.xml","visio/pages/pages.xml"}
SKIP |= {f for f in base if f.startswith("visio/masters/")}
SKIP |= {f for f in base if f.startswith("visio/media/")}

def B(el): return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)

with zipfile.ZipFile(OUTPUT, "w", zipfile.ZIP_DEFLATED) as z:
    for path, data in base.items():
        if path not in SKIP:
            z.writestr(path, data)
    z.writestr("[Content_Types].xml",                   B(ct))
    z.writestr("visio/pages/pages.xml",                 B(pages_root))
    z.writestr("visio/pages/page1.xml",                 B(page_root))
    z.writestr("visio/masters/masters.xml",             B(masters_root))
    z.writestr("visio/masters/_rels/masters.xml.rels",  B(master_rels))
    z.writestr("visio/masters/master1.xml",             router_body)
    if router_rels_fixed:
        z.writestr("visio/masters/_rels/master1.xml.rels", router_rels_fixed)
    for path, data in media_files.items():
        z.writestr(path, data)

print(f"Saved: {OUTPUT}")
