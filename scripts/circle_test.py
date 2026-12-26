"""Circle test - one plain circle centered on page, no masters"""
import zipfile, os
from lxml import etree

WORKING = os.path.join(os.path.expanduser("~"), r"OneDrive\Documents2\wp-dmz-simple-for-IPS.vsdx")
OUTPUT  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples", "circle-test.vsdx")
os.makedirs(os.path.dirname(OUTPUT), exist_ok=True)

VNS = "http://schemas.microsoft.com/office/visio/2012/main"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
V   = lambda t: f"{{{VNS}}}{t}"
VMAP = {None: VNS, "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
PMAP = {None: PNS}

base = {}
with zipfile.ZipFile(WORKING) as z:
    for name in z.namelist():
        base[name] = z.read(name)

# Empty masters
masters_root = etree.Element(V("Masters"), nsmap=VMAP)
master_rels  = etree.Element("Relationships", nsmap=PMAP)

# Page: one circle at center (4.25, 5.5), radius 1 inch
page_root  = etree.Element(V("PageContents"), nsmap=VMAP)
shapes_el  = etree.SubElement(page_root, V("Shapes"))

sh = etree.SubElement(shapes_el, V("Shape"), ID="1", Type="Shape")
etree.SubElement(sh, V("Cell"), N="PinX",    V="4.25")
etree.SubElement(sh, V("Cell"), N="PinY",    V="5.5")
etree.SubElement(sh, V("Cell"), N="Width",   V="2.0")
etree.SubElement(sh, V("Cell"), N="Height",  V="2.0")
etree.SubElement(sh, V("Cell"), N="LocPinX", V="1.0",  F="Width*0.5")
etree.SubElement(sh, V("Cell"), N="LocPinY", V="1.0",  F="Height*0.5")
etree.SubElement(sh, V("Cell"), N="Angle",   V="0")
etree.SubElement(sh, V("Cell"), N="ObjType", V="1")
etree.SubElement(sh, V("Cell"), N="FillForegnd", V="#0070C0")
etree.SubElement(sh, V("Cell"), N="LineColor",   V="#003087")

# Ellipse geometry
geom = etree.SubElement(sh, V("Section"), N="Geometry", IX="0")
etree.SubElement(geom, V("Cell"), N="NoFill", V="0")
etree.SubElement(geom, V("Cell"), N="NoLine", V="0")
row = etree.SubElement(geom, V("Row"), T="Ellipse", IX="1")
etree.SubElement(row, V("Cell"), N="X",  V="0.5",  F="Width*0.5")
etree.SubElement(row, V("Cell"), N="Y",  V="0.5",  F="Height*0.5")
etree.SubElement(row, V("Cell"), N="A",  V="1.0",  F="Width*1")
etree.SubElement(row, V("Cell"), N="B",  V="0.5",  F="Height*0.5")
etree.SubElement(row, V("Cell"), N="C",  V="0.5",  F="Width*0.5")
etree.SubElement(row, V("Cell"), N="D",  V="0.0",  F="Height*0")

etree.SubElement(sh, V("Text")).text = "Circle Test"

pages_root = etree.fromstring(base["visio/pages/pages.xml"])
for p in pages_root.findall(V("Page")):
    p.set("Name", "Test"); p.set("NameU", "Test")

ct = etree.fromstring(base["[Content_Types].xml"])
for ov in ct.findall("{http://schemas.openxmlformats.org/package/2006/content-types}Override"):
    if "master" in ov.get("PartName","").lower():
        ct.remove(ov)

SKIP = {"[Content_Types].xml", "visio/pages/page1.xml", "visio/pages/pages.xml"}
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

print(f"Saved: {OUTPUT}")
