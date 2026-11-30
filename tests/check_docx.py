"""Checks that a .docx is a well-formed Word package and prints its text.

Usage: python3 check_docx.py <file.docx>
Every XML part must parse; the main parts Word needs must be present.
Prints one line per paragraph of word/document.xml.
"""
import sys
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REQUIRED = ["[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/styles.xml", "word/_rels/document.xml.rels"]

with zipfile.ZipFile(sys.argv[1]) as z:
    bad = z.testzip()
    if bad:
        sys.exit(f"corrupt zip entry: {bad}")
    names = z.namelist()
    for r in REQUIRED:
        if r not in names:
            sys.exit(f"missing part: {r}")
    for n in names:
        if n.endswith(".xml") or n.endswith(".rels"):
            ET.fromstring(z.read(n))
    doc = ET.fromstring(z.read("word/document.xml"))
    for p in doc.iter(W + "p"):
        print("".join(t.text or "" for t in p.iter(W + "t")))
