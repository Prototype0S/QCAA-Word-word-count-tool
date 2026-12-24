import pathlib, zipfile, shutil, re

repo = pathlib.Path(__file__).resolve().parent.parent
root = repo / "dist"
root.mkdir(parents=True, exist_ok=True)
dotm = root / "QCAA Word Count Tool.dotm"
work = repo / "_build" / "work"
outdir = work.parent / "out"
if work.exists():
    shutil.rmtree(work, ignore_errors=True)
outdir.mkdir(parents=True, exist_ok=True)

# Extract the freshly saved template
with zipfile.ZipFile(dotm) as z:
    root = work.resolve()
    for info in z.infolist():
        target = (work / info.filename).resolve()
        if root not in target.parents and target != root:
            raise SystemExit(f"unsafe archive member: {info.filename}")
    z.extractall(work)

customui = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="QCAA_Tab" label="QCAA">
        <group id="QCAA_Group" label="Word count">
          <button id="QCAA_Button" label="QCAA Word Count" size="large"
                  imageMso="EquationInsert" onAction="QCAA_RibbonRun"
                  screentip="QCAA word count"
                  supertip="Counts the active document using QCAA inclusion and exclusion rules, then offers optional verification copies."/>
          <button id="QCAA_UpdateButton" label="Check for updates" size="normal"
                  onAction="QCAA_RibbonCheckUpdates"
                  screentip="Check for updates"
                  supertip="Compares this copy with the latest published version and opens the download page if a newer one exists. Nothing is installed automatically."/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""
(work / "customUI").mkdir(exist_ok=True)
(work / "customUI" / "customUI.xml").write_text(customui, encoding="utf-8")

rels = (work / "_rels" / ".rels").read_text(encoding="utf-8")
if "customUI/customUI.xml" not in rels:
    rel = ('<Relationship Id="rIdQCAAUI" '
           'Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" '
           'Target="customUI/customUI.xml"/>')
    rels = re.sub(r"</Relationships>", rel + "</Relationships>", rels)
    (work / "_rels" / ".rels").write_text(rels, encoding="utf-8")

content_types = (work / "[Content_Types].xml").read_text(encoding="utf-8")
if "customUI.xml" not in content_types:
    override = ('<Override PartName="/customUI/customUI.xml" '
                'ContentType="application/xml"/>')
    content_types = re.sub(r"</Types>", override + "</Types>", content_types)
    (work / "[Content_Types].xml").write_text(content_types, encoding="utf-8")

# Repack. The write goes to the build folder; the caller copies it over the
# template in dist, because the sandbox blocks this interpreter from writing
# to the dist folder directly.
tmp_out = outdir / "QCAA Word Count Tool.dotm"
if tmp_out.exists():
    tmp_out.unlink()
with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as z:
    for path in work.rglob("*"):
        if path.is_file():
            z.write(path, path.relative_to(work).as_posix())
print("packaged:", tmp_out, tmp_out.stat().st_size, "bytes")
