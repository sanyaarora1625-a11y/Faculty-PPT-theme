import zipfile, shutil, re, sys

def patch_theme_fonts(pptx_path):
    """In-place patch of theme1.xml/theme2.xml: set latin->Cambria, cs->Nirmala UI"""
    import os, tempfile
    tmpdir = tempfile.mkdtemp()
    with zipfile.ZipFile(pptx_path, 'r') as z:
        names = z.namelist()
        z.extractall(tmpdir)
    for tname in ['ppt/theme/theme1.xml', 'ppt/theme/theme2.xml']:
        fpath = os.path.join(tmpdir, tname)
        if not os.path.exists(fpath):
            continue
        with open(fpath, encoding='utf-8') as f:
            c = f.read()
        # Replace latin typeface in major/minor font (Arial -> Cambria)
        c = re.sub(r'(<a:majorFont><a:latin typeface=")[^"]*(")', r'\1Cambria\2', c)
        c = re.sub(r'(<a:minorFont><a:latin typeface=")[^"]*(")', r'\1Cambria\2', c)
        # Replace cs typeface (empty -> Nirmala UI) right after latin in major/minor font blocks
        c = re.sub(r'(<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface="[^"]*"/><a:cs typeface=")[^"]*(")', r'\1Nirmala UI\2', c)
        c = re.sub(r'(<a:minorFont><a:latin typeface="Cambria"/><a:ea typeface="[^"]*"/><a:cs typeface=")[^"]*(")', r'\1Nirmala UI\2', c)
        with open(fpath, 'w', encoding='utf-8') as f:
            f.write(c)
    # rezip
    out_path = pptx_path
    if os.path.exists(out_path):
        os.remove(out_path)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, dirs, files in os.walk(tmpdir):
            for file in files:
                full = os.path.join(root, file)
                rel = os.path.relpath(full, tmpdir)
                zf.write(full, rel)
    shutil.rmtree(tmpdir)

if __name__ == '__main__':
    patch_theme_fonts(sys.argv[1])
    print("Theme patched:", sys.argv[1])
