import zipfile
import tempfile
import shutil
import re
from pathlib import Path


class DocmRelinker:
    def __init__(self, docm_path: str, target_seg: str = "EN"):
        self.docm_path = Path(docm_path).resolve()
        self.target_seg = target_seg.upper()

    def _patch_rels_text(self, s: str):
        """Return (patched_text, num_replacements, samples)"""
        total = 0
        samples = []

   
        def repl1(m):
            before = m.group(0)
            after = "_" + self.target_seg + "\\"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"_DE\\", repl1, s, flags=re.IGNORECASE)
        total += n

        def repl1b(m):
            before = m.group(0)
            after = "_" + self.target_seg + "\\"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"_EN\\", repl1b, s, flags=re.IGNORECASE)
        total += n

      
        def repl2(m):
            before = m.group(0)
            after = f"%5b{self.target_seg}%5d"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"%5bDE%5d", repl2, s, flags=re.IGNORECASE)
        total += n

        def repl2b(m):
            before = m.group(0)
            after = f"%5b{self.target_seg}%5d"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"%5bEN%5d", repl2b, s, flags=re.IGNORECASE)
        total += n

     
        def repl2c(m):
            before = m.group(0)
            after = f"[{self.target_seg}]"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"\[DE\]", repl2c, s, flags=re.IGNORECASE)
        total += n

        
        def repl2d(m):
            before = m.group(0)
            after = f"[{self.target_seg}]"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"\[EN\]", repl2d, s, flags=re.IGNORECASE)
        total += n

        
        def repl3(m):
            before = m.group(0)
            after = "\\" + self.target_seg + "\\"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"\\DE\\", repl3, s, flags=re.IGNORECASE)
        total += n

        def repl3b(m):
            before = m.group(0)
            after = "\\" + self.target_seg + "\\"
            if len(samples) < 15: samples.append((before, after))
            return after

        s, n = re.subn(r"\\EN\\", repl3b, s, flags=re.IGNORECASE)
        total += n

        return s, total, samples

    def relink_only_document_rels(self):
        """Process .docm/.docx file and replace DE with target_seg in all .rels files"""
        if not self.docm_path.exists():
            raise FileNotFoundError(self.docm_path)
        
        en_folder = self.docm_path.parent / f"[{self.target_seg}]"
        if not en_folder.exists():
            print(f"Skipping: No folder [{self.target_seg}] found.")
            return None

        tmpdir = tempfile.mkdtemp()
        tmpzip = Path(tmpdir) / "new.docm"

        with zipfile.ZipFile(self.docm_path, "r") as zin, zipfile.ZipFile(tmpzip, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.lower().endswith('.rels'):
                    text = data.decode("utf-8", errors="replace")
                    patched, changed, samples = self._patch_rels_text(text)
                    print(f"Patched {item.filename}: replacements = {changed}")
                    for b, a in samples:
                        print("  ", b, "->", a)
                    data = patched.encode("utf-8")
                zout.writestr(item, data)

     
        shutil.copyfile(tmpzip, self.docm_path)
        shutil.rmtree(tmpdir)
        print(f"Overwritten: {self.docm_path}")
        return self.docm_path


# # ==== TEST CALL ====
#if __name__ == "__main__":
#     DOCM_PATH = r".\samples\docm\input.docm"
#     relinker = DocmRelinker(DOCM_PATH, "EN")
#     relinker.relink_only_document_rels()
