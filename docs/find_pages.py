"""Ги наоѓа страниците на насловите и легендите во PDF рендерот."""
import json, re, subprocess, sys

pdf, entries_path, out = sys.argv[1:4]
entries = json.load(open(entries_path, encoding="utf-8"))
n = int(re.search(r"Pages:\s+(\d+)", subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout).group(1))
norm = lambda t: re.sub(r"\s+", " ", t).strip()
pages = [norm(subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), pdf, "-"], capture_output=True,
                             text=True).stdout) for i in range(1, n + 1)]
skip = {i for i, t in enumerate(pages) if "С О Д Р Ж И Н А" in t or re.search(r"\.{8,}", t)}
result, ptr, missing = {}, 0, []
for h in entries["headings"]:
    hit = next((i for i in range(ptr, n) if i not in skip and norm(h) in pages[i]), None)
    if hit is None:
        missing.append(h)
        continue
    result["H:" + h], ptr = hit + 1, hit
for label, bm in entries["captions"]:
    hit = next((i for i in range(n) if i not in skip and f"{label}:" in pages[i]), None)
    if hit is None:
        missing.append(label)
    else:
        result[bm] = hit + 1
json.dump(result, open(out, "w"), ensure_ascii=False, indent=1)
print("pages:", n, "found:", len(result), "missing:", missing)
