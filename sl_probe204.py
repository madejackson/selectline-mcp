import subprocess

out = subprocess.run(["reg", "query", "HKLM\\SOFTWARE\\SelectLine", "/s"],
                     capture_output=True, text=True, timeout=40).stdout
lines = [ln.strip() for ln in out.splitlines() if ln.strip()]
blob = "\n".join(lines)
hits = [ln for ln in lines if any(k in ln.upper() for k in ("SERVER", "URL", "39104", "PORT", "MANDANT", "DB"))]
print(f"A keys={len(lines)} hits={len(hits)}")
for ln in hits[:4]:
    print("H " + ln[:90])
