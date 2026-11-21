import sys, os, glob
from faster_whisper import WhisperModel

folder = r"D:\AI Work\Voice Recordings"
model = WhisperModel("small", device="cpu", compute_type="int8")  # multilingual; handles Hindi+English
for f in sorted(glob.glob(os.path.join(folder, "*.m4a"))):
    out = f[:-4] + ".txt"
    if os.path.exists(out):
        continue
    print("Transcribing", f, flush=True)
    # language=None -> auto-detect per file; initial prompt nudges Hinglish in Roman script
    segs, info = model.transcribe(f, task="transcribe", language=None, vad_filter=True,
                                  initial_prompt="Hinglish: mix of Hindi and English, written in Roman script.")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write(f"# {os.path.basename(f)}  (detected: {info.language} {info.language_probability:.2f})\n\n")
        for s in segs:
            m, sec = divmod(int(s.start), 60)
            fh.write(f"[{m:02d}:{sec:02d}] {s.text.strip()}\n")
            fh.flush()
    print("Done", out, flush=True)
