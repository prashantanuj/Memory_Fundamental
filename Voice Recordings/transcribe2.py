import os
from faster_whisper import WhisperModel
f = r"D:\AI Work\Voice Recordings\Voice 261120_164253.m4a"
model = WhisperModel("small", device="cpu", compute_type="int8")
segs, info = model.transcribe(f, task="transcribe", language="en", vad_filter=True,
                              condition_on_previous_text=False, no_speech_threshold=0.6)
with open(f[:-4] + ".txt", "w", encoding="utf-8") as fh:
    fh.write(f"# {os.path.basename(f)}  (detected: {info.language} {info.language_probability:.2f})\n\n")
    for s in segs:
        m, sec = divmod(int(s.start), 60)
        fh.write(f"[{m:02d}:{sec:02d}] {s.text.strip()}\n"); fh.flush()
print("Done")
