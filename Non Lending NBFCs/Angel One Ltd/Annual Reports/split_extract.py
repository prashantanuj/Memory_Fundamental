import pdfplumber, sys

def dump(pdf_path, start_idx, end_idx, out_path):
    with pdfplumber.open(pdf_path) as pdf:
        with open(out_path, "w", encoding="utf-8") as out:
            for i in range(start_idx, end_idx+1):
                if i >= len(pdf.pages):
                    break
                page = pdf.pages[i]
                w, h = page.width, page.height
                if w > h:  # spread page, split into left/right
                    left = page.crop((0,0,w/2,h))
                    right = page.crop((w/2,0,w,h))
                    out.write(f"\n===== PDF PAGE {i+1} - LEFT HALF =====\n")
                    out.write(left.extract_text() or "")
                    out.write(f"\n===== PDF PAGE {i+1} - RIGHT HALF =====\n")
                    out.write(right.extract_text() or "")
                else:
                    out.write(f"\n===== PDF PAGE {i+1} =====\n")
                    out.write(page.extract_text() or "")
    print("wrote", out_path)

if __name__ == "__main__":
    pdf_path, start_idx, end_idx, out_path = sys.argv[1], int(sys.argv[2]), int(sys.argv[3]), sys.argv[4]
    dump(pdf_path, start_idx, end_idx, out_path)
