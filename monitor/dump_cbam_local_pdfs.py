from pathlib import Path
from pypdf import PdfReader


FILES = {
    1: "/private/var/folders/zh/rpznsgcd66s3vbfch670h4680000gq/T/codex-file-preview-NnOiSP/S2212571X16303067-City-branding-in-European-capitals-An-analysis-from-the-visitor-perspective(1).pdf",
    6: "/private/var/folders/zh/rpznsgcd66s3vbfch670h4680000gq/T/codex-file-preview-EjXoNI/1-s2.0-S0264275115000128-main.pdf",
    53: "/Users/esevin/Downloads/53-S0264275118310333-Immigrant-attraction-through-place-branding-Evidence-of-city-level-effectiveness-from-Canada-s-London.pdf",
    54: "/private/var/folders/zh/rpznsgcd66s3vbfch670h4680000gq/T/codex-file-preview-vNlSli/54-Shock and Vibration - 2021 - Vahabian - Explain the Components of Urban Branding  Emphasizing the Dimensions of Tourism.pdf",
    55: "/private/var/folders/zh/rpznsgcd66s3vbfch670h4680000gq/T/codex-file-preview-8vy45X/55-Social impacts of mega-events  a systematic narrative review and research agenda.pdf",
    56: "/private/var/folders/zh/rpznsgcd66s3vbfch670h4680000gq/T/codex-file-preview-HJqfR8/56-zenker2011.pdf",
    57: "/Users/esevin/Downloads/57-S026427512031427X-Measuring-the-effectiveness-of-city-brand-strategy-In-search-for-a-universal-evaluative-framework.pdf",
    58: "/Users/esevin/Downloads/58-S0261517716301832-Differences-in-the-city-branding-of-European-capitals-based-on-online-vs-offline-sources-of-information.pdf",
}

OUT = Path("/private/tmp/cbam_pdf_text")
OUT.mkdir(parents=True, exist_ok=True)

for number, filename in FILES.items():
    path = Path(filename)
    if not path.exists():
        print(f"MISSING {number}: {path}")
        continue
    reader = PdfReader(path)
    chunks = []
    for page_no, page in enumerate(reader.pages, 1):
        chunks.append(f"\n\n===== PDF PAGE {page_no} =====\n")
        chunks.append(page.extract_text() or "")
    out = OUT / f"article_{number:02d}.txt"
    out.write_text("".join(chunks), encoding="utf-8")
    print(f"{number}: {len(reader.pages)} pages -> {out}")
