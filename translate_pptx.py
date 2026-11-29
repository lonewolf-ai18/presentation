import argparse
import time
from pathlib import Path

# Dependency: pip install python-pptx deep-translator

from deep_translator import GoogleTranslator, MyMemoryTranslator
from pptx import Presentation
from pptx.util import Pt


def normalize_lang_code(code: str, backend: str = "mymemory") -> str:
    """Normalize locale codes for the selected translation backend."""
    cleaned = code.strip()
    if backend == "mymemory":
        if cleaned.lower() == "en":
            return "en-US"
        return cleaned.replace("_", "-")
    return cleaned.replace("_", "-")


class Translator:
    """Translator with caching, retry backoff, and optional fallback backend."""

    def __init__(
        self,
        source_lang: str = "en",
        target_lang: str = "zh_TW",
        backend: str = "mymemory",
        delay: float = 1.0,
        max_retries: int = 3,
    ):
        self.backend = backend.lower()
        self.source_lang = normalize_lang_code(source_lang, self.backend)
        self.target_lang = normalize_lang_code(target_lang, self.backend)
        self.delay = delay
        self.max_retries = max_retries
        self.cache: dict[str, str] = {}
        self._client = self._build_client(self.backend, self.source_lang, self.target_lang)
        self._fallback_client = None
        if self.backend == "google":
            fb_src = normalize_lang_code(source_lang, "mymemory")
            fb_tgt = normalize_lang_code(target_lang, "mymemory")
            self._fallback_client = MyMemoryTranslator(
                source="auto" if fb_src.lower() == "auto" else fb_src,
                target=fb_tgt,
            )

    @staticmethod
    def _build_client(backend: str, src_lang: str, tgt_lang: str):
        src = "auto" if src_lang.lower() == "auto" else src_lang
        if backend == "mymemory":
            return MyMemoryTranslator(source=src, target=tgt_lang)
        return GoogleTranslator(source=src, target=tgt_lang)

    def translate(self, text: str) -> str:
        cleaned = text.strip()
        if not cleaned or self.source_lang.lower() == self.target_lang.lower():
            return text

        if cleaned in self.cache:
            return self.cache[cleaned]

        for attempt in range(1, self.max_retries + 1):
            try:
                translated = self._client.translate(cleaned)
                if translated:
                    result = translated.strip()
                    self.cache[cleaned] = result
                    if self.delay > 0:
                        time.sleep(self.delay)
                    return result
            except Exception as exc:
                wait_time = self.delay * attempt
                print(
                    f"[Warning] Attempt {attempt}/{self.max_retries} failed for "
                    f"'{cleaned[:40]}...': {exc}. Waiting {wait_time:.1f}s..."
                )
                time.sleep(wait_time)

        if self._fallback_client is not None:
            try:
                translated = self._fallback_client.translate(cleaned)
                if translated:
                    result = translated.strip()
                    self.cache[cleaned] = result
                    print(f"[Info] Translated '{cleaned[:40]}...' via MyMemory fallback.")
                    return result
            except Exception as exc:
                print(f"[Warning] Fallback also failed for '{cleaned[:40]}...': {exc}")

        self.cache[cleaned] = text
        return text


def collect_slide_text_lines(slide) -> list[str]:
    """Collect non-empty text from shapes and tables on a slide."""
    lines: list[str] = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                if paragraph.text.strip():
                    lines.append(paragraph.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        lines.append(cell.text)
    return lines


def backup_to_notes(slide, source_lang: str) -> None:
    """Append original slide text to the slide's speaker notes."""
    if not slide.has_notes_slide:
        slide.notes_slide

    notes_frame = slide.notes_slide.notes_text_frame
    existing_notes = notes_frame.text if notes_frame else ""

    slide_lines = collect_slide_text_lines(slide)
    if not slide_lines:
        return

    separator = "\n" if existing_notes.strip() else ""
    header = f"--- Original ({source_lang}) Slide Content ---\n"
    appended = separator + header + "\n".join(slide_lines)

    if notes_frame is not None:
        notes_frame.text = existing_notes + appended


def replace_paragraph_text_preserve_format(paragraph, new_text: str) -> None:
    """Replace paragraph text while keeping first-run font styling and paragraph level."""
    level = paragraph.level
    runs = paragraph.runs
    if runs:
        first_run = runs[0]
        font_name = first_run.font.name
        font_size = first_run.font.size
        font_bold = first_run.font.bold
        font_italic = first_run.font.italic

        for r in runs[1:]:
            r.text = ""

        first_run.text = new_text
        if font_name is not None:
            first_run.font.name = font_name
        if font_size is not None:
            first_run.font.size = Pt(font_size.pt)
        if font_bold is not None:
            first_run.font.bold = font_bold
        if font_italic is not None:
            first_run.font.italic = font_italic
    else:
        paragraph.text = new_text

    paragraph.level = level


def translate_presentation(
    pptx_path: str,
    target_lang: str = "zh_TW",
    source_lang: str = "en",
    backend: str = "mymemory",
    delay: float = 1.0,
    max_retries: int = 3,
) -> Path:
    input_path = Path(pptx_path)
    if not input_path.exists():
        raise FileNotFoundError(f"File not found: {input_path}")

    prs = Presentation(str(input_path))
    translator = Translator(
        source_lang=source_lang,
        target_lang=target_lang,
        backend=backend,
        delay=delay,
        max_retries=max_retries,
    )

    for idx, slide in enumerate(prs.slides, start=1):
        print(f"Processing slide {idx}/{len(prs.slides)}...")
        backup_to_notes(slide, source_lang)

        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    original = paragraph.text
                    if not original.strip():
                        continue
                    translated = translator.translate(original)
                    if translated and translated != original:
                        replace_paragraph_text_preserve_format(paragraph, translated)

            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            original = paragraph.text
                            if not original.strip():
                                continue
                            translated = translator.translate(original)
                            if translated and translated != original:
                                replace_paragraph_text_preserve_format(paragraph, translated)

    lang_suffix = normalize_lang_code(target_lang, "google").split("-")[0]
    output_path = input_path.with_name(f"{input_path.stem}_{lang_suffix}{input_path.suffix}")
    prs.save(str(output_path))
    print(f"Saved translated presentation to: {output_path}")
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Translate a PPTX file while backing up original text to speaker notes."
    )
    parser.add_argument("pptx_path", help="Path to the input .pptx file")
    parser.add_argument(
        "target_lang",
        nargs="?",
        default="zh_TW",
        help="Target language code (default: zh_TW)",
    )
    parser.add_argument(
        "source_lang",
        nargs="?",
        default="en",
        help="Source language code (default: en)",
    )
    parser.add_argument(
        "--backend",
        choices=["mymemory", "google"],
        default="mymemory",
        help="Translation backend (default: mymemory)",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=1.0,
        help="Delay in seconds between translation requests (default: 1.0)",
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=3,
        help="Maximum retry attempts per string on error (default: 3)",
    )

    args = parser.parse_args()
    translate_presentation(
        pptx_path=args.pptx_path,
        target_lang=args.target_lang,
        source_lang=args.source_lang,
        backend=args.backend,
        delay=args.delay,
        max_retries=args.max_retries,
    )


if __name__ == "__main__":
    main()
