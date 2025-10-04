import os
import re

from pptx import Presentation

SONG_BREAK_MARKER = "敬拜赞美"


def sanitize_filename(name: str) -> str:
    """Make a safe filename (remove illegal chars)."""
    return re.sub(r'[\\/*?:"<>|]', "", name).strip()


def _normalize_block(text: str) -> str:
    """Return block text with slide line breaks preserved."""
    normalized = text.replace("\u000b", "\n").replace("\r\n", "\n").replace("\r", "\n")
    lines = [line.strip() for line in normalized.split("\n")]
    filtered = [line for line in lines if line]
    return "\n".join(filtered)


def _text_key(text: str) -> str:
    """Build a lowercase comparison key for song titles."""
    return re.sub(r"\s+", "", text).lower()


def _extract_blocks(slide) -> list[str]:
    blocks: list[str] = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue

        text_frame = shape.text_frame
        lines: list[str] = []
        for paragraph in text_frame.paragraphs:
            paragraph_text = paragraph.text.replace("\u000b", "\n")
            if "\n" in paragraph_text:
                for piece in paragraph_text.split("\n"):
                    piece = piece.strip()
                    if piece:
                        lines.append(piece)
            else:
                clean = paragraph_text.strip()
                if clean:
                    lines.append(clean)

        if lines:
            blocks.append("\n".join(lines))

    return blocks


def _find_song_title(blocks: list[str]) -> str | None:
    for block in blocks:
        for piece in re.split(r"[\r\n]+", block):
            candidate = piece.strip()
            if not candidate or SONG_BREAK_MARKER in candidate:
                continue
            return candidate
    return None


def pptx_to_song_txt(pptx_path, output_dir="songs_txt"):
    prs = Presentation(pptx_path)
    os.makedirs(output_dir, exist_ok=True)

    songs: dict[str, list[str]] = {}
    song_titles: dict[str, str] = {}
    current_song: str | None = None

    for slide in prs.slides:
        blocks = _extract_blocks(slide)
        if not blocks:
            continue

        if any(SONG_BREAK_MARKER in block for block in blocks):
            title = _find_song_title(blocks) or "Untitled"
            current_song = sanitize_filename(title) or "Untitled"
            songs.setdefault(current_song, [])
            song_titles.setdefault(current_song, title)
            continue

        if not current_song:
            continue

        song_key = _text_key(current_song)
        slide_parts: list[str] = []
        for block in blocks:
            clean = _normalize_block(block)
            if not clean:
                continue
            if SONG_BREAK_MARKER in clean:
                continue
            if _text_key(clean.replace("\n", "")) == song_key:
                continue
            slide_parts.append(clean)

        if slide_parts:
            songs[current_song].append("\n".join(slide_parts))

    for song_name, slides in songs.items():
        title = song_titles.get(song_name, song_name)
        filename = os.path.join(output_dir, f"{song_name}.txt")
        with open(filename, "w", encoding="utf-8") as fh:
            pieces = [title]
            if slides:
                pieces.append("\n\n".join(slides))
            fh.write("\n\n".join(pieces))
        print(f"Saved {filename}")


if __name__ == "__main__":
    pptx_to_song_txt("example.pptx")
