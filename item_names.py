"""Loader for vSRO client/SMC text data item names."""

from pathlib import Path


def load_textdata_names(textdata_dir: str) -> dict[str, str]:
    """Load NameStrID128 -> English name mapping from TextData_Equip&Skill.txt and TextData_Object.txt."""
    mapping: dict[str, str] = {}
    base = Path(textdata_dir)
    if not base.is_dir():
        return mapping

    for filename in ("TextData_Equip&Skill.txt", "TextData_Object.txt"):
        file_path = base / filename
        if not file_path.is_file():
            continue
        raw = file_path.read_bytes()
        text = None
        for enc in ("utf-16", "utf-8-sig", "utf-8", "cp949", "latin1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if not text:
            continue

        for line in text.splitlines():
            if not line or line.startswith("//"):
                continue
            parts = line.split("\t")
            if len(parts) < 9:
                continue
            str_id = parts[1].strip()
            eng_name = parts[8].strip()
            if str_id and eng_name and eng_name != "0":
                mapping[str_id] = eng_name
    return mapping
