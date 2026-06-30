"""Create a Windows-compatible ZIP with NFC-normalized UTF-8 file names."""

from pathlib import Path
import argparse
import unicodedata
import zipfile

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "output"
DESTINATION = ROOT / "ho_so_21_don_vi_windows.zip"
ALLOWED_SUFFIXES = {".xlsx", ".docx"}


def nfc(value):
    return unicodedata.normalize("NFC", value)


def archive_name(path):
    relative = path.relative_to(SOURCE)
    return "/".join(nfc(part) for part in ("output", *relative.parts))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", default=str(SOURCE))
    parser.add_argument("--destination", default=str(DESTINATION))
    parser.add_argument("--expected-count", type=int)
    args = parser.parse_args()
    source = Path(args.source)
    destination = Path(args.destination)
    files = sorted(
        path
        for path in source.rglob("*")
        if path.is_file() and path.suffix.lower() in ALLOWED_SUFFIXES
    )
    if not files:
        raise SystemExit("Không tìm thấy hồ sơ trong new_format/output")

    with zipfile.ZipFile(
        destination,
        "w",
        compression=zipfile.ZIP_DEFLATED,
        compresslevel=9,
    ) as archive:
        for path in files:
            relative = path.relative_to(source)
            name = "/".join(nfc(part) for part in ("output", *relative.parts))
            info = zipfile.ZipInfo.from_file(path, arcname=name)
            info.filename = name
            info.flag_bits |= 0x800  # UTF-8 file-name flag
            info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(info, path.read_bytes(), compresslevel=9)

    with zipfile.ZipFile(destination) as archive:
        names = archive.namelist()
        if args.expected_count is not None and len(names) != args.expected_count:
            raise SystemExit(f"ZIP có {len(names)} file, yêu cầu {args.expected_count} file")
        if not all(unicodedata.is_normalized("NFC", name) for name in names):
            raise SystemExit("Có tên file chưa được chuẩn hóa NFC")
        if not all(info.flag_bits & 0x800 for info in archive.infolist()):
            raise SystemExit("Có tên file chưa bật cờ UTF-8")
        bad = archive.testzip()
        if bad:
            raise SystemExit(f"File ZIP bị lỗi CRC: {bad}")

    print(f"Đã tạo ZIP Windows: {destination}")
    print(f"Đã kiểm tra: {len(files)} file, NFC, UTF-8, CRC hợp lệ")


if __name__ == "__main__":
    main()
