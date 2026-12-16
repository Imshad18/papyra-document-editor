"""A self-contained reader for legacy Word 97-2003 (.doc) binary files.

.doc is an OLE2 compound file holding a "WordDocument" stream and a table
stream.  This module walks the compound file, reads the File Information
Block, follows the piece table and reassembles the real document text with
its paragraph breaks - so Papyra opens .doc files on a machine with no
Word and no LibreOffice installed.

Character formatting lives in separate binary run tables; this reader
deliberately stops at text and paragraph structure, which is what matters
for getting the content back, and says so plainly to the caller.
"""
from __future__ import annotations

import html
import struct

SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE


class NotADocFile(ValueError):
    pass


# --------------------------------------------------------------------------
# OLE2 / compound file
# --------------------------------------------------------------------------
class CompoundFile:
    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != SIGNATURE:
            raise NotADocFile("Not a Word 97-2003 document "
                              "(no compound-file signature).")
        self.data = data
        self.sector_size = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mini_size = 1 << struct.unpack_from("<H", data, 0x20)[0]
        self.dir_start = struct.unpack_from("<I", data, 0x30)[0]
        self.mini_cutoff = struct.unpack_from("<I", data, 0x38)[0]
        self.mini_fat_start = struct.unpack_from("<I", data, 0x3C)[0]
        self.difat_start = struct.unpack_from("<I", data, 0x44)[0]
        self.difat_count = struct.unpack_from("<I", data, 0x48)[0]
        self.fat_count = struct.unpack_from("<I", data, 0x2C)[0]
        self.fat = self._read_fat()
        self.mini_fat = self._read_chain_array(self.mini_fat_start)
        self.entries = self._read_directory()
        self.mini_stream = self._read_mini_stream()

    # -- sectors -------------------------------------------------------
    def _sector(self, index: int) -> bytes:
        start = 512 + index * self.sector_size
        chunk = self.data[start:start + self.sector_size]
        if len(chunk) < self.sector_size:
            chunk += b"\0" * (self.sector_size - len(chunk))
        return chunk

    def _read_fat(self):
        sectors = list(struct.unpack_from("<109I", self.data, 0x4C))
        nxt, left = self.difat_start, self.difat_count
        per = self.sector_size // 4
        while nxt not in (ENDOFCHAIN, FREESECT) and left > 0:
            block = self._sector(nxt)
            values = struct.unpack_from(f"<{per}I", block, 0)
            sectors.extend(values[:-1])
            nxt = values[-1]
            left -= 1
        fat: list[int] = []
        for sect in sectors[:max(self.fat_count, 0)]:
            if sect in (FREESECT, ENDOFCHAIN):
                continue
            fat.extend(struct.unpack_from(f"<{per}I", self._sector(sect), 0))
        return fat

    def _read_chain_array(self, start: int):
        per = self.sector_size // 4
        out: list[int] = []
        sect, guard = start, 0
        while sect not in (ENDOFCHAIN, FREESECT) and guard < 1_000_000:
            out.extend(struct.unpack_from(f"<{per}I", self._sector(sect), 0))
            sect = self.fat[sect] if sect < len(self.fat) else ENDOFCHAIN
            guard += 1
        return out

    def _chain(self, start: int, fat) -> list[int]:
        out, sect, guard = [], start, 0
        while sect not in (ENDOFCHAIN, FREESECT) and guard < 1_000_000:
            out.append(sect)
            sect = fat[sect] if sect < len(fat) else ENDOFCHAIN
            guard += 1
        return out

    # -- directory -----------------------------------------------------
    def _read_directory(self):
        raw = b"".join(self._sector(s)
                       for s in self._chain(self.dir_start, self.fat))
        entries = []
        for off in range(0, len(raw) - 127, 128):
            name_len = struct.unpack_from("<H", raw, off + 0x40)[0]
            name = raw[off:off + max(0, name_len - 2)].decode(
                "utf-16-le", "ignore")
            entries.append({
                "name": name,
                "type": raw[off + 0x42],
                "start": struct.unpack_from("<I", raw, off + 0x74)[0],
                "size": struct.unpack_from("<Q", raw, off + 0x78)[0],
            })
        return entries

    def _read_mini_stream(self) -> bytes:
        root = next((e for e in self.entries if e["type"] == 5), None)
        if root is None:
            return b""
        return b"".join(self._sector(s)
                        for s in self._chain(root["start"], self.fat))

    # -- streams -------------------------------------------------------
    def stream(self, name: str) -> bytes:
        entry = next((e for e in self.entries
                      if e["type"] == 2 and e["name"] == name), None)
        if entry is None:
            raise KeyError(name)
        size = entry["size"]
        if size < self.mini_cutoff:
            out = b"".join(
                self.mini_stream[s * self.mini_size:(s + 1) * self.mini_size]
                for s in self._chain(entry["start"], self.mini_fat))
        else:
            out = b"".join(self._sector(s)
                           for s in self._chain(entry["start"], self.fat))
        return out[:size]

    def has(self, name: str) -> bool:
        return any(e["type"] == 2 and e["name"] == name for e in self.entries)


# --------------------------------------------------------------------------
# Word document text
# --------------------------------------------------------------------------
def doc_to_text(path: str) -> str:
    with open(path, "rb") as fh:
        data = fh.read()
    cfb = CompoundFile(data)
    try:
        wd = cfb.stream("WordDocument")
    except KeyError:
        raise NotADocFile("This file is an OLE2 container but holds no Word "
                          "document stream.")
    if len(wd) < 0x200:
        raise NotADocFile("The Word document stream is too short to read.")

    flags = struct.unpack_from("<H", wd, 0x0A)[0]
    table_name = "1Table" if flags & 0x0200 else "0Table"
    table = b""
    for name in (table_name, "1Table", "0Table"):
        if cfb.has(name):
            table = cfb.stream(name)
            break

    fc_min, fc_mac = struct.unpack_from("<II", wd, 0x18)
    fc_clx, lcb_clx = struct.unpack_from("<II", wd, 0x01A2)

    pieces = []
    if table and lcb_clx and fc_clx + lcb_clx <= len(table):
        pieces = _piece_table(table[fc_clx:fc_clx + lcb_clx])

    if pieces:
        chunks = []
        for cp_start, cp_end, fc, compressed in pieces:
            count = cp_end - cp_start
            if count <= 0:
                continue
            if compressed:
                raw = wd[fc:fc + count]
                chunks.append(raw.decode("cp1252", "replace"))
            else:
                raw = wd[fc:fc + count * 2]
                chunks.append(raw.decode("utf-16-le", "replace"))
        text = "".join(chunks)
    else:
        # Word 6/95 and damaged piece tables: the text sits in one run
        if not (0 < fc_min < fc_mac <= len(wd)):
            raise NotADocFile("The document's text table could not be read.")
        text = wd[fc_min:fc_mac].decode("cp1252", "replace")

    return _clean(text)


def _piece_table(clx: bytes):
    """Walk the CLX to its piece table and return the text pieces."""
    pos = 0
    while pos < len(clx):
        kind = clx[pos]
        if kind == 1:                                   # Prc - skip it
            if pos + 3 > len(clx):
                break
            size = struct.unpack_from("<H", clx, pos + 1)[0]
            pos += 3 + size
        elif kind == 2:                                 # Pcdt - the one we want
            if pos + 5 > len(clx):
                break
            lcb = struct.unpack_from("<I", clx, pos + 1)[0]
            return _plc_pcd(clx[pos + 5:pos + 5 + lcb])
        else:
            break
    return []


def _plc_pcd(blob: bytes):
    if len(blob) < 16:
        return []
    count = (len(blob) - 4) // 12
    pieces = []
    for i in range(count):
        cp_start = struct.unpack_from("<I", blob, i * 4)[0]
        cp_end = struct.unpack_from("<I", blob, (i + 1) * 4)[0]
        pcd = (count + 1) * 4 + i * 8
        fc = struct.unpack_from("<I", blob, pcd + 2)[0]
        if fc & 0x40000000:
            pieces.append((cp_start, cp_end, (fc & 0x3FFFFFFF) >> 1, True))
        else:
            pieces.append((cp_start, cp_end, fc & 0x3FFFFFFF, False))
    return pieces


def _clean(text: str) -> str:
    out = []
    skip_field = False
    for ch in text:
        code = ord(ch)
        if code == 0x13:              # start of a field's instructions
            skip_field = True
            continue
        if code == 0x14:              # start of the field's result
            skip_field = False
            continue
        if code == 0x15:
            skip_field = False
            continue
        if skip_field:
            continue
        if code in (0x0D, 0x07):      # paragraph / cell end
            out.append("\n")
        elif code == 0x0B:            # line break
            out.append("\n")
        elif code == 0x0C:            # page break
            out.append("\n")
        elif code == 0x1E:
            out.append("-")
        elif code == 0x1F:
            out.append("")
        elif code in (0x01, 0x02, 0x05, 0x08):
            continue                  # embedded picture / annotation anchors
        elif code == 0x09:
            out.append("\t")
        elif code < 0x20 and code not in (0x0A,):
            continue
        else:
            out.append(ch)
    cleaned = "".join(out).replace("\x00", "")
    lines = [ln.rstrip() for ln in cleaned.split("\n")]
    return "\n".join(lines)


def doc_to_html(path: str) -> str:
    text = doc_to_text(path)
    if not text.strip():
        raise NotADocFile("No readable text was found in this .doc file.")
    body = []
    for line in text.split("\n"):
        if not line.strip():
            body.append("<p><br></p>")
        else:
            body.append("<p>" + html.escape(line).replace(
                "\t", "&nbsp;&nbsp;&nbsp;&nbsp;") + "</p>")
    return ("<html><head><meta charset='utf-8'></head>"
            "<body style=\"font-family:Calibri;font-size:11pt\">"
            + "".join(body) + "</body></html>")
