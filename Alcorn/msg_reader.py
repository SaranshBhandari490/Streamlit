"""
Minimal, dependency-free reader for Outlook .msg files (OLE2 / CFB format).

Only what the quote app needs: the mail's subject / sender / date and its
attachments (name + bytes), including attachments of forwarded mails that are
embedded inside the .msg.

    mail = read_msg(file_bytes)
    mail["subject"], mail["sender"], mail["date"]
    mail["attachments"]  -> [{"name": "...pdf", "data": b"..."}]  (nested too)
"""

import struct

_FREESECT = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_NOSTREAM = 0xFFFFFFFF
_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class MsgError(Exception):
    pass


class _CFB:
    """Compound File Binary reader: directory tree + stream access."""

    def __init__(self, data):
        if data[:8] != _MAGIC:
            raise MsgError("Not an Outlook .msg (OLE2) file.")
        self.d = data
        ver = struct.unpack_from("<H", data, 0x1A)[0]
        self.ssz = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mssz = 1 << struct.unpack_from("<H", data, 0x20)[0]
        n_fat = struct.unpack_from("<I", data, 0x2C)[0]
        dir_start = struct.unpack_from("<I", data, 0x30)[0]
        self.cutoff = struct.unpack_from("<I", data, 0x38)[0]
        minifat_start = struct.unpack_from("<I", data, 0x3C)[0]
        n_minifat = struct.unpack_from("<I", data, 0x40)[0]
        difat_start = struct.unpack_from("<I", data, 0x44)[0]
        n_difat = struct.unpack_from("<I", data, 0x48)[0]
        self._v4 = ver == 4

        # --- FAT sector list (109 in header, rest via DIFAT chain) ---
        fat_secs = [s for s in struct.unpack_from("<109I", data, 0x4C) if s < _ENDOFCHAIN]
        sec = difat_start
        per = self.ssz // 4 - 1
        for _ in range(n_difat):
            if sec >= _ENDOFCHAIN:
                break
            vals = struct.unpack_from("<%dI" % (per + 1), data, self._off(sec))
            fat_secs += [s for s in vals[:per] if s < _ENDOFCHAIN]
            sec = vals[per]
        fat = []
        for s in fat_secs[:max(n_fat, len(fat_secs))]:
            fat += struct.unpack_from("<%dI" % (self.ssz // 4), data, self._off(s))
        self.fat = fat

        # --- directory ---
        dir_bytes = self._read_chain(dir_start)
        self.entries = []
        for i in range(len(dir_bytes) // 128):
            e = dir_bytes[i * 128:(i + 1) * 128]
            nlen = struct.unpack_from("<H", e, 64)[0]
            name = e[:max(0, nlen - 2)].decode("utf-16-le", "replace")
            etype = e[66]
            left, right, child = struct.unpack_from("<III", e, 68)
            start = struct.unpack_from("<I", e, 116)[0]
            size = struct.unpack_from("<Q", e, 120)[0]
            if not self._v4:
                size &= 0xFFFFFFFF
            self.entries.append(
                {"name": name, "type": etype, "left": left, "right": right,
                 "child": child, "start": start, "size": size}
            )

        # --- mini stream + mini FAT ---
        root = self.entries[0]
        self.ministream = self._read_chain(root["start"]) if root["start"] < _ENDOFCHAIN else b""
        mf = self._read_chain(minifat_start) if n_minifat and minifat_start < _ENDOFCHAIN else b""
        self.minifat = list(struct.unpack("<%dI" % (len(mf) // 4), mf[:len(mf) // 4 * 4]))

    def _off(self, sec):
        return (sec + 1) * self.ssz

    def _read_chain(self, start):
        out, seen = [], set()
        sec = start
        while sec < _ENDOFCHAIN and sec not in seen:
            seen.add(sec)
            off = self._off(sec)
            out.append(self.d[off:off + self.ssz])
            sec = self.fat[sec] if sec < len(self.fat) else _ENDOFCHAIN
        return b"".join(out)

    def _read_mini_chain(self, start):
        out, seen = [], set()
        sec = start
        while sec < _ENDOFCHAIN and sec not in seen:
            seen.add(sec)
            off = sec * self.mssz
            out.append(self.ministream[off:off + self.mssz])
            sec = self.minifat[sec] if sec < len(self.minifat) else _ENDOFCHAIN
        return b"".join(out)

    def stream(self, idx):
        e = self.entries[idx]
        if e["size"] < self.cutoff:
            return self._read_mini_chain(e["start"])[:e["size"]]
        return self._read_chain(e["start"])[:e["size"]]

    def children(self, idx):
        """Directory indexes of the direct children of a storage."""
        out, stack = [], []
        node = self.entries[idx]["child"]
        seen = set()
        while stack or node != _NOSTREAM:
            while node != _NOSTREAM and node not in seen and node < len(self.entries):
                seen.add(node)
                stack.append(node)
                node = self.entries[node]["left"]
            if not stack:
                break
            node = stack.pop()
            out.append(node)
            node = self.entries[node]["right"]
        return out


def _decode_text(raw, tag):
    """tag is the 4-hex type: 001F = UTF-16, 001E = 8-bit."""
    if tag.upper() == "001F":
        return raw.decode("utf-16-le", "replace").rstrip("\x00")
    for enc in ("utf-8", "cp1252"):
        try:
            return raw.decode(enc).rstrip("\x00")
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1").rstrip("\x00")


def _substg(cfb, storage_idx):
    """{prop_id(4 hex upper): (type_tag, idx)} for every __substg1.0_ stream
    directly inside a storage."""
    props = {}
    for ci in cfb.children(storage_idx):
        n = cfb.entries[ci]["name"]
        if n.startswith("__substg1.0_") and len(n) >= 20:
            pid, ptype = n[12:16].upper(), n[16:20].upper()
            props[pid] = (ptype, ci)
    return props


def _text_prop(cfb, props, pid):
    if pid not in props:
        return ""
    ptype, ci = props[pid]
    if ptype not in ("001F", "001E"):
        return ""
    return _decode_text(cfb.stream(ci), ptype)


def _walk_message(cfb, msg_idx, depth=0):
    """Read subject/sender/date + attachments from a message storage (the root
    entry, or an embedded-message storage)."""
    props = _substg(cfb, msg_idx)
    mail = {
        "subject": _text_prop(cfb, props, "0037"),
        "sender": _text_prop(cfb, props, "0C1A") or _text_prop(cfb, props, "0042"),
        "sender_email": _text_prop(cfb, props, "0C1F") or _text_prop(cfb, props, "5D01"),
        "date": "",
        "attachments": [],
    }

    # Date: from the transport headers when present (PR_TRANSPORT_MESSAGE_HEADERS).
    hdr = _text_prop(cfb, props, "007D")
    for line in hdr.splitlines():
        if line.lower().startswith("date:"):
            mail["date"] = line[5:].strip()
            break

    for ci in cfb.children(msg_idx):
        e = cfb.entries[ci]
        if e["type"] != 1 or not e["name"].startswith("__attach_version1.0_#"):
            continue
        ap = _substg(cfb, ci)
        name = (_text_prop(cfb, ap, "3707") or _text_prop(cfb, ap, "3704")
                or _text_prop(cfb, ap, "3001") or "attachment")
        mime = _text_prop(cfb, ap, "370E")
        data_entry = ap.get("3701")
        if data_entry is None:
            continue
        ptype, di = data_entry
        if ptype == "000D":
            # Embedded .msg (a forwarded / attached mail): recurse.
            if depth < 5:
                inner = _walk_message(cfb, di, depth + 1)
                inner_name = name if name.lower().endswith(".msg") else (name or inner["subject"] or "embedded") + ".msg"
                mail["attachments"].append(
                    {"name": inner_name, "data": None, "mime": "message/rfc822", "mail": inner}
                )
        else:
            mail["attachments"].append({"name": name, "data": cfb.stream(di), "mime": mime})
    return mail


def read_msg(file_bytes):
    """Parse a .msg file (bytes) -> dict with subject, sender, sender_email,
    date, attachments. Embedded mails appear as attachments with a 'mail' key."""
    if hasattr(file_bytes, "getvalue"):
        file_bytes = file_bytes.getvalue()
    elif hasattr(file_bytes, "read"):
        file_bytes = file_bytes.read()
    cfb = _CFB(bytes(file_bytes))
    return _walk_message(cfb, 0)


def iter_pdf_attachments(mail):
    """Yield (filename, bytes) for every PDF attached to the mail, including
    PDFs inside embedded mails. A PDF is recognised by its extension, its MIME
    type, or its '%PDF' header."""
    for att in mail["attachments"]:
        if att.get("mail") is not None:
            yield from iter_pdf_attachments(att["mail"])
            continue
        data = att["data"] or b""
        name = att["name"] or "attachment"
        is_pdf = (
            name.lower().endswith(".pdf")
            or "pdf" in (att.get("mime") or "").lower()
            or data[:5] == b"%PDF-"
        )
        if is_pdf and data[:5] == b"%PDF-":
            if not name.lower().endswith(".pdf"):
                name += ".pdf"
            yield name, data


def iter_all_attachments(mail):
    """Yield (filename, size_in_bytes) for every attachment, including those of
    embedded mails. Used to show what was in a mail besides the quotes."""
    for att in mail["attachments"]:
        if att.get("mail") is not None:
            yield from iter_all_attachments(att["mail"])
        else:
            yield att["name"] or "attachment", len(att["data"] or b"")
