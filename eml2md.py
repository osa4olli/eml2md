#!/usr/bin/env python3
"""Convert an .eml file into a readable Markdown document plus its attachments.

Usage:
    python eml2md.py mail.eml output/

Creates one folder per email below the output directory:

    output/2026-08-05_quarterly-report/
        email.md              the message itself
        01_report.pdf         attachment, original
        01_report.pdf.md      attachment, converted to markdown
        02_photo.jpg          image, kept as-is
        03_fwd.eml            nested email, original
        03_fwd.eml.md         nested email, converted
        03_01_contract.pdf    attachment of the nested email
"""

from __future__ import annotations

import argparse
import base64
import io
import mimetypes
import os
import quopri
import re
import sys
import unicodedata
import zipfile
from dataclasses import dataclass, field
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import parsedate_to_datetime
from pathlib import Path

from markitdown import MarkItDown, StreamInfo

MAX_DEPTH = 5
MAX_SLUG_LEN = 60
MAX_NAME_LEN = 80

IMAGE_EXTENSIONS = {
    ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".svg",
    ".tif", ".tiff", ".ico", ".heic", ".heif", ".avif",
}

ARCHIVE_EXTENSIONS = {".zip"}
EMAIL_EXTENSIONS = {".eml"}

# Binary formats markitdown understands — these must not be rejected by the
# "looks like binary junk" guard.
BINARY_DOCUMENT_EXTENSIONS = {
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx",
    ".odt", ".ods", ".odp", ".epub", ".rtf", ".msg", ".ipynb",
    ".wav", ".mp3", ".m4a", ".flac", ".zip",
}

# Headers shown as a block under the subject heading. The subject itself is
# the heading, so it is not repeated here.
HEADER_LABELS = ["From", "To", "Cc", "Bcc", "Reply-To", "Date"]


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #

def slugify(text: str, maxlen: int = MAX_SLUG_LEN) -> str:
    """Lowercase ascii slug, safe for use as a path component."""
    text = unicodedata.normalize("NFKD", text or "")
    text = text.encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^a-zA-Z0-9]+", "-", text).strip("-").lower()
    text = re.sub(r"-{2,}", "-", text)
    return text[:maxlen].strip("-")


def sanitize_filename(name: str, fallback: str = "attachment") -> str:
    """Turn an arbitrary attachment name into a safe, flat filename."""
    name = (name or "").replace("\\", "/").split("/")[-1]
    name = unicodedata.normalize("NFKD", name)
    name = name.encode("ascii", "ignore").decode("ascii")
    name = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("._-")
    name = re.sub(r"_{2,}", "_", name)
    if not name:
        name = fallback
    stem, dot, ext = name.rpartition(".")
    if dot and len(ext) <= 10:
        stem = stem[: MAX_NAME_LEN - len(ext) - 1] or fallback
        name = f"{stem}.{ext}"
    else:
        name = name[:MAX_NAME_LEN]
    return name


def human_size(num: int) -> str:
    step = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if step < 1024 or unit == "GB":
            return f"{step:.0f} {unit}" if unit == "B" else f"{step:.1f} {unit}"
        step /= 1024
    return f"{num} B"


def yaml_scalar(value) -> str:
    if value is None:
        return '""'
    text = str(value).replace("\\", "\\\\").replace('"', '\\"')
    text = text.replace("\n", " ").replace("\r", " ")
    return f'"{text}"'


def yaml_list(values) -> str:
    return "[" + ", ".join(yaml_scalar(v) for v in values) + "]"


def unique_path(directory: Path, name: str) -> Path:
    """Return a path inside *directory* that does not exist yet."""
    candidate = directory / name
    if not candidate.exists():
        return candidate
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    counter = 2
    while True:
        suffix = f"_{counter}"
        candidate = directory / (f"{stem}{suffix}.{ext}" if ext else f"{stem}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def extension_of(name: str) -> str:
    return os.path.splitext(name)[1].lower()


def is_image(content_type: str, filename: str) -> bool:
    return content_type.startswith("image/") or extension_of(filename) in IMAGE_EXTENSIONS


def looks_binary(data: bytes) -> bool:
    """True for data that is not text and not a known document format.

    Without this guard markitdown happily reinterprets arbitrary bytes as text
    and produces pages of mojibake.
    """
    sample = data[:8192]
    if not sample:
        return False
    if b"\x00" in sample:
        return True
    try:
        sample.decode("utf-8")
        return False
    except UnicodeDecodeError:
        pass
    control = sum(1 for byte in sample if byte < 9 or 13 < byte < 32)
    return control / len(sample) > 0.05


def guess_content_type(filename: str, fallback: str = "application/octet-stream") -> str:
    guessed, _ = mimetypes.guess_type(filename)
    return guessed or fallback


# --------------------------------------------------------------------------- #
# email inspection
# --------------------------------------------------------------------------- #

def header_text(msg: EmailMessage, name: str) -> str:
    value = msg.get(name)
    return "" if value is None else str(value).strip()


def header_addresses(msg: EmailMessage, name: str) -> list[str]:
    """Bare addresses of a header, for the frontmatter."""
    out: list[str] = []
    try:
        for header in msg.get_all(name, []):
            for addr in getattr(header, "addresses", ()):
                out.append(addr.addr_spec or str(addr))
    except Exception:
        pass
    if not out:
        raw = header_text(msg, name)
        if raw:
            out = [raw]
    return out


def message_datetime(msg: EmailMessage):
    raw = msg.get("Date")
    if raw is None:
        return None
    try:
        return raw.datetime
    except Exception:
        pass
    try:
        return parsedate_to_datetime(str(raw))
    except Exception:
        return None


def part_filename(part: EmailMessage, index: int) -> str:
    name = part.get_filename()
    if not name:
        content_type = part.get_content_type()
        if content_type == "message/rfc822":
            sub = part.get_content()
            subject = sub.get("Subject") if isinstance(sub, EmailMessage) else None
            name = f"{slugify(str(subject)) or 'message'}.eml"
        else:
            ext = part.get_content_subtype()
            ext = re.sub(r"[^a-z0-9]+", "", ext.lower())[:8] or "bin"
            name = f"part_{index:02d}.{ext}"
    return name


def collect_attachments(msg: EmailMessage) -> list[EmailMessage]:
    """Every leaf part that is not a rendering of the message body.

    Unlike ``iter_attachments`` this also picks up inline (cid:) images that
    live inside a multipart/related next to the HTML body.
    """
    body_part = msg.get_body(preferencelist=("plain", "html"))
    leaves: list[EmailMessage] = []

    def walk(part: EmailMessage) -> None:
        if part.is_multipart() and part.get_content_type() != "message/rfc822":
            for sub in part.iter_parts():
                walk(sub)
        else:
            leaves.append(part)

    walk(msg)

    attachments = []
    for part in leaves:
        if part is body_part:
            continue
        disposition = (part.get_content_disposition() or "").lower()
        if disposition != "attachment":
            # An alternative rendering of the body (e.g. the HTML twin of the
            # plain text part) carries no filename and is not an attachment.
            if part.get_content_type() in ("text/plain", "text/html") and not part.get_filename():
                continue
        attachments.append(part)
    return attachments


def looks_like_email(data: bytes) -> bool:
    return bool(re.match(rb"[A-Za-z][A-Za-z0-9-]{1,40}:", data[:4096].lstrip()))


def rfc822_bytes(part: EmailMessage) -> bytes:
    """Raw bytes of an attached message.

    Python parses a message/rfc822 part into a sub-message without honouring a
    Content-Transfer-Encoding on the container, so a base64-wrapped attached
    mail (which several mailers produce) arrives as an encoded blob. Undo that
    when the decoded result actually looks like a message.
    """
    payload = part.get_payload()
    raw = b""
    if isinstance(payload, list) and payload:
        first = payload[0]
        raw = first.as_bytes() if hasattr(first, "as_bytes") else str(first).encode()
    elif isinstance(payload, str):
        raw = payload.encode("utf-8", "replace")

    encoding = (part.get("Content-Transfer-Encoding") or "").strip().lower()
    if encoding in ("base64", "quoted-printable") and not looks_like_email(raw):
        try:
            decoded = (
                base64.b64decode(raw) if encoding == "base64" else quopri.decodestring(raw)
            )
        except Exception:
            decoded = b""
        if looks_like_email(decoded):
            return decoded
    return raw


def part_bytes(part: EmailMessage) -> bytes:
    if part.get_content_type() == "message/rfc822":
        return rfc822_bytes(part)
    data = part.get_payload(decode=True)
    if data is None:
        try:
            content = part.get_content()
        except Exception:
            content = ""
        data = content.encode("utf-8", "replace") if isinstance(content, str) else b""
    return data


# --------------------------------------------------------------------------- #
# conversion
# --------------------------------------------------------------------------- #

@dataclass
class Attachment:
    """One converted attachment, as rendered in the parent's markdown."""
    display_name: str
    content_type: str
    size: int
    original: str | None = None          # filename of the stored original
    markdown: str | None = None          # filename of the converted markdown
    kind: str = "file"                   # file | image | email | archive
    inline: bool = False
    note: str = ""
    children: list["Attachment"] = field(default_factory=list)


class Converter:
    def __init__(self, out_dir: Path, verbose: bool = True):
        self.out_dir = out_dir
        self.verbose = verbose
        self.markitdown = MarkItDown(enable_plugins=False)
        self.warnings: list[str] = []

    # -- output ----------------------------------------------------------- #

    def log(self, message: str) -> None:
        if self.verbose:
            print(message)

    def warn(self, message: str) -> None:
        self.warnings.append(message)
        print(f"warning: {message}", file=sys.stderr)

    def write_bytes(self, name: str, data: bytes) -> str:
        path = unique_path(self.out_dir, name)
        path.write_bytes(data)
        self.log(f"  wrote {path.name} ({human_size(len(data))})")
        return path.name

    def write_text(self, name: str, text: str) -> str:
        path = unique_path(self.out_dir, name)
        path.write_text(text, encoding="utf-8")
        self.log(f"  wrote {path.name}")
        return path.name

    # -- markitdown ------------------------------------------------------- #

    def to_markdown(self, data: bytes, filename: str, content_type: str) -> tuple[str | None, str]:
        """Convert bytes to markdown. Returns (markdown, error_message)."""
        extension = extension_of(filename) or None
        mimetype = content_type if content_type and content_type != "application/octet-stream" else None
        try:
            result = self.markitdown.convert_stream(
                io.BytesIO(data),
                stream_info=StreamInfo(
                    filename=filename, extension=extension, mimetype=mimetype
                ),
            )
        except Exception as exc:  # markitdown raises for unsupported formats
            return None, f"{type(exc).__name__}: {exc}".strip()
        text = (result.text_content or "").strip()
        if not text:
            return "", "no extractable text (the file may be empty or image-only)"
        return text, ""

    # -- dispatch --------------------------------------------------------- #

    def handle_file(
        self,
        data: bytes,
        filename: str,
        content_type: str,
        index: str,
        depth: int,
        inline: bool = False,
    ) -> Attachment:
        """Store one file and, unless it is an image, convert it to markdown."""
        safe = sanitize_filename(filename)
        extension = extension_of(safe)
        att = Attachment(
            display_name=filename,
            content_type=content_type,
            size=len(data),
            inline=inline,
        )

        if is_image(content_type, safe):
            att.kind = "image"
            att.original = self.write_bytes(f"{index}_{safe}", data)
            return att

        if extension in EMAIL_EXTENSIONS or content_type == "message/rfc822":
            att.kind = "email"
            att.original = self.write_bytes(f"{index}_{safe}", data)
            if depth >= MAX_DEPTH:
                att.note = f"nesting deeper than {MAX_DEPTH} levels was not followed"
                return att
            try:
                nested = BytesParser(policy=policy.default).parsebytes(data)
                att.markdown, att.children = self.render_email(
                    nested, f"{att.original}.md", index, depth + 1
                )
            except Exception as exc:
                att.note = f"could not parse nested email: {type(exc).__name__}: {exc}"
            return att

        if extension in ARCHIVE_EXTENSIONS:
            att.kind = "archive"
            att.original = self.write_bytes(f"{index}_{safe}", data)
            att.children, att.note = self.handle_archive(data, index, depth)
            return att

        att.original = self.write_bytes(f"{index}_{safe}", data)

        if extension not in BINARY_DOCUMENT_EXTENSIONS and looks_binary(data):
            att.note = "binary file of an unknown format — kept as-is, not converted"
            return att

        markdown, error = self.to_markdown(data, safe, content_type)
        if markdown is None:
            att.note = f"could not convert: {error}"
            self.warn(f"{filename}: {error}")
        else:
            body = markdown if markdown else f"_{error}_"
            if error:
                att.note = error
            att.markdown = self.write_text(
                f"{att.original}.md",
                self.render_attachment_markdown(att, body),
            )
        return att

    def handle_archive(self, data: bytes, index: str, depth: int) -> tuple[list[Attachment], str]:
        if depth >= MAX_DEPTH:
            return [], f"nesting deeper than {MAX_DEPTH} levels was not followed"
        children: list[Attachment] = []
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                members = [i for i in archive.infolist() if not i.is_dir()]
                for number, info in enumerate(members, start=1):
                    try:
                        member_data = archive.read(info)
                    except Exception as exc:
                        children.append(
                            Attachment(
                                display_name=info.filename,
                                content_type="application/octet-stream",
                                size=info.file_size,
                                note=f"could not extract: {type(exc).__name__}: {exc}",
                            )
                        )
                        continue
                    children.append(
                        self.handle_file(
                            member_data,
                            info.filename,
                            guess_content_type(info.filename),
                            f"{index}_{number:02d}",
                            depth + 1,
                        )
                    )
        except Exception as exc:
            return children, f"could not read archive: {type(exc).__name__}: {exc}"
        return children, ""

    # -- email ------------------------------------------------------------ #

    def extract_body(self, msg: EmailMessage) -> tuple[str, str]:
        """Body text of a message, preferring text/plain. Returns (text, source)."""
        plain = msg.get_body(preferencelist=("plain",))
        if plain is not None:
            try:
                text = (plain.get_content() or "").strip()
                # Some mailers ship an empty text/plain stub next to the real
                # HTML body — fall through to the HTML part in that case.
                if text:
                    return text, "text/plain"
            except Exception as exc:
                self.warn(f"could not read the plain text body: {exc}")

        html = msg.get_body(preferencelist=("html",))
        if html is not None:
            try:
                raw = html.get_content() or ""
            except Exception as exc:
                self.warn(f"could not read the HTML body: {exc}")
                return "", "none"
            markdown, error = self.to_markdown(
                raw.encode("utf-8", "replace"), "body.html", "text/html"
            )
            if markdown:
                return markdown.strip(), "text/html"
            self.warn(f"could not convert the HTML body: {error}")
            return "", "text/html"

        if not msg.is_multipart() and msg.get_content_maintype() == "text":
            try:
                return (msg.get_content() or "").strip(), msg.get_content_type()
            except Exception:
                pass
        return "", "none"

    def render_email(
        self,
        msg: EmailMessage,
        md_name: str,
        prefix: str = "",
        depth: int = 0,
    ) -> tuple[str, list[Attachment]]:
        """Write the markdown for one message. Returns (filename, attachments)."""
        body, body_source = self.extract_body(msg)

        attachments: list[Attachment] = []
        for number, part in enumerate(collect_attachments(msg), start=1):
            index = f"{prefix}_{number:02d}" if prefix else f"{number:02d}"
            filename = part_filename(part, number)
            data = part_bytes(part)
            attachments.append(
                self.handle_file(
                    data,
                    filename,
                    part.get_content_type(),
                    index,
                    depth,
                    inline=(part.get_content_disposition() or "") == "inline",
                )
            )

        text = self.render_email_markdown(msg, body, body_source, attachments)
        return self.write_text(md_name, text), attachments

    # -- markdown rendering ------------------------------------------------ #

    def render_email_markdown(
        self,
        msg: EmailMessage,
        body: str,
        body_source: str,
        attachments: list[Attachment],
    ) -> str:
        subject = header_text(msg, "Subject") or "(no subject)"
        when = message_datetime(msg)

        lines = ["---"]
        lines.append(f"subject: {yaml_scalar(header_text(msg, 'Subject'))}")
        lines.append(f"from: {yaml_list(header_addresses(msg, 'From'))}")
        lines.append(f"to: {yaml_list(header_addresses(msg, 'To'))}")
        if msg.get("Cc"):
            lines.append(f"cc: {yaml_list(header_addresses(msg, 'Cc'))}")
        if msg.get("Bcc"):
            lines.append(f"bcc: {yaml_list(header_addresses(msg, 'Bcc'))}")
        if msg.get("Reply-To"):
            lines.append(f"reply_to: {yaml_list(header_addresses(msg, 'Reply-To'))}")
        lines.append(f"date: {yaml_scalar(when.isoformat() if when else header_text(msg, 'Date'))}")
        lines.append(f"message_id: {yaml_scalar(header_text(msg, 'Message-ID'))}")
        lines.append(f"body_source: {yaml_scalar(body_source)}")
        lines.append(f"attachments: {len(attachments)}")
        lines.append("---")
        lines.append("")
        lines.append(f"# {subject}")
        lines.append("")

        for label in HEADER_LABELS:
            value = header_text(msg, label)
            if value:
                lines.append(f"**{label}:** {value}  ")
        lines.append("")

        if attachments:
            lines.append("## Attachments")
            lines.append("")
            lines.extend(self.render_attachment_list(attachments))
            lines.append("")

        lines.append("## Message")
        lines.append("")
        lines.append(body if body else "_This message has no text body._")
        lines.append("")
        return "\n".join(lines)

    def render_attachment_list(self, attachments: list[Attachment], indent: int = 0) -> list[str]:
        pad = "  " * indent
        lines: list[str] = []
        for att in attachments:
            details = [att.content_type, human_size(att.size)]
            if att.inline:
                details.append("inline")
            links = []
            if att.markdown:
                links.append(f"[markdown]({att.markdown})")
            if att.original:
                links.append(f"[original]({att.original})")
            entry = f"{pad}- **{att.display_name}** — {', '.join(details)}"
            if links:
                entry += " — " + " · ".join(links)
            if att.note:
                entry += f" — _{att.note}_"
            lines.append(entry)
            if att.kind == "image" and att.original:
                lines.append(f"{pad}  ")
                lines.append(f"{pad}  ![{att.display_name}]({att.original})")
            if att.children:
                lines.extend(self.render_attachment_list(att.children, indent + 1))
        return lines

    def render_attachment_markdown(self, att: Attachment, body: str) -> str:
        lines = ["---"]
        lines.append(f"source: {yaml_scalar(att.original or att.display_name)}")
        lines.append(f"original_name: {yaml_scalar(att.display_name)}")
        lines.append(f"content_type: {yaml_scalar(att.content_type)}")
        lines.append(f"size: {att.size}")
        lines.append("---")
        lines.append("")
        lines.append(f"# {att.display_name}")
        lines.append("")
        lines.append(body)
        lines.append("")
        return "\n".join(lines)


# --------------------------------------------------------------------------- #
# entry point
# --------------------------------------------------------------------------- #

def email_folder_name(msg: EmailMessage, source: Path) -> str:
    when = message_datetime(msg)
    date = when.strftime("%Y-%m-%d") if when else "undated"
    subject = slugify(header_text(msg, "Subject")) or slugify(source.stem) or "no-subject"
    return f"{date}_{subject}"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert an .eml file and its attachments to markdown.",
    )
    parser.add_argument("eml", type=Path, help="the .eml file to convert")
    parser.add_argument("outdir", type=Path, help="directory to create the email folder in")
    parser.add_argument("-q", "--quiet", action="store_true", help="only report the result folder")
    args = parser.parse_args(argv)

    if not args.eml.is_file():
        print(f"error: no such file: {args.eml}", file=sys.stderr)
        return 2

    try:
        with args.eml.open("rb") as handle:
            msg = BytesParser(policy=policy.default).parse(handle)
    except Exception as exc:
        print(f"error: could not parse {args.eml}: {exc}", file=sys.stderr)
        return 1

    args.outdir.mkdir(parents=True, exist_ok=True)
    folder = unique_path(args.outdir, email_folder_name(msg, args.eml))
    folder.mkdir()

    converter = Converter(folder, verbose=not args.quiet)
    converter.log(f"{args.eml} -> {folder}/")
    converter.render_email(msg, "email.md")

    print(f"{folder}/email.md")
    if converter.warnings and not args.quiet:
        print(f"{len(converter.warnings)} warning(s) — see above.", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
