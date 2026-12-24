"""Read just the main Word document as text. Never extract files or follow relationships."""
from __future__ import annotations

import io
from xml.parsers import expat
import zipfile
import zlib


def document_text(data: bytes, limit: int) -> str:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            part = package.getinfo("word/document.xml")
            if (part.file_size > limit or part.flag_bits & 1
                    or part.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED)):
                raise ValueError
            with package.open(part) as stream:
                document = stream.read(limit + 1)
    except (KeyError, OSError, EOFError, RuntimeError, zipfile.BadZipFile, zlib.error) as exc:
        raise ValueError from exc
    if len(document) > limit:
        raise ValueError

    # Stream the text into a single string. Ignore field instructions, links, media and formatting.
    word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main "
    path: list[str] = []
    out = io.StringIO()

    def reject_doctype(*args):
        raise ValueError

    def start(name, attrs):
        if len(path) >= 128 or (not path and name != word + "document"):
            raise ValueError
        path.append(name)
        if len(path) < 3 or path[1] != word + "body" or path[-2] != word + "r":
            return
        if name == word + "tab":
            out.write("\t")
        elif name in (word + "br", word + "cr"):
            out.write("\n")

    def text(value):
        if len(path) > 2 and path[1] == word + "body" and path[-1] == word + "t":
            out.write(value)

    def end(name):
        path.pop()
        if name == word + "p":
            out.write("\n")

    parser = expat.ParserCreate(namespace_separator=" ")
    parser.StartDoctypeDeclHandler = reject_doctype
    parser.StartElementHandler = start
    parser.CharacterDataHandler = text
    parser.EndElementHandler = end
    try:
        parser.Parse(document, True)
    except (expat.ExpatError, LookupError) as exc:
        raise ValueError from exc
    result = out.getvalue().rstrip("\n")
    if not result.strip() or len(result) > limit:
        raise ValueError
    return result
