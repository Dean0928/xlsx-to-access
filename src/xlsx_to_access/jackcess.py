"""Write ACCDB using the bundled or locally prepared Jackcess library."""
import os
from pathlib import Path
import shutil
import struct
import subprocess
import sys
import tempfile

from .core import sheets


def build(source, destination, include_hidden=False, *, rules=None):
    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parents[2]
    support = base / "java" / "runtime"
    local_java = support / "jre" / "bin" / "java"
    java = str(local_java) if local_java.is_file() else shutil.which("java")
    if not java or not (support / "AccessWriter.class").is_file():
        raise RuntimeError("请使用完整的 Mac 应用，或先运行 scripts/prepare_java.py / Java backend unavailable")
    classpath = os.pathsep.join([str(support), str(support / "*")])
    mapping = []
    with tempfile.TemporaryFile() as errors, subprocess.Popen(
        [java, "-cp", classpath, "AccessWriter", str(destination.resolve())],
        stdin=subprocess.PIPE, stderr=errors,
    ) as writer:
        stream = writer.stdin

        def send_text(value):
            payload = value.encode("utf-8") if value is not None else b""
            stream.write(struct.pack(">i", len(payload) if value is not None else -1))
            stream.write(payload)

        try:
            for name, fields, rows, info in sheets(source, include_hidden, rules):
                send_text(name)
                stream.write(struct.pack(">i", len(fields)))
                send_text(info["primary_key"])
                for field in fields:
                    send_text(field)
                count = 0
                for row in rows:
                    stream.write(b"\x01")
                    for value in row:
                        send_text(value)
                    count += 1
                stream.write(b"\x00")
                info["rows"] = count
                mapping.append(info)
            if not mapping:
                raise ValueError("没有可导入的工作表 / No eligible worksheets")
            send_text(None)
            stream.close()
        except BrokenPipeError:
            writer.wait()
        except BaseException:
            writer.kill()
            writer.wait()
            raise
        if writer.wait() != 0:
            errors.seek(0)
            raise RuntimeError(errors.read(4000).decode("utf-8", errors="replace").strip()
                               or "Access writer failed")
    return mapping
