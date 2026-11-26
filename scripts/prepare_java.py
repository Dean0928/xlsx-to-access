"""Build the Mac backend from pinned Maven Central dependencies (JDK 17+)."""
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import urllib.request

root = Path(__file__).resolve().parents[1]
runtime = root / "java" / "runtime"
runtime.mkdir(exist_ok=True)
artifacts = {
    "com/healthmarketscience/jackcess/jackcess/4.0.10/jackcess-4.0.10":
        "adf3f6f513c888f158862b00cf2db51ad6309732105e6de4bfd747670f60a033",
    "org/apache/commons/commons-lang3/3.18.0/commons-lang3-3.18.0":
        "4eeeae8d20c078abb64b015ec158add383ac581571cddc45c68f0c9ae0230720",
    "commons-logging/commons-logging/1.2/commons-logging-1.2":
        "daddea1ea0be0f56978ab3006b8ac92834afeefbd9b7e4e6316fca57df0fa636",
}
for artifact, expected in artifacts.items():
    filename = Path(artifact).name + ".jar"
    dest = runtime / filename
    if not dest.exists():
        with urllib.request.urlopen(f"https://repo.maven.apache.org/maven2/{artifact}.jar", timeout=60) as response:
            payload = response.read()
    else:
        payload = dest.read_bytes()
    if hashlib.sha256(payload).hexdigest() != expected:
        raise SystemExit(f"SHA-256 mismatch: {filename}")
    dest.write_bytes(payload)

java_home = os.environ.get("JAVA_HOME")
def jdk_tool(name):
    return str(Path(java_home) / "bin" / name) if java_home else name

subprocess.run([jdk_tool("javac"), "--release", "17", "-cp", str(runtime / "*"), "-d", str(runtime),
                str(root / "java" / "AccessWriter.java")], check=True)
jre = runtime / "jre"
if jre.exists():
    shutil.rmtree(jre)
subprocess.run([jdk_tool("jlink"), "--add-modules", "java.base,java.logging,java.desktop,java.sql",
                "--strip-debug", "--no-man-pages", "--no-header-files", "--output", str(jre)], check=True)
