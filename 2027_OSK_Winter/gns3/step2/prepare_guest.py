"""Build a disposable Debian guest from a staged or locally installed package tree."""

import argparse
import lzma
import os
import re
import shutil
import stat
import subprocess
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
BINARIES = (
    ("/usr/bin/busybox", "/bin/busybox"),
    ("/usr/sbin/ip", "/sbin/ip"),
    ("/usr/bin/vtysh", "/usr/bin/vtysh"),
    ("/usr/lib/frr/mgmtd", "/usr/lib/frr/mgmtd"),
    ("/usr/lib/frr/zebra", "/usr/lib/frr/zebra"),
    ("/usr/lib/frr/bgpd", "/usr/lib/frr/bgpd"),
    ("/usr/bin/iperf3", "/usr/bin/iperf3"),
    # pthread_cancel loads this at runtime, so ldd on iperf3 does not list it.
    ("/usr/lib/x86_64-linux-gnu/libgcc_s.so.1", "/lib/x86_64-linux-gnu/libgcc_s.so.1"),
)


def copy_binary(root, staging, origin, target):
    binary = staging / origin.lstrip("/")
    if not binary.exists():
        binary = Path(origin)
    output = root / target.lstrip("/")
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(binary, output)
    if target == "/bin/busybox":
        return
    library_dirs = (staging / "usr/lib/x86_64-linux-gnu", staging / "usr/lib/x86_64-linux-gnu/frr")
    env = dict(os.environ, LD_LIBRARY_PATH=os.pathsep.join(map(str, library_dirs)))
    ld_output = subprocess.check_output(["ldd", str(binary)], env=env, text=True)
    if "not found" in ld_output:
        raise RuntimeError(f"Missing runtime library for {binary}: {ld_output}")
    for library in re.findall(r"(/[^\s]+)\s+\(0x", ld_output):
        path = Path(library)
        try:
            relative = path.relative_to(staging)
        except ValueError:
            relative = path.relative_to("/")
        target = root / relative
        if relative.parts[:3] == ("usr", "lib", "x86_64-linux-gnu"):
            target = root / "lib/x86_64-linux-gnu" / relative.name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, target)


def write_archive(root, target):
    """Write the initramfs-compatible newc cpio layout."""
    def write_entry(stream, inode, name, mode, data):
        filename = name.encode() + b"\0"
        fields = (inode, mode, 0, 0, 1, 0, len(data), 0, 0, 0, 0, len(filename), 0)
        entry = b"070701" + "".join(f"{item:08x}" for item in fields).encode() + filename
        for part in (entry, data):
            stream.write(part)
            stream.write(b"\0" * (-len(part) % 4))

    with target.open("wb") as stream:
        for inode, path in enumerate(sorted(root.rglob("*")), start=1):
            mode = path.stat().st_mode
            data = path.read_bytes() if stat.S_ISREG(mode) else b""
            write_entry(stream, inode, path.relative_to(root).as_posix(), mode, data)
        write_entry(stream, 0, "TRAILER!!!", 0, b"")


def prepare(staging, kernel, output, probe=None):
    module = (staging / "usr/lib/modules" / kernel.name.removeprefix("vmlinuz-") /
              "kernel/drivers/net/ethernet/intel/e1000/e1000.ko.xz")
    if not module.exists():
        module = Path("/") / module.relative_to(staging)
    output.mkdir(parents=True, exist_ok=True)
    shutil.copy2(kernel, output / "vmlinuz")
    with tempfile.TemporaryDirectory() as temporary:
        root = Path(temporary)
        for name in ("boot", "dev", "proc", "sys", "run", "tmp", "etc/frr", "etc/pam.d", "var/log", "var/lib", "var/tmp", "lab"):
            (root / name).mkdir(parents=True, exist_ok=True)
        for origin, target in BINARIES:
            copy_binary(root, staging, origin, target)
        for name in ("pam_rootok.so", "pam_permit.so"):
            origin = f"/usr/lib/x86_64-linux-gnu/security/{name}"
            copy_binary(root, staging, origin, origin.replace("/usr/lib/", "/lib/", 1))
        (root / "etc/pam.d/frr").write_text(
            "auth required /lib/x86_64-linux-gnu/security/pam_rootok.so\n"
            "account required /lib/x86_64-linux-gnu/security/pam_permit.so\n"
        )
        (root / "etc/frr/vtysh.conf").write_text("service integrated-vtysh-config\n")
        (root / "boot/e1000.ko").write_bytes(lzma.decompress(module.read_bytes()))
        (root / "etc/passwd").write_text("root:x:0:0:root:/:/bin/sh\nfrr:x:111:111:FRR:/:/bin/sh\n")
        (root / "etc/group").write_text("root:x:0:\nfrr:x:111:\nfrrvty:x:112:root,frr\n")
        shutil.copy2(HERE / "guest-init.sh", root / "init")
        (root / "init").chmod(0o755)
        for conf in (ROOT / "configs/step2").glob("*.conf"):
            shutil.copy2(conf, root / "lab" / conf.name)
        if probe is not None:
            shutil.copy2(probe, root / "usr/bin/mpo-probe")
        write_archive(root, output / "guest.cpio")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--staging", type=Path, default=Path("/"))
    parser.add_argument("--kernel", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--probe", type=Path, help="Optional statically linked Step 4 probe")
    args = parser.parse_args()
    prepare(args.staging.resolve(), args.kernel.resolve(), args.output.resolve(), args.probe)


if __name__ == "__main__":
    main()
