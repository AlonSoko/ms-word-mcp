"""Build an offline bundle of the server for one platform.

    uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64> [--src DIR] [--out DIR]

(any Python 3.11 or later runs it; it reads pyproject.toml with tomllib).
Every package the lock file pins needs a wheel for the platform: nothing is
built from source (OVERRIDES below names the exceptions).

A bundle is a folder, packed as <name>-<version>-offline-<platform>.tar.gz,
that holds a portable CPython 3.12 for that platform (the
python-build-standalone build uv installs), the server and every package it
needs installed into that Python, launchers, check.py, README.txt and the
version's own README.md. Nothing in it is downloaded when it runs.

Any machine with uv builds any of the three: uv fetches the other platforms'
Python and their packages' wheels. --src is the checkout to bundle (default:
this repository), so the templates here can build an earlier tag too.
"""
import argparse
import hashlib
import os
import re
import shutil
import stat
import subprocess
import sys
import tarfile
import tomllib
from pathlib import Path

KIT = Path(__file__).resolve().parent
PYTHON = "3.12"
PLATFORMS = {
    # platform: (uv's Python key, uv's --python-platform, label in README.txt)
    "win-x64": ("windows-x86_64", "x86_64-pc-windows-msvc", "x64"),
    "win-arm64": ("windows-aarch64", "aarch64-pc-windows-msvc", "ARM64"),
    "macos-arm64": ("macos-aarch64", "aarch64-apple-darwin", ""),
}
# Where a version the lock file pins has no wheel for a platform, the nearest
# one that has. Nothing is built from source: a bundle is made for another
# platform than the one building it.
OVERRIDES = {
    # cryptography (for mcp's OAuth client, through pyjwt[crypto]) 50.x ships
    # no Windows-on-ARM wheel; 51.0.1 does.
    "win-arm64": ["cryptography>=51.0.1"],
}
ARM_NOTE = ("\n\nThis is the build for Windows on ARM (Snapdragon PCs, Windows in Parallels on\n"
            "Apple silicon), where Word runs natively too.")


def run(*args, cwd=None, capture=False):
    print("+", " ".join(str(a) for a in args), flush=True)
    done = subprocess.run([str(a) for a in args], cwd=cwd, check=True, text=True,
                          stdout=subprocess.PIPE if capture else None)
    return done.stdout if capture else None


def portable_python(key, work):
    """The python-build-standalone CPython for `key`, as uv installs it."""
    store = work / "pythons"
    run("uv", "python", "install", f"cpython-{PYTHON}-{key}-none", "--install-dir", store)
    found = sorted(p for p in store.glob(f"cpython-{PYTHON}.*-{key}-none") if p.is_dir())
    if not found:
        sys.exit(f"uv installed no CPython {PYTHON} for {key} in {store}")
    return found[-1]


def fill(template, target, values, crlf):
    text = template.read_text(encoding="utf-8")
    for key, value in values.items():
        text = text.replace(key, value)
    first = text.split("\n", 1)[0]
    text = text.replace("@RULE@", "=" * len(first))
    left = re.findall(r"@[A-Z]+@", text)
    if left:
        sys.exit(f"{template.name}: no value for {', '.join(sorted(set(left)))}")
    target.write_text(text, encoding="utf-8", newline="\r\n" if crlf else "\n")


def main():
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("platform", choices=PLATFORMS)
    parser.add_argument("--src", type=Path, default=KIT.parent,
                        help="checkout to bundle (default: this repository)")
    parser.add_argument("--out", type=Path, default=KIT.parent / "build" / "offline",
                        help="where the bundle and its .tar.gz go")
    args = parser.parse_args()

    src = args.src.resolve()
    project = tomllib.loads((src / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    name, version = project["name"], project["version"]
    # The extras' packages go in too (the Mendeley extension's engine), so a
    # user can turn an extension on without a network.
    extras = sorted(project.get("optional-dependencies", {}))
    module = name.replace("-", "_")
    key, triple, arch = PLATFORMS[args.platform]
    windows = args.platform.startswith("win")

    work = args.out.resolve() / args.platform
    shutil.rmtree(work, ignore_errors=True)
    dist = work / "dist"
    dist.mkdir(parents=True)

    # The server's wheel and the exact versions its lock file pins.
    run("uv", "build", "--wheel", "--out-dir", dist, "--quiet", cwd=src)
    wheel = next(dist.glob(f"{module}-*.whl"))
    requirements = dist / "requirements.txt"
    requirements.write_text(run("uv", "export", "--frozen", "--no-dev", "--no-hashes",
                                "--no-emit-project", "--quiet",
                                *(f"--extra={e}" for e in extras), cwd=src, capture=True),
                            encoding="utf-8")

    bundle = work / f"{name}-offline"
    shutil.copytree(portable_python(key, work), bundle / "python", symlinks=True)
    if windows:
        site = bundle / "python" / "Lib" / "site-packages"
        shutil.rmtree(bundle / "python" / "Scripts", ignore_errors=True)
        # Installed from macOS or Linux, uv adds Unix links (python ->
        # python3.12) that Windows neither needs nor can unpack.
        for link in [p for p in (bundle / "python").rglob("*") if p.is_symlink()]:
            link.unlink()
    else:
        site = bundle / "python" / "lib" / f"python{PYTHON}" / "site-packages"
        # Only the interpreter: the other scripts name the build machine's paths.
        for entry in (bundle / "python" / "bin").iterdir():
            if entry.name not in ("python", "python3", f"python{PYTHON}"):
                entry.unlink() if not entry.is_dir() or entry.is_symlink() else shutil.rmtree(entry)

    overrides = []
    if OVERRIDES.get(args.platform):
        (dist / "overrides.txt").write_text("\n".join(OVERRIDES[args.platform]) + "\n")
        overrides = ["--overrides", dist / "overrides.txt"]
        print(f"overrides for {args.platform}: {', '.join(OVERRIDES[args.platform])}")
    run("uv", "pip", "install", "--quiet", "--no-build", "--target", site,
        "--python-platform", triple, "--python-version", PYTHON, *overrides, "-r", requirements,
        f"{module} @ {wheel.as_uri()}" if not extras else f"{module}[{','.join(extras)}] @ {wheel.as_uri()}")
    # Launchers made by the install and the record of where the wheel came
    # from carry this machine's paths; the bundle runs through python -I.
    shutil.rmtree(site / "bin", ignore_errors=True)
    for record in site.rglob("direct_url.json"):
        record.unlink()

    values = {
        "@NAME@": name, "@MODULE@": module, "@VERSION@": version, "@PLATFORM@": args.platform,
        "@ARCH@": arch, "@ARCHNOTE@": ARM_NOTE if arch == "ARM64" else "",
    }
    fill(KIT / "check.py.in", bundle / "check.py", values, crlf=False)
    shutil.copy2(src / "README.md", bundle / "README.md")
    if windows:
        fill(KIT / "win" / "run.cmd.in", bundle / f"run-{name}.cmd", values, crlf=True)
        fill(KIT / "win" / "check.cmd.in", bundle / "check.cmd", values, crlf=True)
        fill(KIT / "win" / "README.txt.in", bundle / "README.txt", values, crlf=True)
    else:
        fill(KIT / "mac" / "run.sh.in", bundle / f"run-{name}.sh", values, crlf=False)
        fill(KIT / "mac" / "check.command.in", bundle / "check.command", values, crlf=False)
        fill(KIT / "mac" / "README.txt.in", bundle / "README.txt", values, crlf=False)

    links = [p for p in bundle.rglob("*") if p.is_symlink()]
    if windows and links:
        sys.exit("links in a Windows bundle (its tar cannot make them):\n"
                 + "\n".join(map(str, links)))
    outside = [p for p in links if os.path.isabs(os.readlink(p))]
    if outside:
        sys.exit("links to absolute paths in the bundle:\n" + "\n".join(map(str, outside)))

    def entry(info):
        # Built on any system, the archive says the same: no owner, and the
        # mode a file needs on the platform it is for.
        info.uid = info.gid = 0
        info.uname = info.gname = ""
        if info.isfile():
            runnable = (info.mode & stat.S_IXUSR or info.name.endswith(
                (f"run-{name}.sh", "check.command", "/bin/python3", f"/bin/python{PYTHON}")))
            info.mode = 0o755 if runnable else 0o644
        elif info.isdir():
            info.mode = 0o755
        return info

    archive = args.out.resolve() / f"{name}-{version}-offline-{args.platform}.tar.gz"
    with tarfile.open(archive, "w:gz") as tar:
        tar.add(bundle, arcname=bundle.name, filter=entry)
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    size = archive.stat().st_size / 1e6
    print(f"{archive} {size:.1f} MB sha256 {digest}")
    print(f"{name} {version}, {args.platform}")


if __name__ == "__main__":
    main()
