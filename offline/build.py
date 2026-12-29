"""Build an offline bundle of the server for one platform.

    uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64> [--src DIR] [--out DIR]

(any Python 3.11 or later runs it; it reads pyproject.toml with tomllib).
Every package the lock file pins needs a wheel for the platform: nothing is
built from source (OVERRIDES below names the exceptions).

A bundle is a folder, packed as <name>-<version>-offline-<platform>.tar.gz,
that holds a portable CPython 3.12 for that platform (the
python-build-standalone build uv installs), the server and every package it
needs installed into that Python, the icons ppt_add_svg_icon inserts,
launchers, check.py, README.txt and the version's own README.md. Nothing in it
is downloaded when it runs.

Any machine with uv builds any of the three: uv fetches the other platforms'
Python and their packages' wheels. --src is the checkout to bundle (default:
this repository), so the templates here can build an earlier tag too.
"""
import argparse
import base64
import hashlib
import http.client
import io
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import tarfile
import time
import tomllib
import urllib.request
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
            "Apple silicon), where PowerPoint runs natively too.")
# README.txt's settings: those the version's own code reads.
SETTINGS = {
    "PPT_TOOL_MODE": ("=full", "list every tool by its own name"),
    "PPT_FOLLOW_EDITS": ("=off", "leave PowerPoint's window where it is after an edit"),
    "PPT_LAYOUT_CHECKS": ("=off", "do not check the layout after each change"),
    "PPT_SKILLS": ("=off", "leave out the design guides"),
    "PPT_AUTO_DISMISS_DIALOG": ("=true", "close a dialog left open in PowerPoint"),
    "PPT_MAC_VBA": ("=off", "never load the VBA add-in"),
}
MAC_ONLY = {"PPT_MAC_VBA"}


def run(*args, cwd=None, capture=False):
    print("+", " ".join(str(a) for a in args), flush=True)
    done = subprocess.run([str(a) for a in args], cwd=cwd, check=True, text=True,
                          stdout=subprocess.PIPE if capture else None)
    return done.stdout if capture else None


def portable_python(key, work):
    """The python-build-standalone CPython for `key`, as uv installs it."""
    store = work / "pythons"
    # Without these, uv links this Python, often another platform's, as
    # python3.12 in the builder's own ~/.local/bin, and on Windows puts it in
    # the registry.
    run("uv", "python", "install", "--no-bin", "--no-registry",
        f"cpython-{PYTHON}-{key}-none", "--install-dir", store)
    found = sorted(p for p in store.glob(f"cpython-{PYTHON}.*-{key}-none") if p.is_dir())
    if not found:
        sys.exit(f"uv installed no CPython {PYTHON} for {key} in {store}")
    return found[-1]


def fetch(url):
    """What `url` answers, asked up to four times: a release waits on this."""
    for wait in (5, 20, 60, None):
        print("+ fetch", url, flush=True)
        try:
            with urllib.request.urlopen(url, timeout=60) as response:
                return response.read()
        except (OSError, http.client.HTTPException) as e:
            if wait is None:
                sys.exit(f"could not fetch {url}: {e}")
            print(f"{e}: trying again in {wait} s", flush=True)
            time.sleep(wait)


def icons(version, target):
    """The icon package the server downloads from, and Google's list of names
    and keywords, cut down to what ppt_search_icons reads and the package has."""
    dist = json.loads(fetch(f"https://registry.npmjs.org/@material-symbols/svg-400/{version}"))["dist"]
    package = fetch(dist["tarball"])
    kind, _, want = dist["integrity"].partition("-")
    if base64.b64encode(hashlib.new(kind, package).digest()).decode() != want:
        sys.exit(f"{dist['tarball']} does not match the checksum npm gives for it")
    with tarfile.open(fileobj=io.BytesIO(package)) as tar:
        tar.extractall(target, filter="data")
    (target / "package").rename(target / "svg-400")
    raw = fetch("https://fonts.google.com/metadata/icons").decode("utf-8")
    listed = json.loads(raw.removeprefix(")]}'"))["icons"]
    kept = [{key: icon.get(key) for key in ("name", "popularity", "categories", "tags")}
            for icon in listed if (target / "svg-400" / "outlined" / f"{icon['name']}.svg").is_file()]
    if len(kept) < 1000:
        sys.exit(f"only {len(kept)} of Google's {len(listed)} icons are in the icon package")
    (target / "icons.json").write_text(json.dumps({"icons": kept}, ensure_ascii=False), encoding="utf-8")
    print(f"{len(kept)} icons")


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
                                "--no-emit-project", "--quiet", cwd=src, capture=True),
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
        (dist / "overrides.txt").write_text("\n".join(OVERRIDES[args.platform]) + "\n", encoding="utf-8")
        overrides = ["--overrides", dist / "overrides.txt"]
        print(f"overrides for {args.platform}: {', '.join(OVERRIDES[args.platform])}")
    run("uv", "pip", "install", "--quiet", "--no-build", "--target", site,
        "--python-platform", triple, "--python-version", PYTHON, *overrides, "-r", requirements,
        f"{name} @ {wheel.as_uri()}")
    # Launchers made by the install and the record of where the wheel came
    # from carry this machine's paths; the bundle runs through python -I.
    shutil.rmtree(site / "bin", ignore_errors=True)
    for record in site.rglob("direct_url.json"):
        record.unlink()

    code = "\n".join(p.read_text(encoding="utf-8") for p in sorted((src / "src").rglob("*.py")))
    # Versions before 2.4.0 cannot take their icons from a folder.
    local_icons = "PPT_ICON_BASE_URL" in code
    if local_icons:
        icons(re.search(r"@material-symbols/svg-400@([\d.]+)", code).group(1), bundle / "icons")
    settings = "\n".join(
        f"  {key + value:<30}{text}" for key, (value, text) in SETTINGS.items()
        if key in code and not (windows and key in MAC_ONLY))
    if 'getenv("PPT_TOOL_MODE", "catalog")' in code:
        tool_mode = ("Three tools are listed (ppt_describe, ppt_run, ppt_run_steps) and the rest are\n"
                     "reached through them. PPT_TOOL_MODE=full lists every tool by its own name.")
    elif "PPT_TOOL_MODE" in code:
        tool_mode = ("Every tool is listed by its own name. PPT_TOOL_MODE=catalog lists three instead\n"
                     "(ppt_describe, ppt_run, ppt_run_steps) that reach the rest, which saves a large\n"
                     "part of the model's context.")
        settings = settings.replace(f"{'PPT_TOOL_MODE=full':<30}list every tool by its own name",
                                    f"{'PPT_TOOL_MODE=catalog':<30}list three tools that reach the others")
    else:
        tool_mode = "Every tool is listed by its own name."

    values = {
        "@NAME@": name, "@TOOLMODE@": tool_mode, "@SETTINGS@": settings,
        "@ICONS@": ("The Material Symbols icons are in the icons folder, and the server takes them\n"
                    "from there. A picture given as a web address still needs the network." if local_icons else
                    "This version cannot take its icons from a folder, so ppt_search_icons and\n"
                    "ppt_add_svg_icon need the network, as does a picture given as a web address.\n"
                    "Versions from 2.4.0 on have the icons in the bundle."),
        "@ICONLICENCE@": "\nThe icons: Apache 2.0, icons/svg-400/LICENSE." if local_icons else "",
        "@VERSION@": version, "@PLATFORM@": args.platform,
        "@ARCH@": arch, "@ARCHNOTE@": ARM_NOTE if arch == "ARM64" else "",
    }
    shutil.copy2(KIT / "start.py", bundle / "start.py")
    shutil.copy2(KIT / "check.py", bundle / "check.py")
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
