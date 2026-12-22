"""Run the release checks on a committed tree, the slow ones at the same time.

    python3 tools/release_checks.py [--ref REF] [--work DIR] [--linux 3.11 3.14]
        [--linux-image TEMPLATE] [--consumer PATH[@REF] ...] [--scan COMMAND ...]
        [--wheels DIR] [--workers N] [--timeout SECONDS] [--linux-timeout SECONDS]

The tree of ``--ref`` (``HEAD`` by default) is exported with ``git archive`` into ``--work`` (a
new directory; by default a temporary one, kept for its logs). The wheel and the sdist are built
there first, in an environment holding nothing but ``uv`` on its ``PATH``, as CI's build job
builds them, and checked by ``twine check --strict``. Then every other check starts at once (the
Linux ones in turn), each in its own copy, writing its own log under ``<work>/logs``:

- ``suite``: the full suite with ``--tier slow``, in the locked environment;
- ``lint``: ruff (check and format) and mypy;
- ``docs``: Sphinx with ``-n -W``;
- ``sdist``: the sdist installed alone with the test tools, its own tests run from the unpacked
  sdist, outside ``uv run``, as CI's build job runs them;
- ``wheel``: the wheel installed alone, imported, and used for one edit and its save. With
  ``--wheels DIR``, both installs also take wheels from ``DIR`` (``--find-links``): stand-ins
  for siblings not yet on PyPI, built from their ``main``s;
- ``fixtures``: ``tests/test_fixtures.py``, the scan of every committed workbook and archive;
- ``linux-<version>``: the slow tier in a ``linux/arm64`` container for each ``--linux``
  version (Docker; the tree is streamed in, so nothing needs mounting), the interpreter and the
  three siblings' versions printed from inside its environment. The versions run one after
  another, beside the other checks: two containers at once can run a small Linux machine out of
  memory;
- ``consumer-<name>[-<ref>]``: each ``--consumer``, a package that depends on xlcraft, cloned at
  its ``REF`` (its ``main`` by default) with xlcraft taken from the candidate wheel, then locked,
  synced from that lock, and its suite run (one without a ``tests`` folder imported instead);
- ``scan-<n>``: each ``--scan``, the command given, run from this repository's own checkout.

The suites run with ``pytest-xdist``, ``--workers`` each (4 by default: several suites share the
machine at once). With any ``--linux`` version, the run first takes ``~/.linux-check.lock``, a
directory made with ``mkdir`` holding an ``owner`` file that names the run, waiting while it
exists, so that one run's Linux containers at a time use the machine's Docker; it removes the
directory when its checks end, on an error or a termination signal too. A run killed outright
leaves the directory behind: once no run is going, read its ``owner`` file and remove it.

Prints a line per check (pass or fail, seconds, the last summary line of its log), then the
wall-clock time against the sum of the checks' own times, writes the same lines to
``<work>/summary.txt``, and exits 1 if any check failed. Each check is stopped after
``--timeout`` seconds, a Linux one after ``--linux-timeout``.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import contextlib
import datetime
import os
import re
import shlex
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
LINUX_IMAGE = "ghcr.io/astral-sh/uv:python{version}-bookworm-slim"
LINUX_LOCK = Path.home() / ".linux-check.lock"
SUMMARY = re.compile(r"\b(passed|failed|error|errors|skipped)\b|PASSED|FAILED|Traceback")
# the interpreter and the three siblings' versions, printed from inside an environment
SIBLINGS = (
    "import sys, xlio, xlrecalc, xlformat; print(sys.version.split()[0], 'xlio', xlio.__version__, "
    "'xlrecalc', xlrecalc.__version__, 'xlformat', xlformat.__version__)"
)
# CI's build job: the wheel alone, one edit and its save
WHEEL_USE = (
    "import os, tempfile, xlcraft; p = os.path.join(tempfile.mkdtemp(), 's.xlsx'); "
    "b = xlcraft.new(); b['Sheet1'].set_formula('A1', '=SUM(2,3)'); b.save(p); "
    "w = xlcraft.open(p); assert w['Sheet1'].values('A1') == [[5]]; "
    "print('imports', xlcraft.__version__)"
)


@dataclass
class Check:
    """A check: a bash script, its directory and its environment (``None``: this one's)."""

    name: str
    script: str  # run by bash with pipefail, in cwd
    cwd: Path
    env: dict[str, str] | None = None


@dataclass
class Result:
    """A check's outcome."""

    name: str
    ok: bool
    seconds: float
    summary: str


def bare_env() -> dict[str, str]:
    """An environment with only ``uv`` and the system's own tools on ``PATH``."""
    uv = shutil.which("uv")
    if uv is None:
        sys.exit("uv is not on PATH")
    return {"HOME": os.environ["HOME"], "PATH": f"{Path(uv).parent}:/usr/bin:/bin"}


def run(check: Check, logs: Path, timeout: float) -> Result:
    """Run a check, its output to its log, within ``timeout`` seconds."""
    log = logs / f"{check.name}.log"
    start = time.monotonic()
    with log.open("w", encoding="utf-8") as out:
        try:
            done = subprocess.run(
                ["bash", "-c", "set -o pipefail\n" + check.script],
                cwd=check.cwd,
                env=check.env,
                stdout=out,
                stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL,
                timeout=timeout,
                check=False,
            )
            ok = done.returncode == 0
        except subprocess.TimeoutExpired:
            out.write(f"\ntimed out after {timeout:.0f} s\n")
            ok = False
    seconds = time.monotonic() - start
    lines = log.read_text(encoding="utf-8", errors="replace").splitlines()
    matched = [line for line in lines if SUMMARY.search(line)]
    summary = (matched or lines or [""])[-1].strip()
    return Result(check.name, ok, seconds, summary[:150])


def export(ref: str, into: Path) -> None:
    """The tree of ``ref``, written into the new directory ``into``."""
    into.mkdir(parents=True)
    archive = subprocess.run(["git", "archive", ref], cwd=HERE, capture_output=True, check=True)
    subprocess.run(["tar", "-x", "-C", str(into)], input=archive.stdout, check=True)


def checks(args: argparse.Namespace, work: Path, src: Path, dist: Path) -> list[Check]:
    """Every check after the build, each with its own copy of the tree."""
    wheel = next(dist.glob("*.whl"))
    sdist = next(dist.glob("*.tar.gz"))
    parallel = f"-n {args.workers} --dist loadscope"
    links = f"--find-links {shlex.quote(str(args.wheels))} " if args.wheels else ""
    out: list[Check] = []

    def copy(name: str) -> Path:
        path = work / name
        shutil.copytree(src, path)
        return path

    out.append(Check(
        "suite",
        "uv sync -q --locked --group dev && "
        f"uv run --no-sync pytest -q -p no:cacheprovider {parallel} --tier slow",
        copy("suite"),
    ))  # fmt: skip
    out.append(Check("lint", "uv sync -q --locked --group dev && uv run --no-sync ruff check . && "
                     "uv run --no-sync ruff format --check . && uv run --no-sync mypy",
                     copy("lint")))  # fmt: skip
    out.append(Check("docs", "uv sync -q --locked --group docs && uv run --no-sync "
                     "sphinx-build -q -n -W --keep-going docs docs/_build/html && echo docs built",
                     copy("docs")))  # fmt: skip
    out.append(Check(
        "fixtures",
        "git init -q . && git add -A && uv sync -q --locked --group dev && "
        "uv run --no-sync pytest -q -p no:cacheprovider tests/test_fixtures.py",
        copy("fixtures"),
    ))  # fmt: skip
    sd = work / "sdist"
    out.append(Check(
        "sdist",
        f"uv venv -q {sd}/env && uv pip install -q {links}-p {sd}/env {sdist} "
        "pytest pytest-xdist openpyxl pandas polars && "
        f"mkdir {sd}/src && tar xzf {sdist} -C {sd}/src && cd {sd}/src/*/ && "
        f"{sd}/env/bin/python -c {shlex.quote(SIBLINGS)} && "
        f"{sd}/env/bin/python -m pytest -q -p no:cacheprovider {parallel}",
        work,
    ))  # fmt: skip
    wh = work / "wheel"
    out.append(Check(
        "wheel",
        f"uv venv -q {wh} && uv pip install -q {links}-p {wh} {wheel} && "
        f"{wh}/bin/python -I -c {shlex.quote(WHEEL_USE)}",
        work,
        bare_env(),
    ))  # fmt: skip
    for version in args.linux:
        image = args.linux_image.format(version=version)
        inner = (
            "set -o pipefail; apt-get -qq update >/dev/null && apt-get -qq install -y procps "
            ">/dev/null && mkdir /w && tar -x -C /w && cd /w && "
            f"uv sync -q --locked --group dev --python {version} && "
            f"uv run --no-sync python -c {shlex.quote(SIBLINGS)} && "
            f"uv run --no-sync pytest -q -p no:cacheprovider {parallel} --tier slow "
            "-o faulthandler_timeout=300"
        )
        out.append(Check(
            f"linux-{version}",
            f"git -C {HERE} archive {args.ref} | docker run -i --rm --platform linux/arm64 "
            f"{image} bash -c {shlex.quote(inner)}",
            work,
        ))  # fmt: skip
    for given in args.consumer:
        repo, ref = _at(given)
        name = repo.name + (f"-{re.sub(r'[^A-Za-z0-9]+', '-', ref)}" if ref else "")
        clone = work / f"consumer-{name}"
        out.append(Check(
            f"consumer-{name}",
            f"{_checkout(repo, ref, clone)}"
            f"python3 {Path(__file__).resolve()} --retarget {clone} {repo} {wheel} && "
            "uv lock -q && uv sync -q --locked && "
            "uv run --no-sync python -c "
            "'import xlcraft; print(\"xlcraft\", xlcraft.__version__)' && "
            "if [ -d tests ]; then uv run --no-sync pytest -q -p no:cacheprovider; else "
            f"uv run --no-sync python -c {shlex.quote(_imports(repo.name))}; fi",
            work,
        ))  # fmt: skip
    for n, command in enumerate(args.scan, 1):
        out.append(Check(f"scan-{n}", command, HERE))
    return out


def _imports(project: str) -> str:
    """A consumer without tests of its own: its package imported beside xlcraft."""
    name = project.replace("-", "_")
    return (
        f"import {name}, xlcraft; print('{name} imports, without tests of its own; xlcraft', "
        "xlcraft.__version__)"
    )


def _at(spec: str) -> tuple[Path, str]:
    """A repository and its ref, of ``PATH[@REF]``."""
    path, _, ref = spec.partition("@")
    return Path(path).resolve(), ref


def _checkout(repo: Path, ref: str, into: Path) -> str:
    """The commands that clone ``repo`` at ``ref`` and go there, its commit printed."""
    return (
        f"git clone -q {repo} {into} && cd {into} && "
        f"(git checkout -q --detach origin/{ref or 'main'} 2>/dev/null || "
        f"git checkout -q --detach {ref or 'main'}) && "
        f"git log -1 --format='{repo.name} %h %s' && "
    )


_SOURCE = re.compile(r'(?m)^(\w[\w.-]*)\s*=\s*\{\s*path\s*=\s*"([^"]+)"')


def retarget(clone: Path, repo: Path, wheel: Path) -> None:
    """Make a consumer's copy take xlcraft from the candidate wheel.

    In ``clone/pyproject.toml``: xlcraft's source becomes the wheel, and every other relative
    path source is resolved from ``repo``, the consumer's own checkout. Prints the lines it
    changed.
    """
    pyproject = clone / "pyproject.toml"
    text = pyproject.read_text(encoding="utf-8")
    if not re.search(r'"xlcraft\b', text):
        sys.exit(f"{pyproject}: no xlcraft requirement")

    def source(m: re.Match[str]) -> str:
        if m[1] == "xlcraft":
            return f'xlcraft = {{ path = "{wheel}"'
        target = Path(m[2])
        return m[0] if target.is_absolute() else m[0].replace(m[2], str((repo / target).resolve()))

    text = _SOURCE.sub(source, text)
    if not re.search(r"(?m)^xlcraft\s*=\s*\{\s*path", text):
        line = f'xlcraft = {{ path = "{wheel}" }}'
        if re.search(r"(?m)^\[tool\.uv\.sources\]", text):
            text = re.sub(
                r"(?m)^\[tool\.uv\.sources\]\n", f"[tool.uv.sources]\n{line}\n", text, count=1
            )
        else:
            text += f"\n[tool.uv.sources]\n{line}\n"
    pyproject.write_text(text, encoding="utf-8")
    for row in text.splitlines():
        if "xlcraft" in row or "path =" in row:
            print("pyproject:", row.strip())


@contextlib.contextmanager
def linux_lock(lock: Path, owner: str, wait: float = 30) -> Iterator[None]:
    """Hold ``lock`` (made with ``mkdir``, ``owner`` in its ``owner`` file) while the block runs."""
    told = False
    while True:
        try:
            lock.mkdir()
            break
        except FileExistsError:
            if not told:
                held = lock / "owner"
                by = held.read_text().strip() if held.exists() else "unknown"
                print(f"waiting for {lock}, held by: {by}", flush=True)
                told = True
            time.sleep(wait)
    try:
        (lock / "owner").write_text(owner + "\n")
        yield
    finally:
        shutil.rmtree(lock, ignore_errors=True)


def _terminated(signum: int, frame: object) -> None:
    raise SystemExit(128 + signum)  # so that the lock is removed on the way out


def _line(r: Result) -> str:
    return f"{'pass' if r.ok else 'FAIL'}  {r.seconds:6.0f} s  {r.name}  {r.summary}"


def main(argv: list[str] | None = None) -> int:
    """Build, then run the other checks at once; 1 if any failed."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--ref", default="HEAD", help="the commit to check (default HEAD)")
    parser.add_argument("--work", type=Path, help="a new directory for the copies and logs")
    parser.add_argument("--linux", nargs="*", default=["3.11", "3.14"], metavar="VERSION",
                        help="Python versions to run on Linux (none to skip)")  # fmt: skip
    parser.add_argument("--linux-image", default=LINUX_IMAGE,
                        help="the image, with {version} (default %(default)s)")  # fmt: skip
    parser.add_argument("--consumer", action="append", default=[], metavar="PATH[@REF]",
                        help="a dependent package's repository to test the wheel with")  # fmt: skip
    parser.add_argument("--scan", action="append", default=[], metavar="COMMAND",
                        help="a command to run from this checkout, as a check")  # fmt: skip
    parser.add_argument("--workers", type=int, default=4, help="pytest-xdist workers per suite")
    parser.add_argument("--timeout", type=float, default=2400, help="seconds per check")
    parser.add_argument("--wheels", type=Path, metavar="DIR",
                        help="stand-in wheels of unreleased siblings, for the wheel and sdist "
                        "installs")  # fmt: skip
    parser.add_argument("--linux-timeout", type=float, default=1200,
                        help="seconds per Linux check (default 1200)")  # fmt: skip
    parser.add_argument("--retarget", nargs=3, type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    if args.retarget:
        retarget(*args.retarget)
        return 0

    start = time.monotonic()
    work = args.work or Path(tempfile.mkdtemp(prefix="xlcraft-release-"))
    work.mkdir(parents=True, exist_ok=True)
    logs = work / "logs"
    logs.mkdir()
    src = work / "src"
    export(args.ref, src)
    commit = subprocess.run(["git", "rev-parse", "--short", args.ref], cwd=HERE,
                            capture_output=True, text=True, check=True).stdout.strip()  # fmt: skip
    print(f"checking {commit} in {work}", flush=True)

    dist = work / "dist"
    build = Check(
        "build",
        f"uv build -q -o {dist} && uvx -q twine check --strict {dist}/* && ls {dist}",
        src,
        bare_env(),
    )
    results = [run(build, logs, args.timeout)]
    print(_line(results[0]), flush=True)
    if results[0].ok:
        todo = checks(args, work, src, dist)
        signal.signal(signal.SIGTERM, _terminated)
        owner = (f"xlcraft tools/release_checks.py {commit}, pid {os.getpid()}, "
                 f"{datetime.datetime.now().isoformat(timespec='seconds')}")  # fmt: skip
        locked = (linux_lock(LINUX_LOCK, owner) if any(c.name.startswith("linux-") for c in todo)
                  else contextlib.nullcontext())  # fmt: skip
        linux = [c for c in todo if c.name.startswith("linux-")]
        others = [c for c in todo if c not in linux]

        def in_turn() -> list[Result]:  # one container at a time
            done = []
            for c in linux:
                done.append(run(c, logs, args.linux_timeout))
                print(_line(done[-1]), flush=True)
            return done

        with locked, concurrent.futures.ThreadPoolExecutor(max_workers=len(others) + 1) as pool:
            futures = [pool.submit(run, c, logs, args.timeout) for c in others]
            turn = pool.submit(in_turn)
            for future in concurrent.futures.as_completed(futures):
                r = future.result()
                results.append(r)
                print(_line(r), flush=True)
            results += turn.result()
    wall = time.monotonic() - start
    total = sum(r.seconds for r in results)
    last = f"wall clock {wall:.0f} s; the checks' own times sum to {total:.0f} s; logs in {logs}"
    print(last)
    (work / "summary.txt").write_text(
        f"checking {commit}\n" + "".join(_line(r) + "\n" for r in results) + last + "\n",
        encoding="utf-8",
    )
    return 0 if all(r.ok for r in results) else 1


if __name__ == "__main__":
    sys.exit(main())
