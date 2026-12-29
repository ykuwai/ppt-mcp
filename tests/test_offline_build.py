"""The offline bundles' build script."""

import importlib.util
from pathlib import Path

import pytest

pytest.importorskip("tomllib")  # the script needs Python 3.11

BUILD = Path(__file__).parent.parent / "offline" / "build.py"


def test_the_target_python_stays_out_of_the_builders_own_setup(monkeypatch, tmp_path):
    spec = importlib.util.spec_from_file_location("offline_build", BUILD)
    build = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(build)
    commands = []

    def install(*args, **kwargs):
        commands.append(args)
        (tmp_path / "pythons" / "cpython-3.12.1-macos-aarch64-none").mkdir(parents=True)

    monkeypatch.setattr(build, "run", install)
    found = build.portable_python("macos-aarch64", tmp_path)

    assert found.name == "cpython-3.12.1-macos-aarch64-none"
    assert len(commands) == 1
    assert {"--no-bin", "--no-registry"} <= set(commands[0])
