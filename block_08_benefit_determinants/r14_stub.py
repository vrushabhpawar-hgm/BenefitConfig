"""Local stub for the Inventer/r14 pipeline runtime.

Provides just enough of ``r14.os.pipeline.block`` for main.py to run outside the
platform: the block logger prints to stdout, inputs/outputs are file-backed
queues under a configured directory, and ``block.option`` reads env vars.

The real ``r14`` package is pre-installed on the platform; this stub is picked
up only when ``import r14`` in main.py fails.
"""

import os as _os
import sys
import types
import uuid
from pathlib import Path


class _Logger:
    def log(self, message: str = "", **_):
        print(message)

    def warn(self, message: str = "", **_):
        print(f"WARN: {message}", file=sys.stderr)

    def error(self, message: str = "", **_):
        print(f"ERROR: {message}", file=sys.stderr)


class _QueueItem:
    """Dequeued claim: ``name`` is the full file path, ``basename`` the file name."""

    def __init__(self, path: str):
        self.name = str(path)
        self.basename = _os.path.basename(path)


class _InputQueue:
    def __init__(self, directory: Path):
        self.directory = directory

    def dequeue(self):
        """Pop the oldest file in the input queue by moving it to a sibling
        ``_consumed`` directory so repeated runs don't re-process it."""
        if not self.directory.exists():
            return None
        files = sorted(p for p in self.directory.iterdir() if p.is_file())
        if not files:
            return None
        picked = files[0]
        consumed_dir = self.directory.parent / f"{self.directory.name}_consumed"
        consumed_dir.mkdir(parents=True, exist_ok=True)
        dest = consumed_dir / picked.name
        try:
            if dest.exists():
                dest.unlink()
            picked.rename(dest)
        except OSError:
            dest = picked
        return _QueueItem(dest)


class _OutputQueue:
    def __init__(self, directory: Path):
        self.directory = directory
        self.directory.mkdir(parents=True, exist_ok=True)

    def enqueue(self, path: str) -> None:
        src = Path(path)
        if not src.exists():
            print(f"r14_stub: enqueue skipped, {path} does not exist")
            return
        dest = self.directory / f"{uuid.uuid4().hex}-{src.name}"
        try:
            dest.write_bytes(src.read_bytes())
        except OSError as exc:
            print(f"r14_stub: enqueue failed for {path}: {exc}", file=sys.stderr)
            return
        print(f"r14_stub: ENQUEUED -> {dest}")


class _Block:
    def __init__(self):
        self.logger = _Logger()
        self._queue_root = Path(_os.environ.get("R14_STUB_QUEUE_DIR", "stub_queues"))
        self._inputs = {}
        self._outputs = {}

    def input(self, name: str) -> _InputQueue:
        if name not in self._inputs:
            self._inputs[name] = _InputQueue(self._queue_root / name)
        return self._inputs[name]

    def output(self, name: str) -> _OutputQueue:
        if name not in self._outputs:
            self._outputs[name] = _OutputQueue(self._queue_root / name)
        return self._outputs[name]

    def option(self, key: str) -> str:
        value = _os.environ.get(key)
        if value is None:
            raise KeyError(key)
        return value


def use_queues(queue_dir: str) -> None:
    """Point the stub at a directory for file-backed queues.

    An ``R14_STUB_QUEUE_DIR`` env var takes precedence so local runs can
    override the main.py default (``../../data/intermediate/u0371_queues``).
    """
    override = _os.environ.get("R14_STUB_QUEUE_DIR")
    effective = Path(override) if override else Path(queue_dir)
    _os.environ["R14_STUB_QUEUE_DIR"] = str(effective)
    pipeline.block._queue_root = effective
    pipeline.block._inputs.clear()
    pipeline.block._outputs.clear()


pipeline = types.SimpleNamespace(block=_Block())
os = types.SimpleNamespace(pipeline=pipeline)  # noqa: A001 - mirrors r14.os
