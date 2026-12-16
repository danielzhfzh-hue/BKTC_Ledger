"""Development launcher. Seed a separate ledger once, never sync back to production."""
import os
import sqlite3
import tempfile
from contextlib import closing
from pathlib import Path

import app


def seed(source, destination):
    if destination.exists() or not source.is_file():
        return
    destination.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=destination.parent) as scratch:
        copy = Path(scratch) / "seed.db"
        with closing(sqlite3.connect(source.resolve().as_uri() + "?mode=ro", uri=True)) as src, \
                closing(sqlite3.connect(copy)) as dest:
            src.backup(dest)
            if dest.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                raise RuntimeError("数据库副本校验失败")
        try:
            os.link(copy, destination)
        except FileExistsError:
            pass


if __name__ == "__main__":
    config = Path(app._default_config_path())
    root = config.parent / "web-only-preview"
    source = Path(app._load_config(str(config)).get("database_path") or app.DEFAULT_DATABASE)
    seed(source, root / "preview.db")
    app.main(preview_root=root)
