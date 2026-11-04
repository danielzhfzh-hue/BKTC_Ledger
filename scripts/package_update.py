#!/usr/bin/env python3
"""Build a program-only update archive; never accepts a data directory."""
import argparse
import json
import platform
import sys
import tarfile
import zipfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import updater
import update_feed


def package(program, output, key=None):
    program, output = Path(program).resolve(), Path(output).resolve()
    updater.validate_program_only(program)
    key = key or update_feed.asset_key()
    name = 'BKTC_Ledger-' + key + ('.tar.gz' if key.startswith('macOS-') else '.zip')
    output.mkdir(parents=True, exist_ok=True)
    archive = output / name
    if key.startswith('macOS-'):
        if program.name != 'BKTC_Ledger.app':
            raise ValueError('macOS 输入必须为 BKTC_Ledger.app')
        with tarfile.open(archive, 'w:gz', dereference=False) as tar:
            tar.add(program, arcname=program.name)
    else:
        if not (program / 'BKTC_Ledger.exe').is_file():
            raise ValueError('Windows 程序目录缺少 BKTC_Ledger.exe')
        with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as z:
            for path in sorted(program.rglob('*')):
                if path.is_file():
                    z.write(path, 'BKTC_Ledger/' + str(path.relative_to(program)).replace('\\', '/'))
    print(json.dumps({'name': name, 'sha256': updater.sha256_file(archive), 'size': archive.stat().st_size, 'key': key}))
    return archive


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('program'); parser.add_argument('--output', required=True)
    parser.add_argument('--key')
    args = parser.parse_args()
    package(args.program, args.output, args.key)
