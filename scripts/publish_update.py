#!/usr/bin/env python3
"""Sign a local program archive and publish to VPS. Private signing key stays local."""
import argparse
import base64
import json
import subprocess
import sys
import tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from cryptography.hazmat.primitives import serialization
import update_feed
import updater


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path); parser.add_argument('--version', required=True)
    parser.add_argument('--key', required=True, choices=['macOS-arm64', 'macOS-x86_64', 'Windows-x86_64', 'Windows-arm64'])
    parser.add_argument('--notes', default='')
    parser.add_argument('--signing-key', type=Path, default=Path.home()/'.config/BKTC_Ledger/publishing/release-signing.pem')
    parser.add_argument('--ssh-key', default=str(Path.home()/'.ssh/ledger_updates_vps'))
    args = parser.parse_args()
    update_feed.version_tuple(args.version)
    expected = 'BKTC_Ledger-' + args.key + ('.tar.gz' if args.key.startswith('macOS-') else '.zip')
    if args.archive.name != expected:
        parser.error('更新包名称和系统架构不匹配')
    with tempfile.TemporaryDirectory() as tmp:
        updater.extract_archive(args.archive, Path(tmp)/'check')
        updater.validate_program_only(Path(tmp)/'check')
        try:
            with update_feed.open_url(update_feed.UPDATE_BASE_URL + '/stable/latest.json') as response:
                payload = update_feed.verify_manifest(json.loads(response.read(256*1024)))
        except __import__('urllib.error', fromlist=['HTTPError']).HTTPError as exc:
            if exc.code != 404:
                raise
            payload = {'format': 1, 'product': 'BKTC_Ledger', 'assets': {}}
        previous = payload['assets'].get(args.key)
        digest = updater.sha256_file(args.archive)
        if previous:
            if update_feed.version_tuple(args.version) < update_feed.version_tuple(previous['version']):
                raise ValueError('不允许发布旧版本')
            if args.version == previous['version'] and previous['sha256'] != digest:
                raise ValueError('已发布版本不可覆盖，请提升版本号')
        payload['assets'][args.key] = {'version': args.version, 'name': expected, 'sha256': digest,
                                     'size': args.archive.stat().st_size, 'notes': args.notes}
        key = serialization.load_pem_private_key(args.signing_key.read_bytes(), None)
        envelope = {'payload': payload, 'signature': base64.b64encode(key.sign(update_feed.canonical(payload))).decode()}
        update_feed.verify_manifest(envelope)
        manifest = Path(tmp)/'latest.json'; manifest.write_text(json.dumps(envelope, ensure_ascii=False, indent=2))
        host = 'root@107.172.82.216'
        remote = '/srv/ledger-updates/ledger'
        ssh = ['ssh', '-i', args.ssh_key, '-o', 'BatchMode=yes', host]
        dest = remote + '/versions/' + args.version
        subprocess.run(ssh + ['mkdir -p ' + dest], check=True)
        scp = ['scp', '-i', args.ssh_key, '-o', 'BatchMode=yes']
        subprocess.run(scp + [str(args.archive), host + ':' + dest + '/' + expected + '.upload'], check=True)
        subprocess.run(scp + [str(manifest), host + ':' + remote + '/stable/latest.json.upload'], check=True)
        # Publish the signed pointer last; existing clients never observe a partial upload.
        subprocess.run(ssh + ['flock /srv/ledger-updates/publish.lock sh -c '\
            + __import__('shlex').quote('mv '+dest+'/'+expected+'.upload '+dest+'/'+expected+' && chmod 644 '+dest+'/'+expected+' && mv '+remote+'/stable/latest.json.upload '+remote+'/stable/latest.json')], check=True)
        print('Published', args.key, args.version, digest)


if __name__ == '__main__':
    main()
