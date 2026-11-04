import base64
import json
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives import serialization
import update_feed
import updater


class FeedTests(unittest.TestCase):
    def test_signature_detects_modified_release(self):
        key = Ed25519PrivateKey.generate()
        public = base64.b64encode(key.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)).decode()
        payload = {'format': 1, 'product': 'BKTC_Ledger', 'assets': {}}
        envelope = {'payload': payload, 'signature': base64.b64encode(key.sign(update_feed.canonical(payload))).decode()}
        with mock.patch.object(update_feed, 'RELEASE_PUBLIC_KEY', public):
            self.assertEqual(update_feed.verify_manifest(envelope), payload)
            payload['assets']['Windows-x86_64'] = {'version': '99.0.0'}
            with self.assertRaises(Exception):
                update_feed.verify_manifest(envelope)

    def test_external_download_and_non_https_are_rejected(self):
        for url in ('http://107.172.82.216/ledger/test', 'https://example.com/ledger/test',
                    'https://107.172.82.216/other/test'):
            with self.assertRaises(ValueError):
                update_feed.open_url(url)

    def test_program_package_cannot_contain_business_data(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root/'app.exe').write_bytes(b'app')
            updater.validate_program_only(root)
            (root/'customer.db').write_bytes(b'private')
            with self.assertRaisesRegex(ValueError, '本地数据'):
                updater.validate_program_only(root)

    def test_architectures_are_distinct(self):
        self.assertEqual(update_feed.asset_key('Windows', 'AMD64'), 'Windows-x86_64')
        self.assertEqual(update_feed.asset_key('Darwin', 'arm64'), 'macOS-arm64')
        self.assertEqual(update_feed.asset_key('Darwin', 'x86_64'), 'macOS-x86_64')

    def test_final_snapshot_preserves_latest_local_wal_and_documents(self):
        import sqlite3
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp); old = root/'old'; stage = root/'stage'
            (old/'data').mkdir(parents=True); stage.mkdir()
            db = old/'data'/'ledger.db'; backup = root/'backup.db'
            conn = sqlite3.connect(db)
            conn.execute('PRAGMA journal_mode=WAL')
            conn.execute('CREATE TABLE records(value)')
            conn.execute("INSERT INTO records VALUES ('latest')"); conn.commit()
            (old/'data'/'other.txt').write_text('keep')
            (old/'quote.pdf').write_bytes(b'quote')
            updater.preserve_local_files(old, stage, {'database_path': str(db), 'database_backup': str(backup)})
            conn.close()
            from contextlib import closing
            with closing(sqlite3.connect(stage/'data'/'ledger.db')) as check:
                self.assertEqual(check.execute('SELECT value FROM records').fetchone()[0], 'latest')
            self.assertEqual((stage/'quote.pdf').read_bytes(), b'quote')
            self.assertEqual((stage/'data'/'other.txt').read_text(), 'keep')
