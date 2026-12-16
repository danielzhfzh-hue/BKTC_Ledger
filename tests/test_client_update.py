"""Desktop upgrade protocol tests, isolated from production feeds and real profiles."""
import hashlib
import io
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import patch

import app
import local_web
import update_feed


class ClientUpdates(unittest.TestCase):
    def test_channels_are_architecture_specific(self):
        for arch, name in [('Windows-x86_64', 'Kanken-x64.zip'), ('macOS-arm64', 'Kanken-arm64.tar.gz')]:
            asset = dict(version='2.0.0', name=name, size=1, sha256='f' * 64)
            payload = dict(kind='kanken-client', assets={arch: asset})
            with patch.object(update_feed, 'asset_key', return_value=arch), \
                 patch.object(update_feed, 'open_url', side_effect=lambda *a, **k: io.BytesIO(b'{}')), \
                 patch.object(update_feed, 'verify_manifest', return_value=payload):
                self.assertTrue(update_feed.client_asset()['url'].endswith('/2.0.0/' + name))
                asset['name'] = '../bad.zip'
                with self.assertRaises(ValueError):
                    update_feed.client_asset()

    def test_only_sole_loaded_page_can_apply_verified_package(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / 'test.db'), config_path=str(root / 'settings.json'))
            with local_web.LedgerService(api, Path(app.APP_DIR) / 'ui', root/'cache',
                                         app.__version__, resident=root) as server:
                server.platform = 'windows'
                invite = server.pair_url(native=True).split('#')[1]
                page = server.pages[server.connect(invite)['token']]
                page.call('load_state', [], server)
                self.assertTrue(page.native)
                raw = b'test package'
                asset = dict(version='9.9.9', name='Kanken-x64.zip', size=len(raw),
                             sha256=hashlib.sha256(raw).hexdigest(), url='mock')
                with patch.object(update_feed, 'client_asset', return_value=asset), \
                     patch.object(update_feed, 'open_url', return_value=io.BytesIO(raw)), \
                     patch.object(page.api, 'install_update', return_value=True) as install:
                    page.call('client_download', ['9.9.9'], server)
                    for _ in range(200):
                        status = page.call('client_progress', [], server)
                        if not status['running']:
                            break
                        time.sleep(.01)
                    self.assertEqual(status['error'], '')
                    self.assertEqual(status['received'], len(raw))
                    other = server.connect(server.pair_url().split('#')[1])['token']
                    with self.assertRaises(RuntimeError):
                        page.call('client_install', ['9.9.9'], server)
                    install.assert_not_called()
                    server.pages.pop(other).close()
                    self.assertTrue(page.call('client_install', ['9.9.9'], server))
                    install.assert_called_once_with('mock', '', asset['name'], '9.9.9', prepared=True)
                    with self.assertRaises(RuntimeError):
                        server.connect(server.pair_url().split('#')[1])
                    page.api._ready_package[1].cleanup()
