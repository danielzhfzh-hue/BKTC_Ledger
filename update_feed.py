"""Signed, read-only VPS update feed. No business data is sent to the server."""
import base64
import json
import platform
import re
import ssl
import urllib.request
from urllib.parse import urlparse
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
from update_keys import UPDATE_BASE_URL, RELEASE_PUBLIC_KEY, TLS_CERTIFICATE


def canonical(payload):
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(',', ':')).encode('utf-8')


def version_tuple(value):
    if not re.fullmatch(r'\d+\.\d+\.\d+', str(value)):
        raise ValueError('更新版本号无效')
    return tuple(map(int, value.split('.')))


def asset_key(system=None, machine=None):
    system = system or platform.system()
    machine = (machine or platform.machine()).lower()
    arch = {'amd64': 'x86_64', 'x64': 'x86_64', 'aarch64': 'arm64'}.get(machine, machine)
    if system not in ('Darwin', 'Windows') or arch not in ('arm64', 'x86_64'):
        raise ValueError('当前系统或处理器暂不支持在线更新')
    return ('macOS' if system == 'Darwin' else system) + '-' + arch


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        raise ValueError('更新服务器不允许重定向')


def open_url(url, timeout=30):
    base, target = urlparse(UPDATE_BASE_URL), urlparse(url)
    if (target.scheme != 'https' or target.netloc != base.netloc
            or not target.path.startswith(base.path + '/') or target.query or target.fragment):
        raise ValueError('更新文件必须来自指定 VPS HTTPS 目录')
    context = ssl.create_default_context(cadata=TLS_CERTIFICATE)
    opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=context), NoRedirect())
    return opener.open(urllib.request.Request(url, headers={'User-Agent': 'BKTC_Ledger-Updater'}), timeout=timeout)


def verify_manifest(envelope):
    payload = envelope['payload']
    Ed25519PublicKey.from_public_bytes(base64.b64decode(RELEASE_PUBLIC_KEY, validate=True)).verify(
        base64.b64decode(envelope['signature'], validate=True), canonical(payload))
    if payload.get('product') != 'BKTC_Ledger' or payload.get('format') != 1:
        raise ValueError('更新清单产品或格式无效')
    return payload


def latest_asset(key=None):
    with open_url(UPDATE_BASE_URL + '/stable/latest.json') as response:
        raw = response.read(256 * 1024 + 1)
    if len(raw) > 256 * 1024:
        raise ValueError('更新清单过大')
    payload = verify_manifest(json.loads(raw))
    asset = payload.get('assets', {}).get(key or asset_key())
    if not asset:
        return None
    version_tuple(asset['version'])
    name = asset['name']
    if not re.fullmatch(r'BKTC_Ledger-(Windows|macOS)-(x86_64|arm64)\.(zip|tar\.gz)', name):
        raise ValueError('更新文件名无效')
    if not re.fullmatch(r'[a-f0-9]{64}', asset['sha256']) or not 0 < asset['size'] <= 2 * 1024**3:
        raise ValueError('更新文件校验或大小无效')
    asset = dict(asset)
    asset['url'] = UPDATE_BASE_URL + '/versions/' + asset['version'] + '/' + name
    return asset


def client_asset():
    key = asset_key()
    with open_url(UPDATE_BASE_URL + '/web-only/client/latest.json', timeout=15) as response:
        payload = verify_manifest(json.loads(response.read(262144)))
    if payload.get("kind") != "kanken-client":
        raise ValueError("客户端更新频道不匹配")
    asset = dict(payload['assets'][key])
    version_tuple(asset['version'])
    expected = {"macOS-arm64": "Kanken-arm64.tar.gz", "Windows-x86_64": "Kanken-x64.zip"}
    if (asset["name"] != expected[key] or not re.fullmatch('[0-9a-f]{64}', asset['sha256'])
            or not 0 < asset["size"] <= 512 * 1024**2):
        raise ValueError("客户端更新包无效")
    asset["url"] = UPDATE_BASE_URL + "/web-only/versions/" + asset["version"] + "/" + asset["name"]
    return asset
