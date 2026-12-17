"""
Using the TBTgen app away from the Mac, through a Cloudflare Tunnel with a Cloudflare Access login in front.

The app still listens only on 127.0.0.1. cloudflared (running on the same Mac) carries requests for the admin
address (e.g. admin.triviabytroy.com) to it, and Cloudflare Access makes people sign in first. This module lets
the app accept that address, but only on requests that carry a valid Access token (the Cf-Access-Jwt-Assertion
header, an RS256 JWT signed by Cloudflare). So a tunnel set up without an Access policy still can't reach the app.

Settings live in tbtgen_config.json (not in Git):

  "remote": {"hostname": "admin.triviabytroy.com",
             "team": "triviabytroy",          # the Zero Trust team name (or triviabytroy.cloudflareaccess.com)
             "aud": "<Application Audience (AUD) tag from the Access application>",
             "port": 8642}                     # optional: the port the tunnel points at (default 8642)

Standard library only (RSA signature check done with pow()), like the rest of TBTgen.
"""
import base64
import hashlib
import hmac
import json
import threading
import time
import urllib.request
from pathlib import Path

CONFIG = Path(__file__).resolve().parent / "tbtgen_config.json"
DEFAULT_PORT = 8642
LEEWAY = 60             # seconds of clock difference allowed on exp / nbf
KEYS_TTL = 3600         # refetch Cloudflare's signing keys at least this often
KEYS_RETRY = 300        # an unknown key id refetches at most this often (keys rotate every few weeks)

# DigestInfo prefix for SHA-256 (RFC 8017 section 9.2, note 1)
SHA256_PREFIX = bytes.fromhex("3031300d060960864801650304020105000420")

KEYS = {"keys": {}, "fetched": 0.0, "url": None}
KEYS_LOCK = threading.Lock()


class AccessError(Exception):
    pass


def load():
    """The "remote" settings, normalised, or None when remote access isn't set up (or is set up wrongly)."""
    try:
        cfg = json.loads(CONFIG.read_text()).get("remote") if CONFIG.exists() else None
    except ValueError:
        return None
    if not isinstance(cfg, dict):
        return None
    host = str(cfg.get("hostname") or "").strip().lower().rstrip(".")
    team = str(cfg.get("team") or "").strip().lower()
    aud = str(cfg.get("aud") or "").strip()
    if not (host and team and aud):
        return None
    team = team.removeprefix("https://").split("/")[0]
    if not team.endswith(".cloudflareaccess.com"):
        team += ".cloudflareaccess.com"
    try:
        port = int(cfg.get("port") or DEFAULT_PORT)
    except (TypeError, ValueError):
        port = DEFAULT_PORT
    return {"hostname": host, "issuer": f"https://{team}", "certs": f"https://{team}/cdn-cgi/access/certs",
            "aud": aud, "port": port}


def problem():
    """Why the "remote" block in tbtgen_config.json is unusable, or "" (also "" when there is none)."""
    try:
        cfg = json.loads(CONFIG.read_text()).get("remote") if CONFIG.exists() else None
    except ValueError:
        return ""
    if cfg is None:
        return ""
    if load() is None:
        return 'tbtgen_config.json "remote" needs hostname, team and aud: remote access is OFF'
    return ""


def _b64(s):
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def _int(s):
    return int.from_bytes(_b64(s), "big")


def _fetch_keys(url):
    req = urllib.request.Request(url, headers={"User-Agent": "TBTgen"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    keys = {}
    for k in data.get("keys", []):
        if k.get("kty") == "RSA" and k.get("kid") and k.get("n") and k.get("e"):
            keys[k["kid"]] = (_int(k["n"]), _int(k["e"]))
    if not keys:
        raise AccessError("Cloudflare Access returned no signing keys")
    return keys


def _key(cfg, kid):
    now = time.time()
    with KEYS_LOCK:
        stale = KEYS["url"] != cfg["certs"] or now - KEYS["fetched"] > KEYS_TTL
        unknown = kid not in KEYS["keys"] and now - KEYS["fetched"] > KEYS_RETRY
        if stale or unknown:
            try:
                KEYS.update(keys=_fetch_keys(cfg["certs"]), fetched=now, url=cfg["certs"])
            except AccessError:
                raise
            except Exception as e:
                if KEYS["url"] != cfg["certs"] or not KEYS["keys"]:
                    raise AccessError(f"could not get Cloudflare Access keys: {e}")
                # keep using the keys we have if Cloudflare is briefly unreachable
        return KEYS["keys"].get(kid)


def rsa_ok(n, e, msg, sig):
    """RSASSA-PKCS1-v1_5 with SHA-256 (JWT "RS256") signature check."""
    k = (n.bit_length() + 7) // 8
    if len(sig) != k:
        return False
    s = int.from_bytes(sig, "big")
    if s >= n:
        return False
    em = pow(s, e, n).to_bytes(k, "big")
    t = SHA256_PREFIX + hashlib.sha256(msg).digest()
    if k < len(t) + 11:
        return False
    expected = b"\x00\x01" + b"\xff" * (k - len(t) - 3) + b"\x00" + t
    return hmac.compare_digest(em, expected)


def verify(token, cfg, now=None):
    """Check a Cf-Access-Jwt-Assertion token; returns its claims or raises AccessError."""
    if not token or token.count(".") != 2:
        raise AccessError("no Access token")
    h64, p64, s64 = token.split(".")
    try:
        header = json.loads(_b64(h64))
        claims = json.loads(_b64(p64))
        sig = _b64(s64)
    except (ValueError, UnicodeDecodeError):
        raise AccessError("unreadable Access token")
    if not isinstance(header, dict) or not isinstance(claims, dict):
        raise AccessError("unreadable Access token")
    if header.get("alg") != "RS256":
        raise AccessError("unexpected token algorithm")
    key = _key(cfg, header.get("kid"))
    if not key or not rsa_ok(key[0], key[1], f"{h64}.{p64}".encode("ascii"), sig):
        raise AccessError("bad Access token signature")
    now = time.time() if now is None else now
    aud = claims.get("aud")
    auds = aud if isinstance(aud, list) else [aud]
    if cfg["aud"] not in auds:
        raise AccessError("Access token is for another application")
    if claims.get("iss") != cfg["issuer"]:
        raise AccessError("Access token from another team")
    exp, nbf = claims.get("exp"), claims.get("nbf")
    if not isinstance(exp, (int, float)) or exp < now - LEEWAY:
        raise AccessError("Access token expired")
    if isinstance(nbf, (int, float)) and nbf > now + LEEWAY:
        raise AccessError("Access token not valid yet")
    return claims
