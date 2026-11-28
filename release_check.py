"""Is this Clinic EMR genuine? Checks the author's digital signature on the release.

A release (made by the author's make_release tool) carries RELEASE.json - product, author, version and the SHA-256
of every program file - and RELEASE.sig, the author's Ed25519 signature of RELEASE.json. This checks the signature
with the author's public key (license.PUBLIC_KEY) and every file against its recorded fingerprint. A file changed by
anyone else, or a signature by anyone else, fails the check.

    python release_check.py [folder]     -> prints the result; exit code 0 = genuine
"""
import base64, hashlib, json, os, sys

import license

HERE = os.path.dirname(os.path.abspath(__file__))


def check(folder=HERE):
    """{'ok': bool, 'signed': bool, 'author', 'version', 'date', 'problem', 'changed': [...]}"""
    man_p, sig_p = os.path.join(folder, "RELEASE.json"), os.path.join(folder, "RELEASE.sig")
    if not os.path.isfile(man_p):
        return {"ok": False, "signed": False, "problem": "not a signed release (development copy)"}
    try:
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        body = open(man_p, "rb").read()
        sig = base64.b64decode(open(sig_p, "rb").read().strip())
        Ed25519PublicKey.from_public_bytes(base64.b64decode(license.PUBLIC_KEY)).verify(sig, body)
    except Exception:
        return {"ok": False, "signed": True, "problem": "the signature is not the author's - this copy is not genuine"}
    man = json.loads(body)
    changed = []
    for rel, digest in man.get("files", {}).items():
        p = os.path.join(folder, rel.replace("/", os.sep))
        try:
            with open(p, "rb") as f:
                ok = hashlib.sha256(f.read().replace(b"\r\n", b"\n")).hexdigest() == digest
        except OSError:
            ok = False
        if not ok:
            changed.append(rel)
    res = {"ok": not changed, "signed": True, "author": man.get("author"), "version": man.get("version"),
           "date": man.get("date"), "product": man.get("product"), "files": len(man.get("files", {})), "changed": changed}
    if changed:
        res["problem"] = f"{len(changed)} file(s) were changed after the author signed them"
    return res


if __name__ == "__main__":
    r = check(sys.argv[1] if len(sys.argv) > 1 else HERE)
    if r["ok"]:
        print(f"VERIFIED: {r['product']} {r['version']} - signed by {r['author']} ({r['date']}), {r['files']} files intact")
    else:
        print("NOT VERIFIED: " + r.get("problem", "") + ("".join("\n  changed: " + c for c in r.get("changed", [])[:20])))
    sys.exit(0 if r["ok"] else 1)
