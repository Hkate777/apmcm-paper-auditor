# -*- coding: utf-8 -*-
"""SHA-256 manifest for the final submission package.

Usage:
  python manifest.py --dir deliverables/ --out deliverables/manifest.sha256.json
  python manifest.py --files a.pdf b.pdf c.zip --out manifest.json
  python manifest.py --verify deliverables/manifest.sha256.json [--root deliverables/]

Records deterministic hashes (sorted by path) so a delivered package can be
checked for accidental modification or truncation before upload.
"""
import argparse
import hashlib
import json
import os
import sys

DEFAULT_EXCLUDE = {"__pycache__", ".DS_Store", "manifest.sha256.json"}


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _rel(path, root):
    return os.path.relpath(path, root).replace(os.sep, "/")


def build_manifest(files=(), dirs=(), root=None, exclude=()):
    """Collect explicit files and/or recursive directories into a manifest dict."""
    exclude = set(exclude) | DEFAULT_EXCLUDE
    collected = {}
    for f in files:
        if not os.path.isfile(f):
            raise FileNotFoundError(f)
        base = root or os.path.dirname(os.path.abspath(f)) or "."
        collected[_rel(os.path.abspath(f), os.path.abspath(base))] = os.path.abspath(f)
    for d in dirs:
        if not os.path.isdir(d):
            raise NotADirectoryError(d)
        for cur, subdirs, names in os.walk(d):
            subdirs[:] = [s for s in subdirs if s not in exclude]
            for fn in sorted(names):
                if fn in exclude:
                    continue
                full = os.path.abspath(os.path.join(cur, fn))
                base = root or os.path.abspath(d)
                collected[_rel(full, base)] = full
    rows = []
    for rel in sorted(collected):
        full = collected[rel]
        rows.append({"path": rel, "size": os.path.getsize(full), "sha256": _sha256(full)})
    return {"format": "apmcm-submission-manifest-v1", "algorithm": "sha256",
            "file_count": len(rows), "total_bytes": sum(r["size"] for r in rows),
            "files": rows}


def write_manifest(manifest, out):
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    return out


def verify_manifest(manifest, root=None):
    """Verify every recorded file; return gate-compatible checks."""
    checks = []

    def add(code, item, severity, ok, detail, fix_hint=""):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "fix_hint": fix_hint, "manual_review": False})

    if isinstance(manifest, (str, os.PathLike)):
        manifest_path = os.path.abspath(manifest)
        with open(manifest_path, encoding="utf-8") as f:
            manifest = json.load(f)
        root = root or os.path.dirname(manifest_path)
    root = os.path.abspath(root or ".")
    rows = manifest.get("files", [])
    add("MAN-01", "清单结构", "error", bool(rows) and manifest.get("algorithm") == "sha256",
        f"algorithm={manifest.get('algorithm')}, files={len(rows)}",
        "用 manifest.py 生成清单后再校验")

    bad = []
    for r in rows:
        full = os.path.join(root, r["path"])
        if not os.path.isfile(full):
            bad.append(f"{r['path']}: missing")
            add("MAN-ERR", f"清单条目 {r['path']}", "error", False, "文件缺失",
                "重新生成或补齐交付文件")
            continue
        size = os.path.getsize(full)
        digest = _sha256(full)
        if size != r["size"] or digest != r["sha256"]:
            reason = "size mismatch" if size != r["size"] else "sha256 mismatch"
            bad.append(f"{r['path']}: {reason}")
            add("MAN-ERR", f"清单条目 {r['path']}", "error", False,
                f"expected {r['size']}B/{r['sha256'][:12]}, got {size}B/{digest[:12]}",
                "文件已被修改，重新确认内容并生成新清单")
    if not bad and rows:
        add("MAN-02", "交付包完整性校验", "info", True,
            f"{len(rows)} 个文件、{manifest.get('total_bytes')} 字节全部通过 SHA-256 校验")
    return checks


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--files", nargs="*", default=[])
    ap.add_argument("--dir", nargs="*", default=[])
    ap.add_argument("--root", default=None)
    ap.add_argument("--out", default=None)
    ap.add_argument("--verify", default=None, help="校验已有清单 JSON")
    args = ap.parse_args(argv)

    if args.verify:
        checks = verify_manifest(args.verify, root=args.root)
        ok = all(c["passed"] for c in checks)
        for c in checks:
            print(f"[{'OK' if c['passed'] else c['severity'].upper()}] {c['code']} "
                  f"{c['item']}: {c['detail']}")
        return 0 if ok else 2
    if not args.files and not args.dir:
        ap.error("provide --files/--dir, or --verify")
    man = build_manifest(files=args.files, dirs=args.dir, root=args.root)
    if args.out:
        write_manifest(man, args.out)
        print("manifest written:", args.out)
    else:
        print(json.dumps(man, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
