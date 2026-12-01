"""golden/baseline_parts.json を生成する(再生成はこのスクリプトのみ)。

対象は build_templates.THEMES の全 id。
  generated  : design なしで generate_presentation(SAMPLE) を走らせた出力 PPTX の zip パート sha256
  build_theme: build_theme(THEMES[i]) を保存した PPTX の zip パート sha256
  tree_hash  : 生成時の `gate.py hash --repo .` の TREE_HASH(出力 stdout 全体も gate_output に保存)

使い方: python3 tests/acceptance/make_golden.py   (ルートが堅牢化確定後に 1 回だけ実行)
"""
import argparse
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import acc_common as C  # noqa: E402

REPO = C.ROOT


def use_repo(repo):
    """指定ディレクトリのコード・テンプレで生成するよう import 経路と ROOT を切り替える。"""
    global REPO
    REPO = os.path.abspath(repo)
    if C.ROOT in sys.path:
        sys.path.remove(C.ROOT)
    sys.path.insert(0, REPO)
    C.ROOT = REPO


def tree_hash():
    gate = os.path.expanduser("~/.claude/scripts/gate/gate.py")
    p = subprocess.run(["python3", gate, "hash", "--repo", "."], cwd=REPO,
                       capture_output=True, text=True, timeout=300)
    if p.returncode != 0:
        raise SystemExit("gate.py hash が失敗: " + p.stderr)
    m = re.search(r"TREE_HASH\s*[=:]\s*([0-9a-fA-F]{40})", p.stdout)
    if not m:  # 接頭辞なし: 最終行が 40 桁の 16 進だけ
        lines = [l.strip() for l in p.stdout.splitlines() if l.strip()]
        m = re.fullmatch(r"([0-9a-fA-F]{40})", lines[-1]) if lines else None
    if not m:
        raise SystemExit("TREE_HASH が出力に無い: " + p.stdout)
    return m.group(1).lower(), p.stdout


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=REPO, help="生成・ハッシュ取得の対象ディレクトリ(既定: このリポジトリ)")
    use_repo(ap.parse_args().repo)
    import build_templates
    th, raw = tree_hash()
    data = {"tree_hash": th, "gate_output": raw, "generated": {}, "build_theme": {}}
    for theme in build_templates.THEMES:
        tid = theme["id"]
        data["generated"][tid] = C.parts(C.gen(tid))
        data["build_theme"][tid] = C.parts(C.prs_bytes(build_templates.build_theme(theme)))
    os.makedirs(os.path.dirname(C.GOLDEN), exist_ok=True)
    with open(C.GOLDEN, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1, sort_keys=True)
    print("wrote", C.GOLDEN, "TREE_HASH", th)


if __name__ == "__main__":
    main()
