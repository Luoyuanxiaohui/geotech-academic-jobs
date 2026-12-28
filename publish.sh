#!/usr/bin/env bash
# Validate jobs.json, drop expired entries, commit and push (GitHub Pages auto-deploys).
set -euo pipefail
cd "$(dirname "$0")"
python3 - <<'PY'
import json, pathlib, sys
from datetime import datetime, timezone, timedelta
p = pathlib.Path("jobs.json")
data = json.loads(p.read_text(encoding="utf-8"))
jobs = data.get("jobs", [])
assert isinstance(jobs, list) and jobs, "jobs.json: empty jobs"
seen = set()
for j in jobs:
    for k in ("type","title_zh","institution","country","field","summary","url"):
        assert j.get(k), f"missing {k}: {j.get('title_zh')}"
    assert j["url"] not in seen, f"duplicate url: {j['url']}"
    seen.add(j["url"])
hkt = timezone(timedelta(hours=8))
today = datetime.now(hkt).date().isoformat()
kept = [j for j in jobs if not j.get("deadline") or j["deadline"] >= today]
removed = len(jobs) - len(kept)
if removed:
    data["jobs"] = kept
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"jobs: {len(kept)} live, {removed} expired removed, updated={data.get('updated')}")
PY
git config user.name >/dev/null 2>&1 || git config user.name "Luoyuanxiaohui"
git config user.email >/dev/null 2>&1 || git config user.email "Luoyuanxiaohui@users.noreply.github.com"
git add -A
if git diff --cached --quiet; then
  echo "no changes to publish"
  exit 0
fi
git commit -m "Update geotech jobs $(TZ=Asia/Hong_Kong date '+%Y-%m-%d %H:%M HKT')"
git push origin HEAD
echo "published"
