#!/usr/bin/env bash
set -euo pipefail

REPO_NAME=${1:-}
if [ -z "$REPO_NAME" ]; then
  echo "Usage: bash scripts/publish_to_github.sh <repo_name>"
  exit 1
fi

if [ -z "${GITHUB_USER:-}" ] || [ -z "${GITHUB_TOKEN:-}" ]; then
  echo "Please set GITHUB_USER and GITHUB_TOKEN env vars."
  exit 1
fi

cd "$(dirname "$0")/.."

# Create repo via GitHub API (if not exists)
API=https://api.github.com/user/repos
resp=$(curl -s -o /dev/null -w "%{http_code}" -u "$GITHUB_USER:$GITHUB_TOKEN" \
  -H "Accept: application/vnd.github+json" \
  -d "{\"name\":\"$REPO_NAME\",\"private\":false}" \
  $API || true)

if [ "$resp" = "201" ] || [ "$resp" = "422" ]; then
  echo "Repository status: $resp (201=created, 422=already exists)"
else
  echo "Unexpected GitHub API response: $resp" >&2
fi

git init
git add .
git commit -m "Add INN parser (Playwright + Excel)" || true
git branch -M main
git remote remove origin 2>/dev/null || true
git remote add origin https://$GITHUB_USER:$GITHUB_TOKEN@github.com/$GITHUB_USER/$REPO_NAME.git
git push -u origin main

echo "Pushed to: https://github.com/$GITHUB_USER/$REPO_NAME"
