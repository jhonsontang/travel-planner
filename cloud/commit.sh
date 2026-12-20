#!/bin/bash
# 把 plan/ 和 state/ 的变化提交回仓库（token.enc 是加密的刷新令牌）
set -e
git config user.name "trip-bot"
git config user.email "41898282+github-actions[bot]@users.noreply.github.com"
git add -A plan state
if git diff --cached --quiet; then echo "没有变化"; exit 0; fi
git commit -q -m "$1"
for i in 1 2 3; do git pull -q --rebase origin main && git push -q origin HEAD:main && exit 0; sleep 3; done
exit 1
