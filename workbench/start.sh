#!/bin/zsh
# 启动工作台：先跑技能清单预检，通过后再起本地服务
set -e
cd "$(dirname "$0")/.."
PY="$HOME/.workbuddy/binaries/python/envs/default/bin/python"
"$PY" tools/check_skills.py
exec "$PY" workbench/server.py
