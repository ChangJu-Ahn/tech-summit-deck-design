#!/usr/bin/env bash
# tech-summit-deck-design 스킬을 ~/.scout/m-skills/ 에 설치합니다.
set -euo pipefail

DEST="$HOME/.scout/m-skills/tech-summit-deck-design"
SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

mkdir -p "$HOME/.scout/m-skills"

if [ "$SRC" = "$DEST" ]; then
  echo "이미 올바른 위치에 있습니다: $DEST"
  exit 0
fi

if [ -e "$DEST" ]; then
  echo "기존 설치가 있습니다: $DEST"
  read -r -p "덮어쓸까요? [y/N] " ans
  case "$ans" in
    y|Y) rm -rf "$DEST" ;;
    *) echo "취소했습니다."; exit 1 ;;
  esac
fi

cp -R "$SRC" "$DEST"
echo "설치 완료: $DEST"
echo "에이전트를 다시 시작하면 /tech-summit-deck-design 스킬을 인식합니다."
