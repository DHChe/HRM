#!/bin/bash
# 이 저장소의 검사를 모두 돌린다. 하나라도 실패하면 종료 코드 1로 끝난다.
# 내 컴퓨터와 GitHub 자동 검사(CI)가 같은 파일을 쓰게 하려고 한곳에 모았다.
cd "$(dirname "$0")/.." || exit 1
export PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1

failed=""

check() {
  local name="$1" out
  shift
  if out="$("$@" 2>&1)"; then
    echo "통과: $name"
  else
    echo "실패: $name"
    printf '%s\n' "$out" | tail -n 80
    failed="$failed
- $name"
  fi
}

if ! command -v uv >/dev/null 2>&1; then
  echo "uv가 없어 검사를 돌릴 수 없습니다. 설치 방법: https://docs.astral.sh/uv/"
  exit 1
fi

check "입사·퇴사 서류 테스트" uv run .claude/skills/hr-onoffboarding-docs/scripts/test_onoff.py
check "완료 확인 테스트: 공휴일 기한과 최저임금" uv run acceptance/test_holidays_and_minwage.py

if [ -n "$failed" ]; then
  echo
  echo "실패한 검사:$failed"
  exit 1
fi
echo "모든 검사 통과"
