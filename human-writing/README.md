# Human Writing

한국어 글을 쉽고 자연스럽게 쓰고 다듬는 스킬입니다. 스킬은 AI가 작업할 때 따르는 규칙 모음입니다.

## 언제 쓰나요

기획서나 업무 글을 쓰거나, 이미 쓴 글의 딱딱한 표현을 고칠 때 씁니다. 개발·디자인을 모르는 사람도 뜻을 바로 이해하게 쓰는 것이 목표입니다.

## 어떤 문제를 해결하나요

번역투와 어려운 말 때문에 읽기 힘든 문장을 고칩니다. 이미 자연스러운 문장은 두고, 표현을 바꾸다가 원래 뜻이 달라지지 않게 합니다.

## 어떤 결과를 얻나요

새 글을 쓸 때와 기존 글을 고칠 때의 기준을 나눠 두었습니다.

| 작업 | 결과 |
| --- | --- |
| 새 글 작성 | 핵심부터 설명하고, 비교할 내용은 표로 정리한 글 |
| 기존 글 수정 | 원래 뜻을 지킨 수정본과 주요 수정 이유 |

윤문은 원문의 15% 이하 수정을 목표로 합니다. 30%를 넘으면 멈추고 사용자에게 알립니다. 없는 사실이나 수치는 만들지 않고 `[확인 필요]`로 남깁니다.

문체 개선 효과를 수치로 측정한 자료는 아직 없습니다. 구체적인 수정 전후 사례는 [표현별 예시](references/ai-patterns-ko.md)에서 볼 수 있습니다.

## 어떻게 쓰나요

스킬을 설치한 뒤 원문과 함께 요청합니다.

> 이 글을 개발·디자인을 모르는 사람도 이해할 수 있게 다듬어줘. 원래 뜻은 유지해줘.

저장소를 내려받고 사용하는 도구에 맞게 연결합니다.

```bash
git clone https://github.com/hy0909/skills.git

# Claude Code를 쓸 때
mkdir -p ~/.claude/skills
ln -s "$PWD/skills/human-writing" ~/.claude/skills/human-writing

# Codex를 쓸 때
mkdir -p ~/.codex/skills
ln -s "$PWD/skills/human-writing" ~/.codex/skills/human-writing
```

이미 설치한 폴더가 있다면 연결 명령은 건너뜁니다. 항상 적용하려면 Claude Code의 `~/.claude/CLAUDE.md` 또는 Codex의 `~/.codex/AGENTS.md`에 다음 규칙과 스킬 경로를 적습니다.

> 모든 한국어 글은 human-writing 스킬 규칙을 따른다.

## 자세한 기준

| 문서 | 내용 |
| --- | --- |
| [SKILL.md](SKILL.md) | 글쓰기·윤문 규칙과 참고 출처 |
| [표현별 예시](references/ai-patterns-ko.md) | 피할 표현과 수정 전후 비교 |
| [쉼표와 문장 구조](references/comma-rhythm.md) | 문장을 잇거나 나누는 기준 |
| [문체 샘플](references/voice-samples.md) | 따라 쓸 글을 넣는 자리 |
