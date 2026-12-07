# safeai-skills

SafeAI에서 함께 쓰는 Claude 스킬 모음이다. 스킬 하나가 폴더 하나다.

| 폴더 | 하는 일 | 고치는 곳 |
| --- | --- | --- |
| `human-writing` | 한국어 글을 사람이 쓴 것처럼, AI 티 없이 쓰는 문체 규칙 | [hy0909/skills](https://github.com/hy0909/skills/tree/main/human-writing) |
| `mckinsey-deck` | 맥킨지 스타일 보고서 장표를 PPTX로 만드는 스킬 | 이 저장소 |

## 쓰는 법

저장소를 받은 뒤 쓰려는 스킬 폴더를 `~/.claude/skills` 아래에 연결한다.

```bash
git clone https://github.com/safeai-kr/safeai-skills.git
ln -s "$PWD/safeai-skills/mckinsey-deck" ~/.claude/skills/mckinsey-deck
ln -s "$PWD/safeai-skills/human-writing" ~/.claude/skills/human-writing
```

`git pull`을 하면 연결된 스킬도 같이 최신이 된다.

## human-writing 은 여기서 고치지 않는다

`human-writing` 폴더는 원본 저장소 hy0909/skills에서 매시간 자동으로 가져온다. 여기서 고친 내용은 다음 번 가져올 때 원본으로 덮어쓰이기 때문에, 고칠 것이 있으면 원본 저장소에서 고친다.

바로 가져오려면 Actions 화면에서 `human-writing 가져오기`를 직접 돌린다.

## 스킬 더하기

새 폴더를 만들고 그 안에 `SKILL.md`를 둔 뒤, 위 표에 한 줄을 더한다.
