# claudecode-ms-teams

Claude Code 세션과 Microsoft Teams 채팅방을 잇는 양방향 채널 플러그인.

- 턴이 끝나면 Claude Code 의 마지막 응답을 Teams 채팅방으로 보낸다.
- 연동한 채팅방에 보낸 메시지는 키워드 없이 모두 세션에 전달된다.
- 권한 요청, 질문(AskUserQuestion), plan 승인을 Teams 로 알리고 Teams 답장으로 응답할 수 있다. 터미널 다이얼로그도 그대로 떠 있어 먼저 한 응답이 적용된다.
- `claudecode-ms-teams send` 로 세션 없이 스크립트에서 Teams 로 보낸다.
- (선택) 같은 로그인으로 Microsoft To Do 를 조회 · 생성 · 수정한다.

Microsoft Graph delegated 권한과 폴링으로 동작하므로 Azure Bot, 공개 HTTPS 엔드포인트, Teams 앱 업로드가 필요 없다. 메시지는 봇이 아니라 로그인한 본인 계정으로 올라간다.

## 요구사항

| 항목 | 조건 |
|---|---|
| Claude Code | 2.1.322 에서 검증. Teams → 세션 요청 주입은 [Channels](https://code.claude.com/docs/en/channels) 지원 버전과 claude.ai 로그인 또는 Console API key 가 필요하다 (Bedrock · Vertex · Foundry 미지원) |
| 조직 설정 | Team/Enterprise 플랜은 관리자가 managed settings 의 `channelsEnabled` 를 켜야 채널을 쓸 수 있다 |
| Node.js | 20 이상 |
| Azure AD 앱 | delegated scope `Chat.Create Chat.Read Chat.ReadBasic Chat.ReadWrite ChatMessage.Read ChatMessage.Send offline_access User.Read`. To Do 를 쓰려면 `Tasks.ReadWrite` (조회만 하면 `Tasks.Read`) 를 추가한다 |

앱 등록과 권한 신청은 조직의 Azure 관리자 안내를 따른다.

## 설치

npm 으로 설치하거나 Claude Code 플러그인 마켓플레이스에서 설치한다. 어느 쪽이든 플러그인 이름은 `microsoft-teams@claudecode-ms-teams` 로 같다. `claudecode-ms-teams` CLI(`send` · `doctor` 등)는 npm 으로 설치할 때만 생긴다.

### npm

```bash
npm install -g claudecode-ms-teams
```

postinstall 은 먼저 설정 파일 `~/.config/claudecode-ms-teams/claudecode-ms-teams.json` 을 만든다 (이미 있으면 그대로 둔다). 이어서 npm 설치 경로를 로컬 마켓플레이스 `claudecode-ms-teams` 로 등록하고 플러그인 `microsoft-teams@claudecode-ms-teams` 를 user scope 로 설치한다. 자동 등록이 실패했거나 건너뛰었다면 `claudecode-ms-teams install` 을 실행하고 상태는 `claudecode-ms-teams doctor` 로 확인한다.

업그레이드는 `npm install -g claudecode-ms-teams@latest` 로 한다. 플러그인은 npm 설치 경로에서 바로 로드되므로 다음 세션부터 새 버전이 적용된다. 실행 중인 세션은 다시 시작해야 새 hook 이 적용된다.

### Claude Code 마켓플레이스

```bash
claude plugin marketplace add https://raw.githubusercontent.com/y00njinuk/claudecode-ms-teams/master/marketplace.json
claude plugin install microsoft-teams@claudecode-ms-teams
```

Claude Code 가 npm 레지스트리에서 최신 패키지를 받아 플러그인 캐시에 설치한다 (2.1.352 에서 확인). 설정 파일은 `claude` 를 한 번 실행하면 만들어진다. 직접 만들어도 된다. npm 으로 이미 설치했다면 같은 이름의 마켓플레이스가 등록돼 있어 이 경로는 실패한다. 반대로 이 경로로 설치한 뒤 npm 으로 설치하면 마켓플레이스가 npm 설치 경로로 바뀐다.

업그레이드는 다음 두 명령을 실행하고 세션을 다시 시작한다.

```bash
claude plugin marketplace update claudecode-ms-teams
claude plugin update microsoft-teams@claudecode-ms-teams
```

## 사용

### 1. 설정

`~/.config/claudecode-ms-teams/claudecode-ms-teams.json` 의 `azure.tenantId` · `azure.clientId` · `azure.scopes` 를 채운다. 나머지 항목은 [설정 파일](#설정-파일) 참고.

### 2. 실행

```bash
claude --dangerously-load-development-channels plugin:microsoft-teams@claudecode-ms-teams
```

일반 `claude` 로 실행해도 응답 발신과 권한 · 질문 응답은 동작한다. Teams 메시지를 세션에 새 요청으로 넣는 기능만 채널 모드가 필요하다.

Channels 는 research preview 기능이고 이 플러그인은 Anthropic allowlist 에 없으므로 채널 모드로 실행할 때마다 `--dangerously-load-development-channels` 플래그가 필요하다. 조직 관리자가 `allowedChannelPlugins` 에 등록하면 `--channels` 로 실행할 수 있다.

턴이 끝나면 Stop hook 이 Teams 발신이 끝날 때까지 최대 8초 기다린다. 그래서 `claude -p` 처럼 응답 직후 종료해도 마지막 응답이 전송된다.

### 3. 연동

세션에서 `/microsoft-teams:connect` 를 실행한다.

1. 처음이면 device code 안내(URL + 코드)가 나온다. 브라우저에서 회사 계정으로 로그인한다.
2. 로그인이 끝나면 최근 채팅방 목록이 나온다. 채널 모드가 아니면 "로그인했어" 라고 말해 다시 조회한다.
3. 번호나 `19:...` chatId 를 고른다. 그 채팅방의 메시지는 모두 이 세션에 전달되므로 이 세션 전용 채팅방을 고른다.

채팅방 선택은 세션 메모리에만 보관한다. Claude Code 를 다시 시작하면 다시 고른다 (로그인 토큰은 유지).

### 4. Teams 에서 요청 보내기

연동한 채팅방에 보낸 메시지는 키워드 없이 그대로 세션에 전달된다. 다음 메시지는 전달하지 않는다.

- 연동하기 전에 온 메시지
- `#allow` · `#reject` 같은 답장 명령 (권한 · 질문 응답으로만 처리한다)
- 플러그인이 보낸 메시지. 모두 `[<제목> · <세션 8자>]` 헤더로 시작하며 같은 계정으로 연동된 세션끼리 응답을 주고받는 루프를 막으려고 걸러낸다. 직접 보내는 메시지를 이 형식으로 시작하면 세션에 전달되지 않는다.
- 다른 사용자의 메시지 (`access.allowedUserIds` 에 있으면 전달한다)

예전 호출 키워드(`#claude` · `가재야` 등)는 더 이상 필요 없다. 붙여 보내면 떼고 전달한다. 세션이 질문 답을 기다리는 동안 보낸 메시지는 새 요청이 아니라 그 질문의 답으로 쓴다.

### 5. Teams 답장으로 응답하기

세션이 권한 승인이나 질문 응답을 기다리면 Teams 로 알림이 온다. 대기 중인 요청이 하나면 코드 없이 명령만 보내면 된다.

| 명령 | 동작 |
|---|---|
| `#allow` | 이번 한 번만 승인 (plan 승인 요청이면 계획 승인) |
| `#allow-always` | 승인하고 세션이 끝날 때까지 같은 도구의 요청을 자동 승인 |
| `#allow-reset` | 자동 승인을 모두 끈다 |
| `#reject` | 거부 |
| `<선택지>` 또는 `<번호>` | 질문에 답한다. 복수 선택은 쉼표로 구분 |
| `text: <자유 텍스트>` | 선택지와 대조하지 않고 그대로 답한다 (숫자 자체가 답이거나 쉼표가 든 답) |
| `#skip` | 질문을 건너뛴다 |

- 같은 종류(권한 / 질문)의 요청이 여럿 대기 중이면 코드 없는 답장은 적용하지 않고 `⚠️ 대상 지정 필요` 로 각 요청의 코드를 알려준다. 그때는 `#allow pa7k9m` · `#answer q3x9m2 yes` 처럼 알림 헤더의 코드를 붙인다.
- 코드 없는 답장은 그 답장보다 먼저 알림이 온 요청에만 적용된다.
- 터미널에서 먼저 응답하면 그 응답이 적용된다. 대기 요청은 24시간 뒤 만료된다.
- 대기 요청이 없을 때 보낸 답장, 모르는 코드를 붙인 답장, 형식이 틀린 답장은 후속 메시지 없이 무시한다.
- 확인 메시지는 `✅ 전달됨` 이다. Claude Code 가 적용 결과를 알려주지 않으므로 같은 턴 안에 터미널에서 이미 응답한 권한 요청에 뒤늦게 답하면 전달은 되지만 적용되지 않는다.
- 선택지 label 은 대소문자를 구분하지 않는다. 선택지에 없는 답은 입력한 그대로 전달한다. 질문이 여러 개면 순서대로 하나씩 받아 모두 채운 뒤 한 번에 전달한다.
- sub-agent 의 요청에는 `🌿 sub-agent <이름>` 배너가 붙는다. sub-agent 가 낸 질문에는 `#answer <답>` 으로 답한다.
- 터미널에서 Esc 로 질문을 닫으면 Claude Code 가 알려주지 않아 질문이 대기로 남고 다음 Teams 메시지가 그 답으로 쓰인다. 확인 메시지로 드러나므로 다시 보내면 된다.

`#allow-always` 는 도구 단위로 승인한다.

- `Bash` 요청에 쓰면 이후 모든 `Bash` 명령이 명령 내용과 무관하게 승인된다. 다른 도구는 계속 묻는다.
- 같은 도구로 대기 중인 요청도 함께 승인하고 턴이 바뀌거나 sub-agent 가 요청해도 계속 적용된다. plan 승인 요청에 쓰면 이후 계획도 자동 승인한다.
- 대기 요청이 여럿이어도 모두 같은 도구면 코드 없이 쓸 수 있다. 이때는 Claude Code 규칙을 저장하지 않는다.
- Claude Code 가 제안한 "앞으로 묻지 않기" 규칙이 있으면 함께 저장한다. 이 규칙은 `#allow-reset` 으로 지워지지 않으므로 터미널의 `/permissions` 에서 정리한다.
- workspace 밖 경로(`~/…` 포함) · `.claude/` · `.git/` · `.mcp.json` 을 건드리는 요청과 질문(AskUserQuestion)은 자동 승인 중에도 다시 묻는다. 세션의 workspace 를 아직 모를 때도 다시 묻는다.
- 자동 승인한 요청은 Teams 로 따로 알리지 않는다. 자동 승인 중인 도구는 `status` 도구로 확인한다.
- `#allow-reset`, 연동 해제(`disconnect`), 다른 채팅방 선택, Claude Code 재시작으로 해제된다.

### 6. 스크립트에서 보내기 (`send`)

세션 없이 Markdown 한 건을 채팅방으로 보낸다. 예약 작업이 `claude -p` 결과를 보고할 때처럼 무인 스크립트에서 쓴다.

```bash
cat results/pending/*.md | claude -p "$(cat prompts/report.md)" > report.md
claudecode-ms-teams send --chat "19:...@thread.v2" --title claude-nightly --file report.md   # --file 생략 시 stdin
```

| 종료 코드 | 의미 |
|---|---|
| 0 | 전송됨 (stdout 에 message id) |
| 1 | 발신 실패 (네트워크 · Graph 오류, 원인은 stderr) |
| 2 | 사용법 오류 (인자 · 빈 본문 · 파일 읽기) |
| 3 | 설정 · 로그인 필요 (azure 미설정 · 토큰 없음 · 만료). 대화형 `claude` 에서 `/microsoft-teams:connect` 로 로그인한다 |

- 대화형 세션에서 로그인해 둔 `tokens.json` 을 쓴다. `send` 는 로그인을 시작하지 않는다.
- chatId 는 `/microsoft-teams:connect` 목록에 나온 `19:...` 값이다.
- 메시지는 `[<제목> · -]` 헤더로 시작하므로 같은 채팅방에 연동된 세션에는 전달되지 않는다.
- 본문이 Teams 메시지 크기(약 25KB HTML)를 넘으면 뒷부분을 자르고 알린다.

### 7. Microsoft To Do (선택)

같은 Microsoft 로그인으로 To Do 를 쓴다. 설정하지 않으면 To Do 도구를 노출하지 않는다.

1. Azure AD 앱에 delegated `Tasks.ReadWrite` 권한을 추가한다 (조직 정책에 따라 관리자 동의).
2. 설정의 `azure.scopes` 끝에 `Tasks.ReadWrite` 를 추가한다 (조회만 하려면 `Tasks.Read`).
3. Claude Code 세션을 다시 시작한다. 도구 목록은 세션 시작 때 정해진다.
4. 이미 로그인해 있었다면 "Teams 다시 로그인해줘" 처럼 요청해 `/microsoft-teams:connect` 를 `relogin` 으로 실행한다. 새 로그인이 끝날 때까지 기존 로그인으로 Teams 는 계속 동작한다.

`Tasks.ReadWrite` 를 넣으면 목록 · task · checklist 를 다루는 `todo_*` 도구 7개가, `Tasks.Read` 만 넣으면 조회 도구 3개(`todo_list_lists` · `todo_list_tasks` · `todo_get_task`)가 생긴다. 세션에서 자연어로 요청하면 된다.

```
"업무" 목록에 내일까지 "주간 보고서 작성" 추가하고 체크리스트로 초안 · 검토 넣어줘
보고서 task 금요일 오후 3시에 알림 걸어줘
```

- 목록을 생략하면 기본 목록(To Do 의 "작업" / "Tasks")을 쓴다.
- 기한은 날짜, 알림은 날짜와 시각(생략 시 09:00)으로 해석한다. 시간대는 `todo.timeZone`, 비어 있으면 시스템 시간대다.
- 삭제(`todo_delete_task`)는 복구할 수 없다.
- `status` 도구가 To Do 사용 상태와 저장된 토큰의 Tasks 권한을 보여준다.

| 안내 | 조치 |
|---|---|
| `저장된 로그인 토큰에 Tasks.ReadWrite 권한이 없습니다` · `HTTP 403` | `azure.scopes` 와 Azure 앱 권한을 확인한 뒤 `/microsoft-teams:connect` 로 다시 로그인한다 |
| `Microsoft To Do 권한(Tasks) 동의가 필요합니다` | Azure 앱에 Tasks 권한과 관리자 동의가 없다. 이때도 Teams 기능은 계속 동작한다 |
| `HTTP 400 … todo.timeZone` | `todo.timeZone` 을 Windows 시간대 이름(예: `Korea Standard Time`)으로 바꾼다 |

## 보안

- 세션에 요청을 넣고 답장으로 승인 · 응답할 수 있는 사람은 로그인한 본인뿐이다. 동료를 허용하려면 `access.allowedUserIds` 에 Entra 사용자 ID 를 넣는다. 허용된 사람도 Teams 답장으로 도구 실행을 승인(`#allow-always` 포함)할 수 있다는 점에 유의한다.
- `#allow-always` 는 도구 단위로 넓게 승인한다 (`Bash` 면 모든 명령). 필요 없어지면 `#allow-reset` 으로 끈다.
- 로그인(device code)은 터미널에서 `/microsoft-teams:connect` 로만 시작한다. 토큰이 만료 · 폐기되면 자동으로 다시 로그인하지 않고 안내만 한다. 로그인 진행 중에는 Teams 로 나가는 메시지에서 코드를 가리고 로그인 후 계정이 바뀌었으면 연동을 해제한다.
- 토큰은 `tokens.json` (권한 0600) 에만 저장한다. hook 과 MCP 서버는 `127.0.0.1` 과 세션별 임의 토큰으로만 통신한다.
- 한 채팅방에는 세션 하나만 연동한다. 채팅방 메시지와 코드 없는 답장 명령은 연동된 모든 세션에 적용된다. 다른 사람과 대화하는 채팅방도 고르지 않는다 (본인 메시지가 모두 세션에 들어간다).

## 설정 파일

```jsonc
{
  "azure": { "tenantId": "", "clientId": "", "scopes": "" },
  "polling": { "intervalMs": 5000, "backoff1Ms": 600000, "backoff2Ms": 3600000 },
  "access": { "allowedUserIds": [] },
  "log": { "file": "~/.config/claudecode-ms-teams/claudecode-ms-teams.log", "enabled": false },
  "tokens": { "file": "~/.config/claudecode-ms-teams/tokens.json" },
  "todo": { "timeZone": "" }
}
```

| 섹션 | 설명 |
|---|---|
| `azure` | Azure AD 앱 설정. `scopes` 에 `offline_access` 필수 (refresh token) |
| `polling` | 폴링 주기. 마지막 활동 후 `backoff1Ms` 가 지나면 3배, `backoff2Ms` 가 지나면 6배로 늘어난다 (기본 5초 → 15초 → 30초) |
| `access.allowedUserIds` | 본인 외에 세션 요청과 답장 명령을 보낼 수 있는 Entra 사용자 ID |
| `log` | `enabled=false` (기본) 면 로그 파일을 만들지 않는다. `true` 면 세션 시작 시 비우고 기록한다 |
| `tokens` | 토큰 파일 경로 |
| `todo.timeZone` | To Do 기한 · 알림 시간대 (IANA 예: `Asia/Seoul`, 또는 Windows 이름). 비어 있으면 시스템 시간대 |

`XDG_CONFIG_HOME` 이 설정돼 있으면 `~/.config` 대신 그 경로를 쓴다. 사내망 프록시 인증서 오류가 나면 `NODE_EXTRA_CA_CERTS=<사내 CA 번들>` 을 설정한 뒤 Claude Code 를 다시 시작한다.

## CLI

npm 글로벌 설치에서만 쓴다. 마켓플레이스로 설치한 상태에서 `npx` 로 `install` 을 실행하면 마켓플레이스가 npx 임시 경로로 바뀐다.

```
claudecode-ms-teams install             Claude Code 에 플러그인 등록 (업그레이드 후에는 버전 기록 갱신)
claudecode-ms-teams uninstall [--purge] 등록 해제 (--purge: 설정·토큰도 삭제)
claudecode-ms-teams doctor              설치 상태 진단 (Microsoft To Do 설정 · 토큰 권한 포함)
claudecode-ms-teams send --chat <19:...> [--file <경로>] [--title <제목>]
                                        세션 없이 채팅방으로 한 건 발신 (종료 코드 0 · 1 · 2 · 3)
```

## 제거

npm 은 글로벌 패키지를 제거할 때 스크립트를 실행하지 않으므로 등록부터 해제한다.

```bash
claudecode-ms-teams uninstall   # 설정·토큰까지 지우려면 --purge
npm uninstall -g claudecode-ms-teams
```

마켓플레이스로 설치했다면 다음을 실행한다. 설정·토큰은 `~/.config/claudecode-ms-teams/` (`XDG_CONFIG_HOME` 을 쓰면 그 아래) 에 남으므로 필요하면 이 디렉토리를 지운다.

```bash
claude plugin uninstall microsoft-teams@claudecode-ms-teams
claude plugin marketplace remove claudecode-ms-teams
```

## 개발

```bash
npm install --no-audit --no-fund
bun test              # 테스트
bunx tsc --noEmit     # 타입 체크
npm run build         # dist 빌드
claude --plugin-dir . # 이 저장소를 플러그인으로 바로 로드
```

설계는 저장소의 `ARCHITECTURE.md` 참고.

## License

MIT
