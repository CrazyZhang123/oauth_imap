# chatgpt_imap_login

这个仓库提供一条“固定邮箱 + IMAP 收码 + ChatGPT OAuth 登录取 token”的脚本化链路，适合：

- 已经有现成邮箱，只想验证 IMAP 能不能收到 OpenAI 验证码
- 直接为现有 ChatGPT 账号获取 `access_token` / `refresh_token` / `id_token`
- 同时处理域名邮箱和微软消费者邮箱
- 批量跑多个账号并输出汇总结果

当前支持两类邮箱取码方式：

- 普通 IMAP 用户名密码登录
  - 典型场景：QQ 邮箱、企业邮箱、其他支持 IMAP app password 的邮箱
- 微软消费者邮箱 XOAUTH2 登录
  - 典型场景：`hotmail.com` / `outlook.com` / `live.com` / `msn.com`
  - 使用 `refresh_token -> access_token -> XOAUTH2 IMAP`

## 重要说明

这个仓库当前主要公开的是 `chatgpt_imap_login` 脚本层。

完整登录流程仍依赖上游项目中的内部模块，例如：

- `core.base_mailbox`
- `platforms.chatgpt.register`

所以如果你要直接运行完整 ChatGPT OAuth 登录链路，需要：

- 放回原始主仓库中运行
- 或者把对应的 `core/`、`platforms/` 依赖模块一并带上

只测试 IMAP 取码逻辑时，阅读本仓库代码和单独改造会更方便。

## 目录说明

- `login_and_dump_tokens.py`
  - 单账号入口
  - 支持 `--test-imap-only`
- `batch_login_and_dump_tokens.py`
  - 批量入口
  - 支持域名邮箱 / 微软邮箱 / 混合批量
- `config.py`
  - `.env` 加载
  - 登录邮箱与密码解析
  - 微软账号串解析
- `imap_otp_service.py`
  - IMAP 连接
  - OpenAI 邮件筛选
  - 验证码提取与轮询
- `imap_test(1).py`
  - 早期微软 IMAP 实验脚本
- `.env.example`
  - 配置模板
- `output/`
  - 默认输出目录
  - 单账号 JSON 和 `batch-summary-*.json` 都会写到这里

## 安装依赖

仓库根目录已准备 `requirements.txt`：

```bash
python -m venv ".venv"
".venv/bin/pip" install -r "requirements.txt"
```

## 准备配置文件

```bash
cp ".env.example" ".env"
```

`.gitignore` 默认只忽略这些本地开发产物：

- `.env`
- `.venv/`
- `__pycache__/`
- `.pytest_cache/`
- `*.log`

注意：

- `output/` 不会被忽略
- 批量输入用的 `*.txt` 不会被忽略

## 配置说明

### 基础配置

| 变量 | 说明 | 默认值 |
| --- | --- | --- |
| `OPENAI_LOGIN_DOMAIN` | 别名邮箱域名，`a01 -> a01@domain` | `crazyzhang.shop` |
| `OPENAI_LOGIN_PASSWORD` | 共享 ChatGPT 登录密码 | `zxcvbnm12345` |
| `OPENAI_LOGIN_PROXY` | 登录代理 | 空 |

### 普通 IMAP 配置

| 变量 | 说明 | 默认值 |
| --- | --- | --- |
| `OPENAI_IMAP_USER` | IMAP 收件箱账号 | 空 |
| `OPENAI_IMAP_APP_PASSWORD` | IMAP 密码或授权码 | 空 |
| `OPENAI_IMAP_HOST` | IMAP 主机 | `imap.qq.com` |
| `OPENAI_IMAP_PORT` | IMAP 端口 | `993` |
| `OPENAI_IMAP_TARGET_DOMAIN` | 目标邮箱域名补全备用值 | `crazyzhang.shop` |

### 微软邮箱配置

| 变量 | 说明 | 默认值 |
| --- | --- | --- |
| `OPENAI_MICROSOFT_IMAP_ACCOUNT` | 微软账号串：`email----mailbox_password----client_id----refresh_token` | 空 |

说明：

- 第二段 `mailbox_password` 主要用于兼容输入格式。
- 正式 IMAP 鉴权实际使用的是 `client_id + refresh_token`。

### 输出与超时

| 变量 | 说明 | 默认值 |
| --- | --- | --- |
| `OPENAI_OUTPUT_DIR` | 结果输出目录 | `output` |
| `OPENAI_WAIT_OTP_TIMEOUT_SECONDS` | 登录阶段等待验证码秒数 | `180` |
| `OPENAI_ADD_PHONE_OAUTH_OTP_TIMEOUT_SECONDS` | OAuth 补充验证码等待秒数 | `90` |
| `OPENAI_ADD_PHONE_OAUTH_MAX_ATTEMPTS` | fresh login fallback 尝试次数 | `2` |
| `OPENAI_POST_CREATE_LOGIN_DELAY_SECONDS` | post-create fallback 前等待秒数 | `8` |

不配置 `OPENAI_OUTPUT_DIR` 时，脚本默认写到 `output/`。

## 密码解析规则

1. `--password`
2. 如果目标邮箱是微软消费者邮箱，则默认取邮箱前缀
3. `OPENAI_LOGIN_PASSWORD`
4. 兜底默认值 `zxcvbnm12345`

例如：

- `StephenMr4326@hotmail.com` 默认登录密码是 `StephenMr4326`

## 常用命令

### 单账号

```bash
".venv/bin/python" "login_and_dump_tokens.py" --alias "a01"
```

### 只测 IMAP

```bash
".venv/bin/python" "login_and_dump_tokens.py" --alias "a01" --test-imap-only
```

### 微软邮箱

```bash
".venv/bin/python" "login_and_dump_tokens.py" \
  --microsoft-account "someone@hotmail.com----mailbox-password----client_id----refresh_token"
```

### 批量

```bash
".venv/bin/python" "batch_login_and_dump_tokens.py" \
  --account-file "mixed-accounts.txt" \
  --provider-mode "auto" \
  --domain "custom.example" \
  --default-password "shared-gpt-password"
```

## 批量输入格式

### 域名邮箱

```text
alias
email@example.com
alias----password
email@example.com----password
```

### 微软邮箱

```text
email----mailbox_password----client_id----refresh_token
```

空行和 `#` 注释行会自动忽略。

## 输出说明

默认输出目录：

```text
output/
```

单账号结果文件名格式：

```text
<alias>-YYYYMMDDTHHMMSS.json
```

批量脚本会额外生成：

```text
batch-summary-YYYYMMDDTHHMMSS.json
```

## 安全建议

- 不要提交真实 `.env`
- 不要公开真实 `refresh_token`、`access_token`、`id_token`
- 如果使用 `tee` 保存日志，日志中可能含敏感信息
- 分享结果文件前先脱敏
