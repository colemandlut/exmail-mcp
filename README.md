# exmail-mcp

腾讯企业邮箱（exmail）的本地 MCP 连接器，**DeepSeek Harness 和 Codex 都能用**，其他支持 MCP 的助手也可以手动接入。单文件，用 [uv](https://docs.astral.sh/uv/) 运行。

| 你用的是 | 看哪一节 |
| --- | --- |
| DeepSeek Harness | [安装（让 DeepSeek Harness 来做）](#安装让-deepseek-harness-来做) |
| Codex | [安装（让 Codex 来做）](#安装让-codex-来做) |
| 两个都用，或其他助手 | [手动安装](#手动安装) |

- 读信、搜信、存附件：全部只读，不会把邮件标成已读，不删除、不移动。
- 写信：只在**草稿箱**里操作，不能发送。可以新建草稿（带附件、作为回信并引用原文、自动加署名）、修改草稿（存入新的并删掉旧的）、列出和删除草稿。发送由本人在邮箱里完成。
- 草稿箱以外的文件夹只读：收件箱、已发送等处的邮件删不到、改不了。
- 密码：只存在系统的密码管理里（macOS 钥匙串 / Windows 凭据管理器），不写进任何文件。

## 安装（让 DeepSeek Harness 来做）

先在企业邮箱网页的「设置 → 账户 → 账户安全」里生成一个「客户端专用密码」并复制。然后在 DeepSeek Harness 里新建会话，把下面这段话发给它（邮箱地址换成自己的）：

```
请帮我安装 exmail 邮箱连接器，我的邮箱地址是：name@example.com

按顺序执行，这些命令需要联网并写入我的主目录，需要权限就向我申请：
1. 检查有没有 uv（运行 uv --version）。没有就安装：
   macOS：curl -LsSf https://astral.sh/uv/install.sh | sh
   Windows：powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   装完后如果找不到 uv 命令，用它的完整路径（macOS 一般是 ~/.local/bin/uv）。
2. 把 https://raw.githubusercontent.com/colemandlut/exmail-mcp/main/server.py
   下载到我主目录下的 exmail-mcp 文件夹里（没有就新建），文件名 server.py。
3. 运行：uv run --script <上一步的 server.py 完整路径> setup --app dsh --user <我的邮箱地址>
   这一步会在我的屏幕上弹出一个输入密码的窗口，由我自己输入。
   不要向我索要密码，也不要用别的方式设置密码。命令最长可能运行五分钟，请等它结束。
4. 把命令的输出原样告诉我。成功的话，提醒我完全退出 DeepSeek Harness 再重新打开。
不要做以上步骤之外的事。
```

Harness 中途会停下来等待审批（下载文件、运行安装命令），点「允许一次」。密码窗口弹出后粘贴密码。看到「安装完成」后完全退出 Harness 再打开，对它说「用 exmail 列出我的邮箱文件夹」，能说出数量就是连上了。

安装命令会把连接器写进 `~/.dsh/profiles/*/cordis.patch.yml`（改前自动备份）。已在 macOS 的 DeepSeek Harness 桌面版 0.3.0-rc.2 上实测；Windows 未实测。

注意：DeepSeek Harness 调用连接器的工具时不会逐次弹窗确认，新建、修改、删除草稿都是直接执行。连接器不能发送邮件，也删不到草稿箱以外的邮件；但草稿箱里的草稿（包括你自己手写的）它可以删。

署名：把署名写进 `~/.config/exmail-mcp/signature.txt`（纯文本），存草稿时会自动加在正文后面；没有这个文件就不加。

## 安装（让 Codex 来做）

把下面这段话发给 Codex，把邮箱地址换成自己的：

```text
请帮我安装 exmail 邮箱连接器，我的邮箱地址是：name@example.com

按顺序执行，这些命令需要联网并写入我的主目录，请申请权限后运行：
1. 检查有没有 uv（运行 uv --version）。没有就安装：
   macOS：curl -LsSf https://astral.sh/uv/install.sh | sh
   Windows：powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   装完后如果找不到 uv 命令，用它的完整路径（macOS 一般是 ~/.local/bin/uv）。
2. 把 https://raw.githubusercontent.com/colemandlut/exmail-mcp/main/server.py
   下载到我主目录下的 exmail-mcp 文件夹里（没有就新建），文件名 server.py。
3. 运行：uv run --script <上一步的 server.py 完整路径> setup --user <我的邮箱地址>
   这一步会在我的屏幕上弹出一个输入密码的窗口，由我自己输入。
   不要向我索要密码，也不要用别的方式设置密码。命令最长可能运行五分钟，请等它结束。
4. 把命令的输出原样告诉我。成功的话，提醒我完全退出 Codex 再重新打开。
不要做以上步骤之外的事。
```

安装前要先在企业邮箱网页里生成「客户端专用密码」，并确认 IMAP/SMTP 服务已开启。

Codex 里只读的工具（列文件夹、搜信、读信、缓存、列出草稿）自动放行，存草稿、删草稿、存附件每次都会弹窗让你确认。

## 手动安装

```bash
uv run --script server.py setup --user name@example.com
```

`setup` 会：弹窗让本人输入客户端专用密码 → 测试登录 → 写入助手的配置（先备份，只替换 exmail 自己的段落）→ 缓存最近三个月的邮件。可以重复运行；`--reset-password` 重新输入密码。

写哪个助手的配置由 `--app` 决定：

| 参数 | 写入 |
| --- | --- |
| `--app auto`（默认） | 电脑上装了哪个就写哪个，两个都装了就都写 |
| `--app dsh` | DeepSeek Harness：`~/.dsh/profiles/*/cordis.patch.yml` |
| `--app codex` | Codex：`~/.codex/config.toml` |
| `--app both` | 两个都写 |

其他支持 MCP 的助手：把启动命令配成 `uv run --quiet --script <server.py 完整路径>`，环境变量 `EXMAIL_USER` 设为邮箱地址；密码先用上面的 `setup` 存好。

## 工具

`list_folders` `search_emails` `read_email` `save_attachment` `sync_cache` `cache_status` `create_draft` `list_drafts` `delete_draft`

腾讯企业邮的 IMAP 服务器不支持按发件人、主题搜索，所以连接器把邮件头（和可选的正文）缓存到本机的 SQLite（`~/.cache/exmail-mcp/`）再搜。

## 常见问题

| 现象 | 原因和处理 |
| --- | --- |
| Harness 说没有 exmail 工具 | 装完没有完全退出重开。完全退出再打开；还不行就把安装那段话再发一次。 |
| 安装时提示找不到 DeepSeek Harness 的配置目录 | Harness 还没有启动并登录过。先打开它、登录、发一句话，再重新安装。 |
| 提示「找不到密码」 | 密码管理里没有对应项，或邮箱地址和安装时不一致。把安装那段话再发一次。 |
| 登录失败 | 用的是网页登录密码而不是客户端专用密码，或 IMAP 服务没开启，或管理员限制了客户端登录。 |
| 搜不到明明存在的邮件 | 那封信不在收件箱，或所在文件夹还没缓存。让它搜索所有文件夹，或先同步那个文件夹。 |
| 按正文搜不到 | 那个时间段的正文没有缓存。让它把收件箱从某个日期起的正文同步到缓存。 |
| 修改草稿时说找不到旧草稿 | 旧草稿已经发出、被删，或在网页上改过。让它直接新建一封。 |
| 很长的邮件被截断 | 单封正文最多读 2 万字。让它把附件存下来读，或只问其中某一部分。 |

更完整的图文教程：生成「客户端专用密码」的步骤是在企业邮箱网页的「设置 → 账户 → 账户安全」里点「生成新密码」，复制后在安装时弹出的窗口里粘贴。
