# Windows 和 macOS 更新包发布

在本地发布机上使用项目虚拟环境，从仓库根目录运行命令。签名工具不会上传文件。

## 版本与构建

1. 在 `stockwidget/constants.py` 设置 `APP_VERSION`，标签使用 `v` 加相同版本号。正式版例如 `2.3`，开发版例如 `2.4-dev.1`、`2.4-beta.2`、`2.4-rc.1`。每次构建使用新版本号，不覆盖已发布的包。
2. 运行 Windows 与 macOS 构建工作流，确认架构、最低系统版本、更新助手和 Qt 检查通过。Windows ZIP 应包含 `StockWidget.files.json`。macOS 应用使用 `com.sbr0574.StockWidget`，DMG 内需有 `StockWidget.app`。
3. 在签名前核对构建提交、产物来源和测试结果。将同一版本的四个原始附件放到一个目录。以下示例使用 `dist/release`。

```text
StockWidget-Windows-x64.zip
StockWidget-Windows-arm64.zip
StockWidget-macOS-x64.dmg
StockWidget-macOS-arm64.dmg
```

## 签名与发布

```sh
python .github/scripts/sign-updates.py --directory dist/release
```

工具核对本机密钥与客户端公钥，生成 `update.json` 和 `update.json.sig`。发布时将这两个文件与上面四个包按原名一同上传到 GitHub 和 Gitee 的同一标签。两站应使用相同的六个文件。开发版在两站都勾选「预发布」。如果将纯数字版本标为预发布，签名和验收命令都要附加 `--prerelease`。

发布后分别校验两站内容。以下命令只读取公开附件，下载完成后删除临时副本，任何一站缺包、缺签名或校验错误都会返回失败。

```sh
python .github/scripts/sign-updates.py --verify-published
```

第一次发布带更新助手的版本时，旧版用户仍须手动安装。后续请在两种系统上用上一版发行包实际测试升级、保留用户文件及失败恢复。

## 密钥

- 本机私钥位于 `~/.stockwidget-signing/release.key`。限制为发布者本人可读写，另存一份加密离线备份。不要上传私钥、放入仓库、交给客户端或粘贴到工单中。
- 客户端只内置 `UPDATE_PUBLIC_KEY`。签名覆盖标签、预发布状态、文件名、字节数和 SHA-256。系统的代码签名与公证仍按各平台政策执行。
- 迁移发布机时恢复相同的私钥。仅在初始化独立项目时用 `python .github/scripts/sign-updates.py --generate-key` 生成新密钥，程序不会覆盖现有私钥。直接更换公钥会使已安装版本无法验证新发布的更新。
