# 发布与更新包说明

## 自动打包、签名与发布 Release

1. 在 `stockwidget/constants.py` 同时设置 `APP_VERSION` 和 `APP_PRERELEASE`。每次发布使用新的纯数字版本号（如 `2.3` 或 `2.3.1`，支持 1–4 段 `0–65535` 整数）。预发布设为 `True`，正式版设为 `False`，布尔值不加引号。签名清单的 `preview` 和 GitHub Release 的 **Pre-release** 标记都取自该提交的 `APP_PRERELEASE`。
2. 在仓库根目录 `CHANGELOG.md` 中完善对应的 `## <APP_VERSION>` 章节，只包含面向用户的 `### 新增`、`### 优化`、`### 修复` 内容（不得包含 `<details>` 开发验证段落）。
3. 给已审核的提交推送同名版本标签，例如 `v2.3`。GitHub Actions 的 [Build and sign updates](workflows/build-release.yml) 会并行构建 Windows、macOS、Linux（均为 x64 与 arm64），要求标签与 `v` 加 `APP_VERSION` 完全一致：
   - 四个 Windows / macOS 包全部通过平台检查后，签名任务从同一次运行下载原始文件，核对私钥与客户端公钥，生成清单并用客户端逻辑验签、复核每个包的大小和 SHA-256。
   - 三平台构建与签名均成功后，发布任务会调用 `.github/scripts/extract-changelog.py` 自动从 `CHANGELOG.md` 提取当前版本更新日志。确认下列 12 个产物齐全、清单标签与发布类型均与配置一致后，工作流会创建或更新对应的 GitHub Release。

```text
StockWidget-Windows-x64.zip
StockWidget-Windows-arm64.zip
StockWidget-macOS-x64.dmg
StockWidget-macOS-arm64.dmg
StockWidget-Linux-x64.zip
StockWidget-Linux-arm64.zip
StockWidget-Linux-x64.deb
StockWidget-Linux-arm64.deb
StockWidget-Linux-x64.rpm
StockWidget-Linux-arm64.rpm
update.json
update.json.sig
```

只有推送版本标签才会自动发布。无需预先创建 Release。请勿在发布后单独更改预发布标记，否则客户端会拒绝与签名清单不一致的更新。转为正式版时请使用新版本号并将 `APP_PRERELEASE` 设为 `False`。

工作流进入默认分支后，也可以在 Actions 里手动运行 **Build and sign updates**，选择 `main` 或 `dev` 按所选提交的配置构建并签名。单独运行 **Build Windows**、**Build macOS**、**Build Linux** 或手动选择普通功能分支时只构建。

## Gitee 同步与发布验收

自动发布完成后，将同一次运行的附件按原名同步上传到 Gitee 同一版本标签。不要解压、重新打包或修改清单。Gitee 的「预发布」勾选状态须与 GitHub 一致。

发布后在发布提交的项目根目录使用虚拟环境执行以下命令。工具按当前提交的版本号和发布类型分别从 GitHub 与 Gitee 下载并校验全部四个 Windows/macOS 更新包和清单，完成后删除临时副本，任何一站缺包、缺签名或校验错误都会返回失败。

```sh
python .github/scripts/sign-updates.py --verify-published
```

第一次发布带更新助手的版本时，旧版用户仍须手动安装。后续请在两种系统上用上一版发行包实际测试升级、保留用户文件及失败恢复。

## 签名密钥与本地备用方式

- 在 GitHub 仓库 **Settings → Environments → update-signing** 保存环境密钥 `STOCKWIDGET_UPDATE_PRIVATE_KEY`。值为原始 32 字节 Ed25519 私钥的单行 Base64 编码。仅签名步骤读取该值，构建与发布任务均不接触密钥。不要将密钥放进代码、日志、构建产物或客户端。
- 环境只允许 `main`、`dev` 分支和 `v*` 标签。应限制这些分支和标签的写入权限，并审核工作流、签名脚本及其导入的代码。能在允许的引用上修改工作流的人也能使用环境密钥。
- 本机保留 `~/.stockwidget-signing/release.key`，仅发布者本人可读写，另存一份加密离线备份。客户端只内置 `UPDATE_PUBLIC_KEY`。直接换密钥会导致已安装版本无法验证更新。项目签名与操作系统的代码签名、公证相互独立。
- 如果 Actions 不可用，将同一提交构建并核验的四个原始包放在 `dist/release`，在该提交的项目根目录运行以下命令。本地签名也读取 `APP_PRERELEASE`。

```sh
python .github/scripts/sign-updates.py --directory dist/release
```
