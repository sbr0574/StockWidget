# Windows 和 macOS 更新包发布

## 自动打包与签名

1. 在 `stockwidget/constants.py` 设置 `APP_VERSION`，每次发布使用新版本号。正式版例如 `2.3`，开发版例如 `2.4-dev.1`、`2.4-beta.2`、`2.4-rc.1`。
2. 给已审核的提交推送同名版本标签，例如 `v2.3`。GitHub Actions 的 [Build and sign updates](workflows/build-release.yml) 会并行构建 Windows 和 macOS 的 x64、arm64 包。标签必须与 `v` 加 `APP_VERSION` 完全一致。
3. 四个包全部通过平台检查后，签名任务从同一次运行下载原始文件，核对私钥与客户端公钥，生成清单并用客户端逻辑验签、复核每个包的大小和 SHA-256。任一环节失败都不要发布。
4. 从成功运行的 **Artifacts** 下载下面六个原始文件。签名已完成，无须本地操作。

```text
StockWidget-Windows-x64.zip
StockWidget-Windows-arm64.zip
StockWidget-macOS-x64.dmg
StockWidget-macOS-arm64.dmg
update.json
update.json.sig
```

也可以在 Actions 里手动运行 **Build and sign updates**，选择 `main` 或 `dev`。版本号带 dev、alpha、beta、rc 时自动识别为预发布。如果要将纯数字版本作为预发布，手动运行时勾选预发布，发布时用这次运行的全部六个文件。单独运行 **Build Windows**、**Build macOS** 或手动选择普通功能分支时只构建，不调用签名任务。

## 发布与验收

工作流只生成构建产物。确认提交和测试结果后，将同一次运行的六个文件按原名上传到 GitHub 和 Gitee 的同一版本标签，不要解压、重新打包或修改清单。开发版在两站都勾选「预发布」。

发布后在发布提交的项目根目录使用虚拟环境执行以下命令。工具会分别从两站下载并校验全部附件，完成后删除临时副本，任何一站缺包、缺签名或校验错误都会返回失败。纯数字预发布版本需加 `--prerelease`。

```sh
python .github/scripts/sign-updates.py --verify-published
```

第一次发布带更新助手的版本时，旧版用户仍须手动安装。后续请在两种系统上用上一版发行包实际测试升级、保留用户文件及失败恢复。

## 签名密钥与本地备用方式

- 在 GitHub 仓库 **Settings → Environments → update-signing** 保存环境密钥 `STOCKWIDGET_UPDATE_PRIVATE_KEY`。值为原始 32 字节 Ed25519 私钥的单行 Base64 编码。仅签名步骤读取该值，构建任务不传递密钥。不要将密钥放进代码、日志、构建产物或客户端。
- 环境只允许 `main`、`dev` 分支和 `v*` 标签。应限制这些分支和标签的写入权限，并审核工作流、签名脚本及其导入的代码。能在允许的引用上修改工作流的人也能使用环境密钥。
- 本机保留 `~/.stockwidget-signing/release.key`，仅发布者本人可读写，另存一份加密离线备份。客户端只内置 `UPDATE_PUBLIC_KEY`。直接换密钥会导致已安装版本无法验证更新。项目签名与操作系统的代码签名、公证相互独立。
- 如果 Actions 不可用，将同一提交构建并核验的四个原始包放在 `dist/release`，在该提交的项目根目录运行以下命令。纯数字预发布版本需加 `--prerelease`。

```sh
python .github/scripts/sign-updates.py --directory dist/release
```
