# 发版

[English](../RELEASING.md) | **简体中文**

便携版自己发布自己：推一个 tag，CI 会构建、签名，并发布压缩包和已安装副本用来检查的 `latest.json`。

## 出一个版本

四件事一起动。漏一件，构建要么直接失败，要么发布出不该发布的东西。

**1. 版本号，三个文件。** 三者不一致时 `tauri build` 会拒绝运行，所以版本不匹配会让构建失败，而不是发布一个自相矛盾的东西。

| 文件 | 字段 |
|---|---|
| `package.json` | `version` |
| `src-tauri/Cargo.toml` | `[package] version` |
| `src-tauri/tauri.conf.json` | `version` |

`Cargo.lock` 也记录包自身的版本，所以 `Cargo.toml` 一改它就过时。任何 cargo 命令都会重写它——提交前跑一条，不要手工改。

**2. 三份更新日志各加一节** — `CHANGELOG.md`、`docs/CHANGELOG.zh-CN.md`、`docs/CHANGELOG.ja.md`。任何一份缺了这一节，构建都会拒绝运行，这是有意的：一个无话可说的版本比不发更糟，一份悄悄落后的翻译比没有更糟。

这些节会变成发布页（三份，各带一个标题）和应用提示更新时展示的说明。应用按自己的 locale 从构建写进 `latest.json` 的 `notesLocales` 映射里读说明——旁边的 `notes` 保持英文，供其他 updater 客户端使用，也作为早于该映射的版本的兜底。

写给被请求安装它的人看，而不是写给写代码的人看。

**3. 提交、打 tag、推送。**

```bash
git add package.json src-tauri/Cargo.toml src-tauri/Cargo.lock src-tauri/tauri.conf.json CHANGELOG.md docs/CHANGELOG*.md
git commit -m "chore: release 0.1.2"
git tag v0.1.2
git push origin main && git push origin v0.1.2
```

**tag 必须和 `tauri.conf.json` 一致。** CI 从那个文件取版本，而不是从 tag。一个 `v0.1.3` 的 tag 配上一份仍写着 `0.1.2` 的构建，会继续覆盖**已有的** `v0.1.2` 发布并替换它的产物。

**CI 构建的是该 tag 上的工作流，而不是 `main` 上的。** 所以对发布工作流的改动只会在**下一个**版本生效。v0.1.1 的 tag 是在更新日志和翻译 README 接入压缩包之前打的，这个坑就是这么发现的——发布缺了工作流本该加进去的东西时，检查 tag，而不是 `main`。

## 压缩包里带什么

`SheetLens.exe`、`portable.sheetlens` 标记文件、`update-manifest.json`——以及**三份 README 和全部三份更新日志**（英文版放在可执行文件旁，翻译版放在 `docs/` 下），让这个文件夹在没有网络时也能自我说明。如果某个版本缺了它们，说明构建它的工作流早于这些文件。

## 发布需要、但不在仓库里的东西

签名密钥的私有半部分，作为仓库 secret `TAURI_SIGNING_PRIVATE_KEY`。没有它签名步骤会失败，什么都不会发布。密钥对也放在 `signing/` 里，该目录被忽略——那份是备份，不是 CI 读的那份。**弄丢它，所有已安装副本的更新就都结束了。**

工作流需要 `contents: write`，且仓库的 Actions 默认权限必须允许。那个默认值曾经是 `read`，导致每次发布都在最后一步失败，尽管工作流在自己的 `permissions:` 块里申请了 write——2026-10-11 改成了 `write`。这是仓库设置，不是文件，所以 checkout 里没有任何东西记录它：

```bash
gh api repos/wangjianguo0405/sheet-lens/actions/permissions/workflow \
  -X PUT -f default_workflow_permissions=write
```

现在这个默认值会给**任何**没有自己声明 `permissions:` 的工作流写权限，所以新工作流应该声明它实际需要的权限，而不是继承这个。

## 发布失败时

下面每一条都发生过一次，而报错信息不会点出原因：

| 看到什么 | 实际是什么 |
|---|---|
| `Repository secret TAURI_SIGNING_PRIVATE_KEY is not set.` | 签名 secret 缺失或被轮换 |
| 创建时 `HTTP 403: Resource not accessible by integration`，然后 `release not found` | token 回来时是只读的——见上面的仓库设置 |
| 同一个创建操作从 `main` 手动跑能过、在 tag 上却失败 | tag 指向的提交与默认分支的 `.github/workflows` 不一致，GitHub 因此不给 token workflows 权限，发布调用随之被拒。把 tag 指到 workflow 与 `main` 一致的提交（`git tag -d`、`git push origin :refs/tags/<tag>`、重新打 tag、再推送）——构建本身没问题，只是发布这一步被拒 |
| `CHANGELOG.<xx>.md has no '## [x.y.z]' section` | 某份更新日志缺了正在发布的版本 |
| 旧版本下的产物变了 | tag 和 `tauri.conf.json` 不一致——见上面 |

## 版本号变更不碰什么

- `.github/workflows/release.yml`——它从 `tauri.conf.json` 读版本，并据此推导 tag、产物名和 `latest.json`。
- updater 配置、公钥、标记文件。都与版本无关。
- `latest.json`、`.sig`、zip——每次发布时生成。

## 发布之后

已安装的便携版**启动时检查一次**——不轮询。所以正在运行的副本不会注意到新版本，直到它重启，或打开更新对话框（打开会重新检查）。

应用更新需要两个版本：装一个，发布下一个，然后再更新。注意更新界面属于**正在运行**的构建，而不是下载下来的那个——一个在 UI 改动之前发布的构建，在从它自己更新走的时候不会显示那个改动。
