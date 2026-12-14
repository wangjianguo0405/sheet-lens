# AGENTS.md

[English](../AGENTS.md) | **简体中文**

## 项目

**SheetLens** — 本地优先的 Excel 查看器（Tauri 2 + React 19 + Tailwind）。

- 打开工作簿后，展示 Excel 实际的渲染结果（单元格、合并、边框、填充、字体、打印区域、浮在单元格之上的形状和图片）。
- 渲染由自研网格渲染器负责，而不是现成的电子表格库；布局直接读工作簿 XML。
- 支持 `xlsx`、`xlsm`、`xls`、`xlsb`、`ods`；老格式没有 zip 结构，所以回退到普通默认样式。

## 命令

```bash
pnpm install
pnpm dev                 # Vite 开发，热重载
pnpm build               # tsc + vite build
pnpm tauri dev           # Tauri 开发（热重载）
pnpm tauri:dev           # Tauri 开发，用独立标识符，可与已打开的 SheetLens 并存
pnpm tauri build --no-bundle  # 便携 exe，输出到 src-tauri/target/release
```

## 格式与检查

```bash
pnpm fmt         # prettier + cargo fmt，两边都写回
pnpm lint        # eslint
pnpm lint:fix    # eslint --fix
pnpm fmt:check   # 三项全查：prettier、cargo fmt、eslint（CI 用的是这一条）
```

- 前端格式：prettier，规则在 `.prettierrc.json`（100 列、双引号、分号、尾逗号）。
- Rust 格式：rustfmt，规则在 `src-tauri/rustfmt.toml`（`max_width = 120`）。
- 检查：eslint，规则在 `eslint.config.js`。开的是 `rules-of-hooks`、`exhaustive-deps`、`no-misused-promises`、`no-floating-promises`、`no-unsafe-*`；关掉的是 React Compiler 那一组（`refs`、`set-state-in-effect`、`immutability` 等）——这个画布网格本来就靠 ref 和命令式绘制，那组规则描述的编码风格本 app 不走。
- `release.yml` 在编译前跑这几项，不过就不打包。

## 测试

```bash
cd src-tauri && cargo test
```

## 技术栈

- Tauri 2（Rust，后端）
- React 19 + Tailwind（前端）
- pnpm 11.7.0，Node >= 22
- TypeScript 严格模式

## 目录结构

- `src/App.tsx` — 窗口外壳，编排标签、工具栏、功能区与各面板；前端入口是 `src/main.tsx`
- `src/components/` — 界面部件，按装配方分五组：`grid/`（网格本体与浮层，CanvasGrid 装配）、`app/`（窗口外壳）、`sidebar/`（左侧栏）、`dialogs/`（对话框）、`shared/`（横切小件）；`ui/` 是 shadcn 基础件
- `src/hooks/` — 状态与交互，按装配方分两组：`grid/`（CanvasGrid 拆出的交互钩子与 `gridShared`）和 `app/`（窗口级：工作簿、面板、撤销、快捷键），两组之间没有依赖
- `src/lib/` — 不依赖 React 的逻辑，按依赖方向分五层：`data/`（后端桥与文件访问）→ `core/`（几何与坐标）→ `model/`（工作表与会话模型）→ `render/`（绘制）→ `ui/`（界面小工具）；只允许上层导入下层
- `src/locales/` — 三份界面文案（en / zh-CN / ja）
- `src-tauri/src/` — Rust 后端：`excel/` 读值，`layout/`、`cond/`、`drawing/` 直接读 XML，`numfmt/`、`formula/` 渲染与公式，`lib.rs` + `commands.rs`/`state.rs`/`windows.rs` 注册命令与窗口

逐目录、逐文件的说明见 [`architecture.md`](architecture.md)；构建、测试与 Excel 还原度验证见 [`../DEVELOPMENT.md`](../DEVELOPMENT.md)；发版流程见 [`../RELEASING.md`](../RELEASING.md)。

## 约定

- 保持现有项目约定。
- 文件名按目录定：`components/` 下一律 PascalCase（`components/ui/` 的 shadcn 文件保持 kebab-case）；`hooks/` 一律 `useXxx.ts`（共享类型 `gridShared.ts`）；`lib/` 一律 camelCase。
- 文件变更较少、集中处理。
- 非必要不引入新依赖。
- 界面文案三份同时加、键名相同（`src/locales/en.json`、`zh-CN.json`、`ja.json`）；界面上有语言切换，默认跟随系统，选择会记住。
- 右键菜单顺序固定，所有菜单共用一份（参照 Windows 资源管理器）；新加项按类别插入，菜单里没有的类别跳过：
  1. 打开 / 在新窗口打开 / 重新加载 / 打开方式——条目自己的动作
  2. 展开 / 折叠——树形列表收起或铺开，目录行有整块；文件行有「折叠该目录」，收起它所在的文件夹
  3. 复制——子菜单固定「文件名 → 绝对路径 → 相对路径」，目录没有文件名
  4. 打开文件位置 / 在资源管理器中打开——告诉你它在哪
  5. 固定 / 重命名——整理类
  6. 删除 / 关闭——破坏性动作，永远最后，前面加分隔线

## 标准对照

清单在 `dev-harness/ooxml-inventory.md`，分两轴：字段（标准定义、文件在用、代码没读）和画法（Excel 怎么画）。它记录的是本机语料与标准文档的对照，含真实文档信息，按约定不入库（`dev-harness/` 在 gitignore 里），新克隆的仓库里没有这份文件。

- 新字段落地前，先写清它和哪些既有功能共用同一块 XML 或同一块画面区域，并为组合造一张夹具（例：`<row hidden>` × `autoFilter`）。
- 准绳是 Excel 自己：COM 读数、`CopyPicture`、`ExportAsFixedFormat` 导出的 PDF。`dump_web_fixture` 只覆盖解析层，前端绘制的改动要回到真实文档的页面上量。
- 修完用户报的 bug 必须回填清单：哪一条本该覆盖、为什么没覆盖、清单改了什么。只改代码不改清单不算完。
