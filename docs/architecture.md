# 架构与目录结构

SheetLens 是一个 Tauri 2 应用：工作簿的解析全部在 Rust 端，前端（React）只负责显示与交互。文件永远只读，数据单向流入前端；读者加的格式、标记、隐藏等只活在会话里。

## 顶层

```
SheetLens/
├── src/                              # 前端源码
├── src-tauri/                        # Rust 后端与 Tauri 配置
├── public/                           # 静态资源：preset-shapes.json（ECMA-376 预设几何表）、icon.png（窗口图标）
├── samples/                          # 功能覆盖样本：每种已实现能力都有一块样例，供开发与测试使用
├── docs/
│   ├── architecture.md               # 本文件
│   ├── README.zh-CN.md / README.ja.md        # 用户说明译文（英文在根目录）
│   └── CHANGELOG.zh-CN.md / CHANGELOG.ja.md  # 更新日志译文（英文在根目录）
├── .github/workflows/release.yml     # 打 v* tag 后构建、签名、发布便携版
├── index.html                        # 主窗口入口页
├── ghost.html                        # 拖拽工作簿标签时浮在指针下的幽灵窗口，Vite 的第二个入口
├── package.json / pnpm-lock.yaml     # 依赖（版本钉死）与锁定
├── components.json                   # shadcn 配置（lucide 图标、@/ 别名）
├── vite.config.ts                    # Vite 配置：@ 别名、主窗口与幽灵窗口双入口
├── tsconfig.json / tsconfig.node.json
├── eslint.config.js / .prettierrc.json / .prettierignore   # 检查与格式化配置
├── .npmrc                            # pnpm 配置
├── AGENTS.md                         # 项目约定（编码代理与开发者从这里入手）
├── README.md                         # 用户说明（英文）
├── CHANGELOG.md                      # 更新日志（英文，发版时取当前版本一节）
└── RELEASING.md                      # 发版步骤
```

## src/ — 前端

`components/` 按装配方与复用范围分组，依赖方向 `app → grid / sidebar / dialogs → shared → ui`；`hooks/` 按组合它们的组件分两组，两组之间没有依赖；`lib/` 分五层，只允许上层导入下层。

```
src/
├── main.tsx                          # 挂载 React；初始化 i18n；向后端告知界面语言与短日期格式
├── App.tsx                           # 窗口外壳：工作簿标签、工具栏、功能区、各面板与对话框的编排，窗口级事件与快捷键
├── ghost.ts                          # 幽灵窗口的脚本：画出被拖动标签的名字
├── index.css                         # Tailwind 4 入口与主题 token；画布颜色也从这里解析
├── i18next.d.ts / vite-env.d.ts      # 类型声明
├── components/                       # 界面部件
│   ├── grid/                         # 网格本体与浮层（由 CanvasGrid 装配）
│   │   ├── CanvasGrid.tsx            # 画布网格本体：组装各网格 hook，负责绘制与浮层的渲染
│   │   ├── CanvasGridProps.ts        # 画布网格的 props 与右键菜单目标、输入提示类型
│   │   ├── SheetTabSplitBar.tsx      # 与 sheet 标签行同高的拆分滚动条
│   │   ├── CellEditor.tsx            # 可选中复制单元格文本的浮层（只读，不写回）
│   │   ├── FilterButton.tsx          # 列头筛选按钮与值列表
│   │   ├── GridContextMenu.tsx       # 网格右键菜单（行/列头与单元格）
│   │   ├── NoteTip.tsx               # 批注框与指向单元格的引线
│   │   ├── ShapeLayer.tsx            # 浮在单元格之上的形状与图片层
│   │   ├── SplitGrips.tsx            # 拆分线的拖动把手
│   │   ├── ValueList.tsx             # 数据验证的候选值下拉
│   │   ├── ShapeArrows.tsx           # 形状箭头的 marker 与几何
│   │   ├── ShapeText.tsx             # 形状内文本的布局
│   │   ├── ShapeDebug.tsx            # 形状层的隐藏调试面板与 ShapeDebugFacts
│   │   ├── ShapeLayerGeometry.ts     # 形状绘制的 id、虚线、描边与内缩算术
│   │   ├── ShapeLayerMedia.ts        # 形状图片的读取与缓存
│   │   └── GridDebugFacts.ts         # 网格调试读数的组装
│   ├── app/                          # 窗口外壳（由 App 装配）
│   │   ├── AppControls.ts            # 功能区/状态栏共用的控制组：StyleControls、UndoControls、ViewSwitches、ViewZoomControls
│   │   ├── FileTabs.tsx              # 顶部工作簿标签条：切换、拖动排序、撕出为新窗口、右键菜单
│   │   ├── FormulaBar.tsx            # 名称框与公式/值栏
│   │   ├── Ribbon.tsx                # 功能区外壳：tab 条、折叠、自适应 fit、挂载小工具条
│   │   ├── RibbonHome.tsx            # Home tab：剪贴板、字体、对齐、数字、样式、单元格、编辑
│   │   ├── RibbonInsert.tsx          # Insert tab：表格、插图、图表、文本等占位命令
│   │   ├── RibbonDraw.tsx            # Draw tab：笔、套索与墨迹占位命令
│   │   ├── RibbonPageLayout.tsx      # Page Layout tab：缩放到合适与 sheet 选项
│   │   ├── RibbonFormulas.tsx        # Formulas tab：函数库、名称、公式审核占位命令
│   │   ├── RibbonData.tsx            # Data tab：筛选开关与大纲分组命令
│   │   ├── RibbonReview.tsx          # Review tab：校对、批注、保护、语言占位命令
│   │   ├── RibbonView.tsx            # View tab：视图、显示开关、缩放、窗口
│   │   ├── SearchPanel.tsx           # 工作簿搜索面板
│   │   ├── SheetScrollBar.tsx        # sheet 标签行末尾的水平滚动条
│   │   ├── SheetTabs.tsx             # 网格下方的 sheet 标签条
│   │   ├── StatusBar.tsx             # 状态栏：选择尺寸、筛选计数、缩放控件等
│   │   ├── Toolbar.tsx               # 顶部工具栏：打开、最近文件、语言、撤销/重做、更新
│   │   ├── Welcome.tsx               # 起始页：状态编排、文件夹浏览与视图分发
│   │   ├── WelcomeSidebar.tsx        # 起始页左栏：最近/固定列表、文件夹树、折叠成图标条
│   │   ├── WelcomeToolbar.tsx        # 起始页顶部：搜索、打开、格式标签、计数与视图菜单
│   │   ├── WelcomeCrumbs.tsx         # 起始页的返回/前进/上级按钮与面包屑
│   │   ├── WelcomeViews.tsx          # 起始页的详情/列表/磁贴三种视图容器
│   │   ├── WelcomeFileRow.tsx        # 详情视图的一行、列头与文件图标（含两种右键菜单）
│   │   ├── MiniToolbar.tsx           # 单元格右键的浮动格式工具栏
│   │   ├── RibbonParts.tsx           # 功能区的小部件：分组、开关、字号、字体、颜色
│   │   ├── SheetTab.tsx              # 单个 sheet 标签与名称浮层
│   │   ├── SheetTabsMenus.tsx        # sheet 列表与标签颜色菜单
│   │   ├── SheetTabsShared.ts        # 标签条的常量、拖动状态与颜色算术
│   │   ├── FileTabItem.tsx           # 单个工作簿标签与其右键菜单
│   │   ├── OpenFilesList.tsx         # 标签条末端的打开文件列表
│   │   └── FileTabsShared.ts         # 标签条的常量与中键关闭
│   ├── sidebar/                      # 左侧栏
│   │   ├── FileTree.tsx              # 读者自己的文件夹树侧栏
│   │   ├── SheetSidebar.tsx          # 左侧边栏容器，在 sheet 列表与批注列表之间切换
│   │   ├── SheetList.tsx             # 左侧 sheet 列表（含固定、隐藏、颜色）
│   │   ├── NoteList.tsx              # sheet 批注列表侧栏
│   │   ├── FileTreeModel.ts          # 树的节点类型与路径纯函数
│   │   ├── FileTreeMenus.tsx         # 文件/文件夹的右键菜单
│   │   └── FileTreeRows.tsx          # 树的文件夹行、文件行与搜索结果行
│   ├── dialogs/                      # 对话框
│   │   ├── AppDialogs.tsx            # Go To、取消隐藏、更新三个对话框的统一挂载点
│   │   ├── GoToDialog.tsx            # Go To 对话框
│   │   ├── UnhideDialog.tsx          # 取消隐藏 sheet 的对话框
│   │   └── UpdateDialog.tsx          # 更新提示与下载进度
│   ├── shared/                       # 横切小件
│   │   ├── Accelerated.tsx           # 菜单助记符：非表示(&H) 的下划线渲染与按键匹配
│   │   ├── ColorPalette.tsx          # 颜色菜单内容：标准色、主题色、最近使用
│   │   └── Hint.tsx                  # 统一悬停提示，替代 title
│   └── ui/                           # shadcn/Radix 基础件（按钮、菜单、对话框、滚动区等），保持原样
├── hooks/                            # 状态与交互
│   ├── grid/                         # 网格交互（由 CanvasGrid 组合）
│   │   ├── useCellBlocks.ts          # 按块异步读取单元格并缓存，滚动时按需加载
│   │   ├── useGridClipboard.ts       # 复制为文本与 HTML；Alt+; 只取可见单元格
│   │   ├── useGridDebugReadout.ts    # 隐藏调试面板（Ctrl+Shift+D）的绘制耗时与读数
│   │   ├── useGridEditing.ts         # 单元格文本浮层与验证列表的展开、定位与选中
│   │   ├── useGridFilters.ts         # 列筛选的应用，以及按 sheet 恢复筛选
│   │   ├── useGridHover.ts           # 指针悬停：批注框优先，其次是被截断文本的提示；批注框在指针跨到相邻格时保持打开
│   │   ├── useGridKeys.ts            # 键盘导航、选择扩展、Ctrl+End 等 Excel 按键
│   │   ├── useGridMenu.ts            # 右键菜单目标与当前格的批注、验证规则、文本派生
│   │   ├── useGridPaint.ts           # 调度数据层与选择层的绘制帧，接绘制耗时统计
│   │   ├── useGridPointer.ts         # 指针交互：选择、拖选、行列尺寸调整
│   │   ├── useGridScroll.ts          # 滚动位置、缩放落点，按 sheet 记住视图
│   │   ├── useGridSizing.ts          # 双击边界时按文本测量自适应列宽与行高
│   │   ├── useGridWheel.ts           # 滚轮滚动与 Ctrl+滚轮缩放（含拆分窗格）
│   │   ├── useSheetLayout.ts         # 由 sheet 布局与会话状态构建几何 Metrics 和大纲
│   │   ├── useSheetSession.ts        # 切 sheet 或重开时存取会话视图状态
│   │   ├── useSplitBars.ts           # 拆分窗格的分隔条与各窗格的同步滚动
│   │   └── gridShared.ts             # 各钩子共用的分组类型：ViewportRefs、GridMetrics、SheetLookups、HiddenLines、GridPaintRefs 等（SheetRef 定义在 lib/data/excel.ts）
│   └── app/                          # 窗口级（由 App 组合）
│       ├── useWorkbooks.ts           # 打开/关闭工作簿，最近、固定、缺失文件列表，拖入与启动参数
│       ├── useHomeEntries.ts         # 起始页：目录读取、大小/日期读数与行过滤
│       ├── useHomeColumns.ts         # 起始页表格的列宽拖拽与持久化
│       ├── useSheets.ts              # sheet 的切换、隐藏/取消隐藏、成组
│       ├── useSessionEdits.ts        # 功能区的会话编辑动作：格式、标记、文字颜色、标签颜色、冻结、拆分、大纲、筛选
│       ├── useUndo.ts                # 会话状态的撤销与重做
│       ├── useGridNavigation.ts      # 搜索命中、Go To、名称框的跳转
│       ├── useGridReports.ts         # 网格向外的读数汇总：当前格、样式、冻结、筛选、可见范围
│       ├── usePanels.ts              # 各面板的显示/宽度及持久化
│       ├── useSearchPanel.ts         # 搜索面板自身状态
│       ├── useShortcuts.ts           # 全局快捷键分发
│       └── useUpdateCheck.ts         # 启动后静默检查更新，此后每 4 小时一次
├── lib/                              # 不依赖 React 的逻辑：只允许上层导入下层（data → core → model → render → ui）
│   ├── data/                         # 后端桥与文件访问
│   │   ├── excel.ts                  # 后端命令的类型与封装：SheetRef/Block/FilterQuery、打开工作簿、读单元格/布局、搜索、筛选、当前区域
│   │   ├── fonts.ts                  # 系统字体列表（list_fonts）
│   │   ├── update.ts                 # 更新检查、下载、安装的前端封装
│   │   ├── recent.ts                 # 最近打开、固定与缺失的文件列表
│   │   └── fileTree.ts               # 文件夹树：根目录、展开状态与显示开关的持久化
│   ├── core/                         # 纯值、几何与坐标
│   │   ├── geometry.ts               # 值对象：Point、Rect、Size、ScrollPos
│   │   ├── gridMetrics.ts            # 列宽行高、偏移数组、像素与行列互转、命中测试
│   │   ├── gridSplit.ts              # 冻结带（Freeze）与拆分窗口模型：四个窗格、分隔条、各带独立滚动
│   │   ├── column.ts                 # 列字母与 A1 引用（G408、$G$408、Sheet1!G408）
│   │   └── viewMode.ts               # 普通视图与分页预览的判断
│   ├── model/                        # 工作表与会话模型
│   │   ├── selection.ts              # 选择模型：单元格、整行整列、矩形、多区域；锚点与移动端
│   │   ├── formats.ts                # 功能区叠加的格式（会话内，不写回）与字符级颜色范围（CharRange）
│   │   ├── marks.ts                  # 评审标记（会话内的单元格底色）
│   │   ├── sheetView.ts              # 单个 sheet 的会话视图状态（滚动、筛选、缩放、尺寸、隐藏、形状偏移）
│   │   ├── outline.ts                # 大纲分组：文件自带的分级与会话内的增删合成
│   │   ├── pagination.ts             # 按纸张、页边距与缩放计算分页位置
│   │   ├── tabs.ts                   # 打开的工作簿标签类型，含贴在标签上的会话状态
│   │   ├── sheetPins.ts              # 固定的 sheet，按工作簿记录
│   │   ├── sheetPanels.ts            # sheet 列表与标签条各自的开关（跨会话记忆）
│   │   ├── palette.ts                # 调色板、最近颜色与工作簿主题色
│   │   ├── presetShapes.ts           # OOXML 预设几何求值（读 public/preset-shapes.json）
│   │   ├── validationList.ts         # 解析数据验证的候选值（内联或区域引用）
│   │   └── fontColor.ts              # 字体颜色按钮的当前色（跨会话记忆）
│   ├── render/                       # 把视图变成像素
│   │   ├── gridView.ts               # 把数据、选择与会话状态组成绘制用的视图模型（GridView）
│   │   ├── canvasPaint.ts            # 两段式纯绘制函数：paintBase（数据层）与 paintOverlay（选择层）
│   │   ├── canvasText.ts             # 文本测量、断行、省略号，带缓存
│   │   ├── canvasTheme.ts            # 从 CSS token 解析画布颜色（含 oklch()）
│   │   ├── condIcons.ts              # 条件格式图标集的矢量画法
│   │   ├── shapePatterns.ts          # DrawingML 的 54 种填充图案
│   │   ├── paintTimings.ts           # 绘制耗时的滚动窗口统计
│   │   ├── canvasPatterns.ts         # Excel 的 18 种填充图案与图案画笔
│   │   ├── canvasTextPaint.ts        # 单元格文本、装饰线与旋转文本的绘制
│   │   ├── canvasPaging.ts           # 打印区域、分页符与页码的绘制
│   │   └── paintPrimitives.ts        # 填充、线条、颜色与原点的绘制原语
│   └── ui/                           # 界面小工具
│       ├── clipboard.ts              # 写系统剪贴板（含无权限时的回退）
│       ├── copyHtml.ts               # 复制为 HTML，粘回 Excel 时保留字体、填充、边框与合并
│       ├── i18n.ts                   # i18next 初始化与语言记忆
│       ├── zoom.ts                   # 缩放范围与步进
│       ├── focusCell.ts              # 焦点单元格的行列高亮设置
│       ├── debugPanels.ts            # Ctrl+Shift+D 的调试读数开关（仅开发构建）
│       └── utils.ts                  # cn 的出口
└── locales/                          # 界面文案；en / zh-CN / ja 三份键名必须一致
    ├── en.json
    ├── zh-CN.json
    └── ja.json
```

## src-tauri/ — Rust 后端

每个大模块是 `foo.rs`（模块根：文档、共享导入、常量、`mod` 声明、`pub use` 重导出）加 `foo/`（实现），`foo/tests.rs` 是该模块的单元测试；`src/tests.rs` 是跨模块测试。

```
src-tauri/
├── src/
│   ├── main.rs                       # 入口，调用 sheet_lens_lib::run()
│   ├── lib.rs                        # 应用装配：模块声明与重导出
│   ├── state.rs                      # 共享状态：打开中的工作簿、启动文件、窗口与文件、拖拽幽灵
│   ├── commands.rs                   # Tauri 命令与 run：工作簿、单元格、搜索、筛选、文件树、媒体
│   ├── windows.rs                    # 多窗口与撕标签、单实例、幽灵窗口的窗口侧
│   ├── fonts.rs                      # 用 GDI 枚举本机已安装的字体家族
│   ├── update.rs                     # 便携自更新：校验归档并在磁盘上替换 exe
│   ├── tests.rs                      # 跨模块测试
│   ├── excel.rs                      # 模块根：共享导入、常量与重导出
│   ├── excel/                        # calamine 读值与工作簿内存态
│   │   ├── model.rs                  # 类型
│   │   ├── read.rs                   # 读取与求值上下文
│   │   ├── filter.rs                 # 筛选匹配
│   │   └── tests.rs
│   ├── layout.rs                     # 模块根：共享导入、常量与重导出
│   ├── layout/                       # 直接解 zip 读 XML
│   │   ├── model.rs                  # 布局与样式模型
│   │   ├── style.rs                  # 样式与颜色解析
│   │   ├── sheet.rs                  # sheet 解析
│   │   ├── workbook.rs               # 工作簿级查询
│   │   ├── notes.rs                  # 批注
│   │   ├── drawing_link.rs           # sheet 与 drawing 的关联
│   │   ├── strings.rs                # 共享字符串表
│   │   └── tests.rs
│   ├── cond.rs                       # 模块根：共享导入、常量与重导出
│   ├── cond/                         # 条件格式
│   │   ├── model.rs                  # 规则模型
│   │   ├── parse.rs                  # 解析
│   │   ├── apply.rs                  # 求值与应用
│   │   └── tests.rs
│   ├── drawing.rs                    # 模块根：共享导入、常量与重导出
│   ├── drawing/                      # 形状与图片
│   │   ├── model.rs                  # 形状模型
│   │   ├── geometry.rs               # 锚点几何
│   │   ├── parse.rs                  # XML 解析
│   │   └── tests.rs
│   ├── formula.rs                    # 模块根：共享导入、常量与重导出
│   ├── formula/                      # 公式
│   │   ├── parse.rs                  # 分词与语法树
│   │   ├── functions.rs              # 内置函数表
│   │   └── tests.rs
│   ├── numfmt.rs                     # 模块根：共享导入、常量与重导出
│   └── numfmt/                       # 按格式码渲染
│       ├── date.rs                   # 日期
│       ├── number.rs                 # 数字
│       └── tests.rs
├── Cargo.toml / Cargo.lock           # 依赖（版本全部钉死）与 release profile
├── build.rs                          # tauri-build
├── tauri.conf.json                   # 窗口、打包、更新端点与公钥；版本号之一
├── rustfmt.toml                      # Rust 格式化规则
├── capabilities/default.json         # 各窗口的 Tauri 权限
├── icons/                            # 打包用的应用图标
└── gen/schemas/                      # Tauri 生成的 schema，不手改（gitignore）
```

## 数据流

1. 前端 `openWorkbook` 调后端解析，拿回 `WorkbookInfo`。
2. 切到某个 sheet：读 `sheetLayout`（布局、样式、合并、筛选），单元格值按块经 `getCells` 取回。
3. 前端把数据、选择与会话状态组装成视图模型，由 canvas 绘制；形状、批注、选择把手等浮层由 React 层画。
4. 读者加的格式、标记、隐藏、缩放、滚动位置只存在于前端会话（内存或 localStorage），关闭标签即忘；工作簿文件从不写回。

## 类型归位

类型跟着数据流走：谁产生这个数据，类型就定义在谁那里，消费者只导入。用的人多不等于归公共所有——判断归属看语义，不看用量。

| 数据是什么 | 家 | 谁产生它 |
|---|---|---|
| 后端返回的工作簿数据 | `src/lib/data/excel.ts` | Rust 命令 |
| 纯几何原语（`Point`、`Rect`） | `src/lib/core/geometry.ts` | 无业务，值对象 |
| 前端会话状态 | `src/lib/model/sheetView.ts` | 用户交互 |
| 一帧的渲染快照（`GridView`） | `src/lib/render/gridView.ts` | `buildGridView` |
| hook 自己的参数（`UseXxxOptions`） | 各自 hook 文件 | 只自己用 |
| 组件 Props | 各自组件文件 | 只自己用 |

三条硬规则：

- **实现文件不拥有契约。** `canvasPaint.ts` 只消费 `GridView`，不定义它；被多个文件当契约用的类型必须放在生产它的模块里。
- **Options 不跨 hook 共享。** 两个 hook 都要同一个值时，说明它属于 lib 层，应该上移，而不是互相 import 对方的 Options；也不要通过参数把 `viewInput` 里已有的值再传一遍。
- **按生命周期分组。** hook 的参数里，跟着同一块 DOM、同一份几何或同一组状态走的字段收成一组（`ViewportRefs`、`GridMetrics`、`SheetLookups`、`SheetRef`、`HiddenLines`、`GridPaintRefs` 等，定义的唯一处是 `src/hooks/grid/gridShared.ts`；app 层的 `WorkbookTabs` 和 `useWorkbooks` 放在一起），在调用点构造一次、各 hook 共用。目标不是行数少，而是每行都有信息、没有重复、同组的东西在一起。
