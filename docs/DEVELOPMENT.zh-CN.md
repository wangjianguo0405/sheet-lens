# 开发

[English](../DEVELOPMENT.md) | **简体中文**

SheetLens 基于 Tauri 2、Rust（单元格取值用 [calamine](https://github.com/tafia/calamine)）和 React 19 + Tailwind。网格是自己写的渲染器，而不是套用某个电子表格库：它直接读工作簿的 XML 还原布局——列宽、行高、合并、边框、填充、字体、打印区域，以及浮在单元格上方的形状和图片——再把 Excel 的渲染结果绘制到画布上。

## 从源码构建

```bash
pnpm install
pnpm tauri dev                   # 开发，带热重载
pnpm tauri build --no-bundle     # 绿色版 exe 输出到 src-tauri/target/release
```

cargo 的产物文件名带 crate 版本号，每个发布版本都会在 `src-tauri/target/debug` 留下一份自己的 dev 构建产物。`pnpm clean` 清空 `src-tauri/target`；release 由 CI 构建。

## 测试

```bash
cd src-tauri && cargo test
```

测试套件跑的是 `samples/sample-design.xlsx`，它就是功能覆盖清单：应用已经实现的每种能力在这里都有一块样例——字体（含会计下划线）、内置数字与日期格式表、主题色与索引色板、对齐与旋转、全部边框样式、实心与图案填充、富文本、冻结与拆分视图、网格线与标题关闭的视图、隐藏的行/列/工作表、大纲分组、全部条件格式类型与图标集、数据验证、合并表头筛选、自定义筛选、隐藏行列交界边框、合并区的填充与边框、溢出与重复富文本、形状（含全部 54 种形状图案、裁剪与 adjustment）、图片、批注、打印区域与页面设置、x14 data bar 及其轴线、自定义 indexed 调色板、覆盖公式引擎函数与跨表引用的公式表，外加一张 12,000 行的工作表用来测分页。

另有七个 ignored 测试改为读你自己机器上的工作簿（`SHEETLENS_XLSX`）——这是拿真实文档验证解析的唯一办法：profile 切换、长工作表的行样式、富文本、图形、条件格式，以及两个 dump（浏览器夹具和单元格边框）。

```bash
SHEETLENS_XLSX="/path/to/book.xlsx" SHEETLENS_SHEET="Sheet1" \
  cargo test --release profile_switch -- --ignored --nocapture
```

## Excel 还原度是怎么验的

对着 Excel 本身、在真实文档上验：

- `Shape.CopyPicture` 会把 Excel 自己的渲染结果放进剪贴板——位图，或者是选中形状时带真实路径命令的 SVG。这是看一个标注或花括号*应该*长什么样最快的办法。
- `ExportAsFixedFormat` 把打印区域输出成矢量 PDF。
- ignored 的 dump 测试会打印每张表的形状、锚点与颜色，或者某个形状解算出的宽度和位置，于是差异可以当数字读，而不是靠猜。
- 开发构建里 `Ctrl+Shift+D` 会在屏幕上给出同一批解算结果：工作表的字体与实测数字宽度、默认列宽行高、选中单元格解算出的样式与边框，以及每个形状的框。

这件事难，大半是因为 Excel 的布局单位是它自己的。列宽是工作簿字体最大数字宽度的倍数——游ゴシック 是 8px，Calibri 是 7px——而文件里没有任何地方记录是哪一个；行高是磅；单元格的内边距也由同一个数字宽度推出来。

测量用的夹具在 `dev-harness/`，只存在于本机且在 gitignore 里；它们的用法见 `AGENTS.md`。

## 接下来看哪里

- [`architecture.md`](architecture.md) — 逐目录、逐文件的代码地图
- [`../AGENTS.md`](../AGENTS.md) — 项目约定
- [`../RELEASING.md`](../RELEASING.md) — 发版步骤
