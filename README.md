# dsh-ppt-studio

DeepSeek Harness (`dsh`) 插件 Bundle，一站式提升 Agent **制作高颜值 PPT、审校排版瑕疵、统一设计主题与生成专业配图** 的能力。

## 包含的三个可独立开关插件

通过 `cordis.patch.yml` 挂载，可在 DSH Web 侧边栏 **Plugins** 中分别启用或配置：

1. **`dsh-ppt-studio/design-skill`** (`ppt-studio-design-skill`)
   - 注册 `ppt-design-mastery` Skill：将 16:9 安全网格、4 级字号阶梯、60-30-10 配色、WCAG 对比度、反文字墙卡片化、图表去噪等审美规范注入 Agent。
   - 内置 6 套策划级设计主题（`executive-navy`、`minimal-ivory`、`tech-obsidian`、`academic-emerald`、`editorial-terracotta`、`morandi-slate`），暴露 `ppt_list_themes` 与 `ppt_get_theme` 工具。
2. **`dsh-ppt-studio/beautifier`** (`ppt-studio-beautifier`)
   - `ppt_audit`：对现有 `.pptx` 进行 0–100 分审美体检，精确诊断边界溢出、元素重叠、过小字号、字体杂乱、WCAG 对比度不足、文字墙与轻微对齐偏移。
   - `ppt_beautify`：非破坏式美化现有 `.pptx`（输出 `<stem>-beautified.pptx`），自动应用主题色板、统一字体层级、WCAG 自动反色、美化表格斑马纹、对齐吸附、添加品牌顶条与页码，并返回美化前后评分对比。
   - `ppt_apply_layout`：按 6 种高颜值版式原型（`cover`、`section_divider`、`kpi_cards`、`two_column_comparison`、`timeline_steps`、`chart_with_insights`）生成像素对齐的 16:9 幻灯片。
3. **`dsh-ppt-studio/visuals`** (`ppt-studio-visuals`)
   - `ppt_generate_chart`：生成 300 DPI 无多余边框、带直接数值标签的统计图表（`bar`、`horizontal_bar`、`line`、`area`、`donut`、`radar`、`waterfall`、`combo`），配色自动与主题同步，支持一步嵌入目标 `.pptx` 指定页。
   - `ppt_generate_diagram`：生成同色系高清结构化图示（`architecture` 分层架构图、`flowchart` 流程图、`quadrant` 四象限图、`funnel` 转化漏斗图），支持一步嵌入目标 `.pptx`。

## 分发给他人使用（3 种方式）

本插件已内置 `engines.dsh` 兼容声明、预编译 `lib/` 产物，以及 **Python 依赖自动引导**（接收方电脑只要装有 Python 3.10+ 或 `uv`，首次调用 `ppt_*` 工具时会自动在用户缓存目录 `$DSH_HOME/cache/dsh-ppt-studio/venv` 或 `~/.cache/dsh-ppt-studio/venv` 初始化独立虚拟环境，无需手工配置）。

### 方式一：直接发 `.tgz` 安装包（最省事，无需发 GitHub/npm）

1. 在插件目录打包：
   ```bash
   cd dsh-ppt-studio
   npm run build
   npm pack
   ```
   会生成 `dsh-ppt-studio-0.1.0.tgz`（已自动排除 `node_modules/` 与 `.venv/`）。
2. 对方收到 `.tgz` 后，在 DSH Web 侧边栏 **Plugins → Add plugin** 输入该 `.tgz` 文件路径，或运行：
   ```bash
   dsh plugin --profile web add /path/to/dsh-ppt-studio-0.1.0.tgz
   ```

### 方式二：通过 GitHub 仓库分享

1. 将本目录推送到 GitHub 仓库（建议保留预编译的 `lib/` 目录，这样对方安装时不会触发 pnpm 11 的构建脚本拦截）。
2. 为仓库添加 `dsh-plugin` topic 便于社区发现。
3. 对方在 DSH Plugins 界面或 CLI 直接安装：
   ```bash
   dsh plugin --profile web add https://github.com/Anon1009/dsh-ppt-studio
   ```

### 方式三：发布到 npm

```bash
npm run build
npm publish --access public
```
发布后，任何人都可以直接一条命令安装：
```bash
dsh plugin --profile web add dsh-ppt-studio
```

> 如对方网络受限、无法首次自动拉取 PyPI 依赖，可在其机器提前运行一次 `npx dsh-ppt-studio-setup` 或手动 `pip install -r python/requirements.txt`，也可以在插件设置里关闭 `autoInstallPythonDeps` 并指定本地 `pythonExecutable`。

## 本地开发与测试

```bash
npm install
npm run build
python3 -m venv .venv && .venv/bin/pip install -r python/requirements.txt
npm run test:python
npm run test:node
```
