# 更新日志

本文件记录成都信息工程大学学士学位论文模板项目的所有重要变更。

格式参考 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)，版本号遵循 [语义化版本](https://semver.org/lang/zh-CN/)。

## [Unreleased]

### 修复

- 修复"检查更新"功能始终无法检测到新版本的问题：Gitee API 查询的仓库名由旧名 `cuit_dissertation_template` 修正为 `cuit_thesis_template`

## [v3.0.1] - 2026-12-15

### 构建与发布

- 重构发布流程为 CI 流水线驱动：`MakeRelease.ps1` 改为纯 git 自动化脚本，推送版本标签后由 GitHub Actions 完成 GitHub 与 Gitee 双端发布
- `Build.ps1` 新增构建环境检查：检测并拦截 WPS 对 Word COM 的劫持，自动启动 Microsoft Word，支持 `-SkipEnvCheck` 开关跳过检查

### 文档

- 更新 README 中版本发布流程的说明与界面截图

## [v3.0.0] - 2026-12-15

### 新增

- 新增 GitHub Actions 自动发布工作流：推送 `v*` 标签后自动创建 GitHub 与 Gitee 双端 Release 并上传模板产物
- 新增论文常见问题文档（FAQ.md）

### 变更

- 根据学校和学院的新要求更新模板文件：调整页边距、封面标题格式、第二指导教师处理策略及不同论文密级下的修改策略
- 重构编号字段插入逻辑，移除 QUOTE 间接引用
- 配置 `.gitattributes` 保护文件编码，整理文档目录结构

### 修复

- 修复多节文档的页边距和标题缩进问题
- 修复列表缩进被反复覆盖导致编号模板指针丢失的问题
- 修复列表样式缩进复位逻辑，确保"模板检查恢复"结果正确
- 修复"模板检查恢复"导致无缩序号编号级别丢失的问题

## [v2.0.0] - 2026-04-03

### 变更

- 根据 2026 年学院要求更新论文模板

### 修复

- 修复全新构建项目时可能遇到的错误，并补充相关注释

## [v1.2.3] - 2025-09-26

### 修复

- 修改删除文中空格功能，补全缺失的中文标点和 Unicode 中文字符

## [v1.2.2] - 2025-09-11

### 变更

- 修改自定义样式，增加首行缩进与左侧缩进，使应用样式可覆盖论文原有的非法样式

### 修复

- 修复 Word 2019 版本上插入表格标题时自动切换到域代码的问题

## [v1.2.1] - 2025-08-28

### 新增

- 新增替换模板文件功能

### 文档

- 同步更新 README 中的功能说明

## [v1.2.0] - 2025-08-28

### 新增

- 新增在 Gitee 上检查模板更新的功能
- 新增替换英文标点功能
- 为开发者新增 ImageMso 图标快速查找文件（`Documents/ImageMso-Full-List.xlsm`）

### 变更

- 改进删除多余空格方法，提高处理效率
- 停止 Git 对 `vbaProject.bin` 文件的跟踪

## [v1.1.0] - 2025-08-26

### 变更

- 删除自定义选项卡中不需要的图标

### 文档

- README 增加 Office RibbonX Editor 使用说明
- 更新 Ribbon 界面截图

## [v1.0.5] - 2025-08-25

首个发布版本（由硕士学位论文模板项目改造而来）。

### 新增

- 新增仅插入算法编号功能
- 更新菜单中的部分按钮图标

### 变更

- 将"论文标题1"样式改回原始的"标题 1"，使编号跨章节后自动重新从 1 开始

### 修复

- 修复插入算法时 Undo 栈未正确结束的问题
- 删除空格功能加入 Undo 支持

### 文档

- 更新 README 内容，更正本科学士论文的说明与截图

[Unreleased]: https://github.com/sk8boy/cuit_thesis_template/compare/v3.0.1...HEAD
[v3.0.1]: https://github.com/sk8boy/cuit_thesis_template/compare/v3.0.0...v3.0.1
[v3.0.0]: https://github.com/sk8boy/cuit_thesis_template/compare/v2.0.0...v3.0.0
[v2.0.0]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.2.3...v2.0.0
[v1.2.3]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.2.2...v1.2.3
[v1.2.2]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.2.1...v1.2.2
[v1.2.1]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.2.0...v1.2.1
[v1.2.0]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.1.0...v1.2.0
[v1.1.0]: https://github.com/sk8boy/cuit_thesis_template/compare/v1.0.5...v1.1.0
[v1.0.5]: https://github.com/sk8boy/cuit_thesis_template/releases/tag/v1.0.5
