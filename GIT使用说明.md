# Git 使用说明（人才盘点项目）

本项目已配置 Git 规范，用于防止改错代码后无法恢复。

## 第一次使用（本机尚未安装 Git）

1. 安装 [Git for Windows](https://git-scm.com/download/win)（安装时勾选 **Add Git to PATH**）
2. 双击项目根目录 **`初始化Git.bat`**
3. 完成后会创建首次提交，之后每次改代码都可回滚

若已安装 Git，也可在项目目录执行：`scripts\setup_git.bat`

## 日常怎么用

### 1. 改代码前看一眼状态

```bash
git status
```

### 2. 做完一个功能就提交

```bash
git add index.html server.py
git commit -m "说明这次改了什么、为什么改"
```

### 3. 改坏了想恢复

```bash
# 只看最近 10 条记录
git log --oneline -10

# 把某个文件恢复成上次提交的版本
git restore index.html

# 把整个项目恢复成某次提交（慎用）
git checkout <提交号> -- .
```

### 4. 开发新功能建议开分支

```bash
git checkout -b feature/数据导入优化
# ...改代码、提交...
git checkout main
git merge feature/数据导入优化
```

## 哪些文件不会进 Git

`.gitignore` 已排除：

- 本地导入的盘点 Excel / 合并结果（`data/盘点结果/` 等）
- 校准调整、人才池、AI 配置等运行时数据
- 打包 zip、上传缓存

**代码和模板会进 Git**，个人业务数据不会。

## 让 Cursor 帮忙管 Git

在对话里可以直接说：

- 「提交当前改动」
- 「看一下 git diff」
- 「帮我把 index.html 恢复成上一版」
- 「开一个新分支做 xxx」

Cursor 会按 `.cursor/rules/git-workflow.mdc` 里的规范操作。
