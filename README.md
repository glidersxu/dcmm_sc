# DCMM 数字化能力成熟度评估（dcmm_sc）

本项目用于打包发布 `dcmm_gui` 图形化程序（Windows 可执行文件）。仓库包含源入口、打包配置与构建产物目录结构，方便二次开发与发版。

## 目录结构

- `dcmm_gui.py`: GUI 程序入口（Python）
- `dcmm_gui.spec`: PyInstaller 打包配置
- `build/`: 构建中间产物（已忽略提交）
- `dist/`: 最终可执行产物（已忽略提交）
- `put.ini`: 程序运行相关配置（根据需要提交或忽略）
- `build.py`: 构建脚本（如需：调用 PyInstaller 或自定义流程）

## 环境要求

- Python 3.8+
- Windows（运行 `dist/dcmm_gui.exe`）或任何可运行 Python 的环境（开发/打包）
- PyInstaller（用于打包）：`pip install pyinstaller`

## 本地运行（开发模式）

```bash
python dcmm_gui.py
```

若程序依赖额外包，请先安装：

```bash
pip install -r requirements.txt
```

（如未提供 `requirements.txt`，请根据实际依赖自行安装）

## 打包构建

推荐使用 PyInstaller：

```bash
pyinstaller -y dcmm_gui.spec
# 或者
pyinstaller -y --name dcmm_gui --noconsole dcmm_gui.py
```

产物位置：
- `dist/dcmm_gui.exe`：可分发的 Windows 可执行文件
- `build/`：中间产物

## 配置文件 `put.ini`

- 用于存放程序运行必要配置。若包含敏感信息，建议仅在本地或通过安全方式分发，不要公开提交到仓库。

## 版本发布建议

- 不要提交 `build/` 与 `dist/` 等构建产物到仓库（已在 `.gitignore` 忽略）
- 提交源代码、`.spec` 配置与必要脚本
- 使用 GitHub Releases 上传打包好的 `.exe` 文件

## 贡献与问题反馈

- 欢迎提交 Issue/PR 进行改进
- 提交前请确保能在本地通过基本运行/打包

## 许可协议

根据项目需要选择合适的 License（如 MIT、Apache-2.0 等），并在仓库根目录添加 `LICENSE` 文件。

## 将项目上传到 GitHub（简要步骤）

1. 初始化 Git 仓库并提交：
   ```bash
   git init -b main
   git add .
   git commit -m "chore: initial commit"
   ```
2. 在 GitHub 创建一个新仓库（例如 `dcmm_sc`）。
3. 关联远程并推送：
   ```bash
   git remote add origin https://github.com/<你的用户名>/dcmm_sc.git
   git push -u origin main
   ```

如使用 GitHub CLI：
```bash
gh repo create dcmm_sc --public --source . --remote origin --push
```
