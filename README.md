# 和金工具

一个基于 PyQt6 的财务 Excel 桌面工具，源码同时支持 macOS 和 Windows。可执行程序需要在对应操作系统上分别构建，不能用同一个二进制文件跨平台运行。

## 启动

先安装 Python 3.10 或更高版本，然后下载或克隆本仓库。

macOS/Linux：

```bash
chmod +x run.sh
./run.sh
```

Windows：

```bat
run.bat
```

启动脚本会自动创建 `.venv` 并在缺少依赖时安装 `requirements.txt`。首次运行还会创建 `.env` 并提示填写四个功能对应的 API 地址和密钥。

`.env`、运行配置、日志、Windows/macOS 安装包以及所有打包文件均已被 Git 忽略。现有 `build-mac/` 中的 Mac 双击应用会继续保留在本机，不会上传 GitHub。

## 发布前检查

```bash
git status --ignored
git grep -n -I -E "api_key|API_KEY"
```

`.env.example` 中只能保留空值。若密钥曾经提交到其他 Git 仓库，应立即在服务端轮换；仅加入 `.gitignore` 不能清除历史提交。
