# 人才九宫格工具使用说明（复刻开发版）

> **与原版区分**：原版项目在桌面 `talent-ninebox-project-hr-admin-center-v20260610`，端口 **8766**。  
> 本目录为独立复刻副本，端口 **8770**，数据目录 `data/` 互不影响，可同时运行。

## 运行前准备

这是一份轻量源码包，运行电脑需要安装 Python 3。

不需要额外安装第三方依赖。

Python 下载地址：

- Windows: https://www.python.org/downloads/windows/
- Mac: https://www.python.org/downloads/macos/

如果要给同事发“免 Python 版本”，需要先在对应系统上打包：

- Windows 免 Python 版：打包成 `.exe`，需要在 Windows 上生成。
- Mac 免 Python 版：打包成 Mac 可执行包，建议在 Mac 上运行 `打包Mac免Python版.command` 生成。

免 Python 版本的最终使用者不需要安装 Python。

## Windows 一键启动

双击：

```text
启动人才九宫格.bat
```

启动后会自动打开浏览器。

## Mac 一键启动

优先双击：

```text
启动人才九宫格.command
```

如果 Mac 提示没有权限，打开“终端”，进入项目目录后运行：

```bash
chmod +x 启动人才九宫格.command start_mac.sh
./启动人才九宫格.command
```

也可以直接运行：

```bash
python3 server.py --host 0.0.0.0 --port 8770
```

## Mac 免 Python 版本打包

在 Mac 电脑上双击：

```text
打包Mac免Python版.command
```

这个步骤只需要打包人执行。脚本会安装打包工具 PyInstaller，并生成：

```text
release_mac/人才九宫格-mac.zip
```

把这个 zip 发给 Mac 同事即可。对方解压后双击里面的：

```text
启动人才九宫格.command
```

最终使用者不需要安装 Python。

## 本机访问

如果工具运行在你自己的电脑上，浏览器打开：

```text
http://127.0.0.1:8770/index.html
```

不要直接双击 `index.html`，因为页面需要后端接口读取数据。

如果你习惯在命令行启动，也可以在本目录运行：

```powershell
python server.py
```

默认端口也是 `8770`。

Mac 命令行对应：

```bash
python3 server.py
```

## 给同一局域网其他电脑访问

启动窗口会显示当前电脑的 IPv4 地址。

假设启动电脑的 IPv4 是 `192.168.1.23`，其他电脑打开：

```text
http://192.168.1.23:8770/index.html
```

注意：

- 启动服务的电脑必须保持开机。
- `启动人才九宫格.bat` 的黑色窗口不能关闭。
- 两台电脑需要在同一个局域网或 VPN 内。
- 如果访问不了，通常是 Windows 防火墙拦截了 Python，需要允许 Python 通过专用网络。

## 数据放哪里

- `data/盘点结果/`：放 2026 人才盘点结果。
- `data/人才档案/`：放 HRobot 拉出来的人才档案快照 JSON。

系统会优先读取这两个文件夹里最新修改的 JSON 文件。
