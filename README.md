# 日期生成器 · 源码

> 说明：本项目使用 AI 编程软件辅助开发。

Windows 单文件桌面工具：只填各分部施工起止日期与工序，自动排出每个检验批（施工节点）的日期，
产出《资料日期.xlsx》，供《施工日志生成工具》第一步使用。

技术栈：Python + tkinter/ttkbootstrap GUI + openpyxl，PyInstaller onefile 打包（console=False）。

## 目录

| 路径 | 作用 |
|---|---|
| `src/app.py` | 主程序：GUI、台账解析、工序排期 |
| `src/core.py` | 规则内核：分部分项拆解、部位库、日期回推 |
| `src/defaults.py` | 默认工序清单、模板映射等常量 |
| `日期生成器.spec` | PyInstaller 打包配置（入口 `src/app.py`，内嵌 `参考/资料日期模板.xlsx`） |
| `参考/资料日期模板.xlsx` | 打包内嵌的空白台账模板（首次运行释放到 `日期生成器数据/`） |

> 仅本机保留、不入库（见 `.gitignore`）：`build/`（回归脚本与 PyInstaller 中间产物）、`dist/`（打包产物）、
> `参考/` 其余素材、`参考python版/`（早期命令行实现，仅规则参考）、`*.exe`。

## 重打包

```powershell
pyinstaller --noconfirm --clean 日期生成器.spec
```

产物：`dist\日期生成器.exe`（单文件，约 25 MB）。依赖：`pyinstaller`、`ttkbootstrap`、`openpyxl`。

## 许可

本项目采用 [MIT License](LICENSE) 开源。
