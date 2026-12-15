# MD Check

本地网页小工具，用来校验新 FPC 的 Master Data（NI / Soft Conversion / Hard Conversion），并对 NI 给出 MD Suggestion 和推荐修改的 DSBP 属性。由 KNIME workflow「MD Check」改写而来。

![流程图](docs/flowchart.svg)

## 快速开始
1. 电脑上需要有 Python，并装好 `pandas`、`openpyxl`、`flask` 三个包（第一次运行时缺包会提示自动安装）。
2. 下载或 fork 本仓库，双击 `run_md_check.bat`，浏览器会自动打开 `http://127.0.0.1:8765`。
3. 第一次使用时，在 ⚙ 设置里填写自己电脑上 `SKU Master.xlsx` 的路径。

详细说明见 [USER_GUIDE.md](docs/USER_GUIDE.md)，包括数据准备、校验规则、推荐逻辑，以及其他 category 如何修改 Name in DSBP 映射。

## 其他 category 如何复制到本地使用
原仓库：https://github.com/LiaW26/MD-Check-Suggestion

| 需求 | 做法 |
|---|---|
| 只使用，不改规则 | 本页绿色按钮 **Code → Download ZIP**，解压后双击 `run_md_check.bat` |
| 要改成自己 category 的映射 / 规则 | **Fork** 本仓库 → `git clone` 自己的 fork 到本地 → 在网页 ⚙ 设置里改 SKU Master 路径和 Name in DSBP 映射 → `git commit` / `git push` 保存到自己的 fork |

Fork + Clone 的快速命令（把地址换成你自己的 fork）：
```
cd "C:\Users\<你的用户名>\Desktop"
git clone https://github.com/<你的账号或组织>/<你的fork名>.git "MD Check Tool"
cd "MD Check Tool"
.\run_md_check.bat
```
- 原仓库有更新时：在自己 fork 的页面点 **Sync fork**，再在本地运行 `git pull`。
- 提示 `detected dubious ownership` 时，按提示运行一次 `git config --global --add safe.directory "<你的文件夹路径>"`。
- 完整步骤（含首次设置、修改映射、同步更新）见 [USER_GUIDE.md](docs/USER_GUIDE.md) 第 8、9 节。

## 文件结构
```
MD-Check-Suggestion/
├── run_md_check.bat          启动程序（双击）
├── README.md
├── scripts/                  程序代码
│   ├── md_check.py           校验和 MD Suggestion 逻辑（也可命令行运行）
│   ├── md_check_web.py       网页后台
│   └── md_check_web.html     网页界面
├── config/
│   └── attribute_map.json    Attribute → Name in DSBP 映射（默认 Hair Care）
├── docs/
│   ├── USER_GUIDE.md         使用说明
│   └── flowchart.svg         流程图
└── Output/                   默认输出文件夹（第一次导出时自动创建，不上传）
```

## 注意
- 仓库里**不包含任何业务数据**（SKU Master、输入/输出 Excel 都在 `.gitignore` 中排除）。数据只在本机读取，程序只在本机运行。
- 个人设置（SKU Master 路径、输出文件夹）保存在各自电脑的 `%APPDATA%\MDCheck\config.json`，不会上传。
- 如果需要指定 Python，在程序文件夹新建 `python_path.txt`，写入 python.exe 的完整路径（该文件不会上传）。
