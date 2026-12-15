# MD Check 小程序 使用说明

MD Check 用来在新 FPC 进入系统时做 Master Data 校验（**Step 1 – MD Check**），并对 NI 给出属性修改建议（**Step 2 – MD Suggestion**）。
数据直接从 Excel 复制粘贴进网页即可，不需要再准备 Excel 输入文件。参照数据为 **SKU Master**。

---

## 1. 文件夹里有什么

| 文件 | 作用 | 可以改吗 |
|---|---|---|
| `run_md_check.bat` | **双击启动程序** | 不需要改 |
| `scripts\` | 程序本体：`md_check_web.html` / `md_check_web.py` / `scripts\md_check.py`（网页界面 / 后台 / 校验逻辑） | 不要改 |
| `config\attribute_map.json` | Attribute → Name in DSBP 映射（用这个文件夹的人共用） | 在网页 ⚙ 设置里改；其他 category 见第 8 节 |
| `docs\USER_GUIDE.md` | 本说明（网页右上角「📖 使用说明」也能打开） | |
| `docs\flowchart.svg` | 完整流程图（第 6 节） | |
| `Output\` | 默认输出文件夹（第一次导出时自动创建） | 在网页 ⚙ 设置里改 |
| `python_path.txt`（可选） | 指定用哪个 Python，见第 10 节 | 一般不需要 |

> 个人路径设置（SKU Master 路径、输出文件夹）保存在每个人自己电脑的 `%APPDATA%\MDCheck\config.json`，不在程序文件夹里。所以复制给别人、或者多人共用一个共享文件夹时，各自的设置互不影响。

---

## 2. 第一次使用前，确认这些准备好了

1. **Python 环境**：电脑上要有 Python，并且装了 `pandas`、`openpyxl`、`flask` 三个包。
   - 已经有 Miniforge / Anaconda 的同事一般直接就能用。
   - 如果缺包，双击 `run_md_check.bat` 时会提示 `Install them now?`，按 **Y** 自动安装（需要联网）。
   - 如果电脑上完全没有 Python，请先安装 Miniforge 或 Anaconda（或请 IT 帮忙安装），再双击 bat。
2. **SKU Master**：本机能打开最新的 `SKU Master.xlsx`。
   - 推荐把 SharePoint 文件夹 *GC Hair Care - Documents → 01 DataBase → 1. Master Data* 同步到本机（OneDrive 同步）。
   - 默认路径是：`C:\Users\<你的用户名>\Procter and Gamble\GC Hair Care - Documents\01 DataBase\1. Master Data\SKU Master.xlsx`。如果你同步的位置一样，就不用设置。
   - SKU Master 的第一个 sheet 需要包含这些列：`FPC`、`Brand`、`DFUKey`、`Description`、`G-TIN Code`、`Category`、`Attribute1`~`Attribute12`、`CSUInd`（还有 `Active OR NOT`，只用来显示）。
3. **输入数据**：新 FPC 数据按 **New Code Validation Template** 的 NI sheet 格式准备好（FPC、Description、DFUKey、Category、Brand、Attribute1~12、CSUInd、GTIN IT…）。
4. **浏览器**：Edge 或 Chrome 都可以。

---

## 3. 如何启动

1. 双击 `run_md_check.bat`。
2. 会弹出一个**黑色窗口**，同时浏览器自动打开 `http://127.0.0.1:8765`。
   - **使用期间不要关闭黑色窗口**；用完关掉黑色窗口即退出程序。
   - 浏览器页面不小心关了，重新双击 bat 即可（程序已在运行时会直接打开页面）。
3. 页面右上角会显示 SKU Master 状态：
   - 🟢 `SKU Master · 7,114 行 · 文件 2026-11-27 11:19`：已就绪。
   - 🔴 `SKU Master 未就绪`：点它或点 **⚙ 设置**，按第 4 节设置路径。第一次使用找不到文件时，设置面板会自动弹出。

> 程序只在你自己电脑上运行（地址 127.0.0.1 只有本机能访问），数据不会上传到任何地方。

---

## 4. 修改路径（在网页里改，不用改程序）

点右上角 **⚙ 设置**：

| 设置 | 填什么 | 说明 |
|---|---|---|
| ① SKU Master 文件路径 | 完整文件路径，**要包含文件名**，例如 `C:\Users\xxx\...\SKU Master.xlsx` | 点「保存」后立即重新加载；文件不存在会报错提示 |
| ② 输出文件夹 | 文件夹路径，例如 `C:\Users\xxx\Desktop\MD Check Output` | 文件夹不存在会自动创建；「打开文件夹」可直接在资源管理器中打开 |
| ③ Attribute → Name in DSBP 映射 | 三列 Type / Attribute / Name in DSBP，可从 Excel 直接复制粘贴 | 保存在程序文件夹的 `config\attribute_map.json`，用同一个文件夹的人共用；**其他 category 怎么改见第 8 节** |

- **复制路径的小技巧**：在文件资源管理器中，按住 **Shift** 右键文件/文件夹 →「**复制为路径**」，粘贴到输入框即可（两边的引号会自动去掉）。
- 「恢复默认」：SKU Master 回到第 2 节的默认路径；输出文件夹回到程序文件夹下的 `Output\`。
- SKU Master 文件更新（例如 OneDrive 同步了新版本）后，下次运行会**自动重新读取**，也可以手动点「重新加载」。

---

## 5. 日常使用流程

### 第 1 步：粘贴新 FPC 数据
在 Excel 的 NI 模板中选中多行 → `Ctrl+C` → 在网页第 1 个框里 `Ctrl+V`。
- **不带表头（推荐）**：**不需要复制 TYPE 列**，从 **FPC** 列开始，连续复制到 **SU Factor** 列（列顺序与 NI 模板一致：FPC、Description、DFUKey、Category、Brand、Attribute1~12、CSUInd、GTIN IT…GTIN J2、BUOM、SU Factor）。Type 在第 2 步选择。
- **带表头**：连同表头一行一起复制，列顺序不限；如果表头里有 TYPE 列（填了 `NI` / `Soft` / `Hard`），会自动带入第 2 步。
- 兼容旧习惯：不带表头但每行第一列都是 `NI` / `Soft` / `Hard` 时，会自动按含 TYPE 列的格式识别。
- PO code 一般在第 2 步填；也可以放在一个表头为 `PO` 的列（不带表头时放在 SU Factor 之后的一列）。
- 如果 FPC / DFUKey / GTIN 被 Excel 显示成科学计数法（如 `6.90315E+12`），页面会提示：数字已经丢失，请在 Excel 中把这些列设为文本或数字格式后重新复制。

### 第 2 步：确认 Type 和 PO code
- 每行有 Type 下拉框和 PO 输入框。
- **批量设置 Type**：勾选多行（按住 Shift 可连续勾选）→ 点「NI / Soft Conversion / Hard Conversion」。不勾选时应用到全部行。
- **批量填 PO**：点「📋 批量填 PO / PI」，每行输入一对 code：**左边 PO、右边 PI**，中间用空格或 Tab 隔开（可以直接从 Excel 复制 PO、PI 两列），换行就是下一对，不需要表头 → 应用。会按 PI = FPC 自动填好 PO，并可以顺便把这些行设为 Soft / Hard。一行里不是正好两个 code 的会被跳过并提示。
- 没选 Type 或 Conversion 缺 PO 的行会**黄色高亮**。
- 然后点「**运行 MD Check**」（或按 `Ctrl+Enter`）。

### 第 3 步：看结果
顶部统计：FPC 数 / PASS / WARN / FAIL / PI 需修改项 / NI 需改组合。可以按状态、Type 筛选，也可以搜索。

| 标签页 | 内容 |
|---|---|
| **MD Check 结果** | 每个 FPC 一张卡片，列出每条规则 ✓ / ✗ / !。Conversion 会显示「PI 需要修改」表；NI 会显示「💡 推荐修改」和 MD Suggestion 完整清单 |
| **PI 修改清单** | 所有 Soft / Hard Conversion 的 PI 需要跟随 PO 修改的字段：当前值 → 改为 PO 值、对应 Name in DSBP |
| **NI 推荐修改** | 每个 NI 最应该改 DSBP 里哪个属性、改成什么（见第 7 节） |
| **MD Suggestion 完整清单** | 和以前 KNIME 输出一样的带 FPC 的完整清单，多了两列：`Unique After Change`（改成该值后组合是否唯一）、`Recommended`（★ = 推荐值） |

- **点任意建议值可以直接复制**。
- 「📋 复制」：复制当前标签页的表格，可直接粘贴回 Excel。
- 「⬇ 导出 Excel」：保存到你设置的**输出文件夹**，文件名如 `MD CHECK 20261129_183005.xlsx`。勾选「导出后打开」会自动用 Excel 打开。导出的 Excel 有 5 个 sheet：
  `MD Check`（汇总）、`Check Details`（每条规则结果）、`PI Changes`、`Recommended Change (NI)`、`MD Suggestion (NI)`（完整清单）。
- 页面会记住上次粘贴的内容和 Type / PO 选择；点「清空」重新开始。

---

## 6. 校验逻辑与流程图

### 6.1 完整流程图
下图是从启动、MD Check（Step 1）到 MD Suggestion / 推荐修改（Step 2）、再到导出的完整流程。图片是程序文件夹里的 `flowchart.svg`，点击图片可以在新窗口查看大图。

![MD Check 流程图](flowchart.svg)

### 6.2 校验规则

**PASS** = 全部通过；**WARN** = 需要人工确认；**FAIL** = 不通过，需要修改。

| | FPC | DFUKey | GTIN（只比 IT 层级） | 属性 | 其他 |
|---|---|---|---|---|---|
| **所有 Type** | 不能和 SKU Master / 本次输入重复 | | | | |
| **NI** | ↑ | 不能和 SKU Master / 本次输入的 NI 重复 | GTIN IT 不能和 SKU Master 的 `G-TIN Code` / 本次输入的 NI 重复 | **Brand + Attribute4~7 组合**不能和本次输入的其他 NI 重复（和 SKU Master 已有组合相同不影响，只作参考） → 进入 MD Suggestion | |
| **Soft Conversion** | ↑ | 必须 = PO 的 DFUKey | GTIN IT 必须 = PO 的 | Category、Brand、Attribute1~12、CSUInd 必须和 PO **完全一致** | Description 与 PO 相似度 < 60% → WARN |
| **Hard Conversion** | ↑ | 不能和 SKU Master 重复（新 DFUKey） | GTIN IT 必须 = PO 的 | Category、Brand、CSUInd 必须和 PO 一致；Attribute1~12 可以不同（列出差异供参考） | |

Conversion 还会检查：PO 是否填写、PO 是否存在于 SKU Master、PO 是否等于 PI、同一个 PO 是否在本次输入中对应了多个 PI（一一对应，WARN）。

**MD Suggestion 规则（和原 KNIME workflow 相同）**：同一 Brand 下 Attribute4~7 各取值做全组合，SKU Master 中还不存在的组合所涉及的值都是候选值；SHAMPOO / HAIRTREAT 不改 Attribute6，其他品类不改 Attribute7。

---

## 7. 「推荐修改」是怎么算的

（对应第 6 节流程图下半部分「B. 推荐修改」。）

只针对 NI，按**输入顺序**逐行处理：
1. 如果这个 NI 的 Brand + Attribute4~7 组合**没有**被本次输入中前面的 NI 使用 → 不用改（和 SKU Master 已有的组合相同不需要改，只在卡片上灰色显示供参考）。
   - 与本次输入重复时：第一个出现的 FPC 标 **WARN**（保留不改），后面的 FPC 标 **FAIL** 并给出推荐修改。
2. 否则，逐个尝试「只改一个属性」（跳过按规则不改的属性），找出改完后组合在本次输入中唯一、并且在 SKU Master 中也还没有的值（和 MD Suggestion 的 KNIME 逻辑一致）。
3. **推荐属性**：按品类的优先顺序，第一个能改成唯一组合的属性就推荐它：
   - **SHAMPOO**：CB3 → CB1
   - **HAIRCOND / HAIRTREAT**：CB3 → CB1 → CB4
   - **先遵守原 KNIME 规则，再按上面的优先级**：组合只看 Brand + Attribute4~7；SHAMPOO / HAIRTREAT 不改 Attribute6，其他品类不改 Attribute7。因此：
     - HAIRTREAT 的 CB3 是 Attribute6，按规则不改，实际从 CB1 开始；
     - SHAMPOO 的 Attribute4~7 中没有 CB1（Attribute4 是 CB2），CB3 不行时直接看其他属性；
     - CB4 是 Attribute3，不在组合里，改它不能去重，所以不会被推荐。
   - 优先级里的属性都无法去重时，才考虑其他可改属性（取可选唯一值最多的）。优先顺序写在 `scripts\md_check.py` 的 `DSBP_PRIORITY` 中。
4. 推荐结果会「占用」新的组合，所以本次输入的多个 NI 之间**也不会再重复**。例如 3 个完全相同的 NI，会分别推荐 3 个不同的值。
5. 如果只改一个属性无法去重，会提示需要同时修改多个属性。

推荐只是建议。卡片上也列出了每个属性单独修改时有多少个唯一可选值，以及完整清单中哪些值改了以后仍会重复（删除线显示），方便自己判断。

---

## 8. 给其他 category 使用：修改 Name in DSBP 映射

程序默认的映射是 **Hair Care** 的（SHAMPOO / HAIRCOND / HAIRTREAT）。其他 category 的 Name in DSBP 对应关系不同，按下面的步骤修改。

### 8.1 映射是怎么用的
- 映射表有三列：**Type / Attribute / Name in DSBP**。
- **Type** = SKU 的 **Attribute1**（也就是 SegValue，例如 `SHAMPOO`）。程序用「这个 SKU 的 Attribute1 + AttributeN」去映射表里找 Name in DSBP。
- 所以：
  - Type 要和 SKU Master / 输入数据里 Attribute1 的值**完全一致**（包括大小写、空格）。
  - Attribute 必须写成 `Attribute3` ~ `Attribute7` 这样的格式（MD Check 和 MD Suggestion 实际用到的是 Attribute4~7，Attribute3 可以写上作为参考）。
- 当前 Hair Care 的映射：

| Type | Attribute3 | Attribute4 | Attribute5 | Attribute6 | Attribute7 |
|---|---|---|---|---|---|
| SHAMPOO | FORM_GLOBL | CB2 | CB3 | VERSION | PRIM_PK_TP |
| HAIRCOND | CB4 | CB1 | VERSION | CB3 | PRIM_PK_TP |
| HAIRTREAT | CB4 | CB1 | VERSION | CB3 | PRIM_PK_TP |

### 8.2 在网页里修改映射（推荐，不用改程序）
1. 先在 Excel 里整理好新 category 的映射表，三列：`Type`、`Attribute`、`Name in DSBP`，每个 Type 的每个 Attribute 一行，例如：

| Type | Attribute | Name in DSBP |
|---|---|---|
| （你的 Attribute1 值，如 XXX） | Attribute4 | CB1 |
| XXX | Attribute5 | CB2 |
| XXX | Attribute6 | VERSION |
| XXX | Attribute7 | PRIM_PK_TP |

2. 打开网页 → 右上角 **⚙ 设置** → ③ **Attribute → Name in DSBP 映射**。
3. 清空输入框里原来的内容，把 Excel 里的这三列（可以连表头一起）复制粘贴进去。
   - **注意：保存时会整张表覆盖**。如果同一个文件夹还要继续用 Hair Care，要把 Hair Care 的行也保留在表里；否则只放新 category 的行即可。
4. 点「**保存映射**」，然后重新点「运行 MD Check」，新的映射就生效了。
5. 检查方法：运行后看 NI 卡片 / 「MD Suggestion 完整清单」里的 **Name in DSBP** 列是否正确。如果某个 SKU 提示「Attribute 映射中没有 Type = XXX，Name in DSBP 为空」，说明映射表里缺少这个 Attribute1 值，或者拼写不一致。

> 映射保存在程序文件夹里的 `config\attribute_map.json`，**用同一个文件夹的所有人共用**。所以不同 category 请各自复制一份 `MD Check Tool` 文件夹（推荐从 GitHub Fork，见第 9.1 节），在自己那份里修改，不要改到 Hair Care 共用的那一份。

### 8.3 其他修改方法
- **直接改文件**：用记事本打开 `config\attribute_map.json`，格式如下，每一组 `{}` 是一行映射。保存后在网页重新运行即可（不需要重启）。
```
[
  {"Type": "SHAMPOO", "Attribute": "Attribute4", "Name in DSBP": "CB2"},
  {"Type": "SHAMPOO", "Attribute": "Attribute5", "Name in DSBP": "CB3"}
]
```
- **恢复 Hair Care 默认映射**：删除程序文件夹里的 `config\attribute_map.json`，程序会自动用内置的 Hair Care 映射（上面 8.1 的表）。
- **用 Excel 模板跑命令行时**：如果模板里有 `Attribute` sheet（Type / Attribute / Name in DSBP 三列），命令行会优先用模板里的映射；没有这个 sheet 时才用 `config\attribute_map.json`。

### 8.4 另外两条和 Hair Care 相关的规则（需要改程序，可请熟悉 Python 的同事帮忙）
除了映射，`scripts\md_check.py` 里还有两处是按 Hair Care 的 Attribute1 值写的。用记事本打开 `scripts\md_check.py`，按 `Ctrl+F` 搜索下面的关键字修改；**改完后关掉黑色窗口，重新双击 `run_md_check.bat`** 才会生效。

1. **哪个 Attribute 不给 MD Suggestion**（原 KNIME 规则），搜索 `def excluded_attribute`：
```
def excluded_attribute(seg_value: str) -> str:
    return "Attribute6" if seg_value in ("SHAMPOO", "HAIRTREAT") else "Attribute7"
```
   - 意思是：Attribute1 为 SHAMPOO / HAIRTREAT 的不改 Attribute6，**其他所有值（包括其他 category）都不改 Attribute7**。
   - 如果新 category 也是「不改 Attribute7」，不用动；如果某些 Type 要不改 Attribute6，把它加到括号里，例如 `("SHAMPOO", "HAIRTREAT", "XXX")`。
2. **推荐修改的优先顺序**，搜索 `DSBP_PRIORITY`：
```
DSBP_PRIORITY = {
    "SHAMPOO": ["CB3", "CB1"],
    "HAIRCOND": ["CB3", "CB1", "CB4"],
    "HAIRTREAT": ["CB3", "CB1", "CB4"],
}
DSBP_PRIORITY_DEFAULT = ["CB3", "CB1", "CB4"]
```
   - 左边是 Attribute1 的值，右边是优先修改的 Name in DSBP（按顺序）。新 category 的 Type 可以照着格式加一行，例如 `"XXX": ["CB2", "CB1"],`。
   - 没有写在里面的 Type 会使用 `DSBP_PRIORITY_DEFAULT`。如果列出的 Name in DSBP 都不能去重（或者新 category 的映射里没有这些名称），程序会自动推荐「可选唯一值最多」的那个属性，所以不改也能用，只是推荐顺序可能不符合你们的习惯。

### 8.5 其他 category 使用前的检查清单
- [ ] 复制了一份**自己的** `MD Check Tool` 文件夹（推荐按第 9.1 节方式 B：Fork + Clone）。
- [ ] ⚙ 设置 ① 指向自己 category 的 SKU Master（列名要和第 2 节要求一致：FPC、Brand、DFUKey、Description、G-TIN Code、Category、Attribute1~12、CSUInd）。
- [ ] ⚙ 设置 ③ 换成自己 category 的映射，并保存。
- [ ] 需要的话，按 8.4 调整「不改哪个 Attribute」和「推荐优先顺序」。
- [ ] 用一两个已知结果的 code 跑一遍，确认 Name in DSBP 和建议结果正确。

---

## 9. 怎么复制给其他 planner 使用

有两种方式，结果一样：每个人在自己电脑上有一份 `MD Check Tool` 文件夹，双击 `run_md_check.bat` 就能用。

| 方式 | 适合 |
|---|---|
| **9.1 从 GitHub 获取（推荐）** | 其他 category 的 planner；想以后方便拿到更新、或者要改映射/规则的人 |
| 9.2 直接复制文件夹 | 同一个 category、只是使用不改规则的同事 |

> 仓库地址：https://github.com/LiaW26/MD-Check-Suggestion。如果是 Private 仓库，需要仓库管理员先在 **Settings → Collaborators**（或组织的 Team）里给你权限，否则打开会显示 404。

### 9.1 从 GitHub 获取

#### 方式 A：只是使用，不改规则 → 下载 ZIP（不需要装 Git）
1. 打开仓库页面 → 绿色按钮 **Code** → **Download ZIP**。
2. 解压到自己电脑上的一个文件夹，例如 `C:\Users\<你的用户名>\Desktop\MD Check Tool`。
   - 解压后如果多了一层文件夹（如 `md-check-main\`），里面有 `run_md_check.bat` 的那层就是程序文件夹。
3. 按第 2 节准备 Python 和 SKU Master，双击 `run_md_check.bat`，在 ⚙ 设置里填自己的 SKU Master 路径。
4. 以后有新版本：重新下载 ZIP 覆盖旧文件即可。**如果你在网页里改过映射，覆盖前先备份 `config\attribute_map.json`**，覆盖后再放回去。（路径设置存在 `%APPDATA%\MDCheck\config.json`，覆盖程序文件不会丢。）

#### 方式 B：其他 category 要改映射 / 规则 → Fork + Clone（推荐其他 category 使用）
Fork 会在你自己的 GitHub 账号（或你们 category 的组织）下复制一份仓库。你们的修改保存在自己那份里，不会影响 Hair Care 的原仓库，以后原仓库有更新也可以同步过来。

**第 1 步：Fork**
- 打开原仓库页面 → 右上角 **Fork** → Owner 选自己或你们 category 的组织 → 仓库名可以改成如 `md-check-fabric` → **Create fork**。

**第 2 步：把自己的 fork 下载到本地（Clone）**
先确认电脑装了 Git（PowerShell 里运行 `git --version`；没有的话运行 `winget install --id Git.Git -e`，装完重开 PowerShell）。第一次使用 Git 还要设置一次身份：
```
git config --global user.name "你的名字"
git config --global user.email "你的GitHub邮箱"
```
然后在 PowerShell 里：
```
cd "C:\Users\<你的用户名>\Desktop"
git clone https://github.com/<你的账号或组织>/md-check-fabric.git "MD Check Tool"
cd "MD Check Tool"
```
- 第一次会弹出浏览器让你登录 GitHub，登录一次之后会记住。
- 如果之后运行 git 命令时提示 `detected dubious ownership`，按提示运行一次（把路径换成你的文件夹）：
```
git config --global --add safe.directory "C:/Users/<你的用户名>/Desktop/MD Check Tool"
```

**第 3 步：改成自己 category 的设置**
1. 双击 `run_md_check.bat` → ⚙ 设置 ① 填自己 category 的 SKU Master 路径。
2. ⚙ 设置 ③ 换成自己 category 的 Name in DSBP 映射 → 保存（见第 8.2 节）。
3. 需要的话，按第 8.4 节改 `scripts\md_check.py` 里的「不改哪个 Attribute」和「推荐优先顺序」。
4. 按第 8.5 节的检查清单，用几个已知结果的 code 验证一遍。

**第 4 步：把你们的修改保存到自己的 fork**（方便同 category 的同事一起用）
```
git status                          # 确认只有 config/attribute_map.json / scripts/md_check.py 等程序文件，没有 Excel
git add .
git commit -m "Fabric Care 的 DSBP 映射和推荐优先级"
git push
```
同 category 的其他同事直接 clone 你们这份 fork（或下载它的 ZIP），就会带上你们的映射和规则。

**第 5 步：以后同步原仓库的更新**
- 最简单：打开自己的 fork 页面 → **Sync fork** → **Update branch**，然后在本地运行：
```
git pull
```
- 如果你们改过的文件和原仓库更新的是同一个地方，会提示冲突（conflict）。这时按提示保留你们的映射/优先级，或者请熟悉 Git 的同事帮忙合并。

> 注意：`.gitignore` 已经排除 Excel / CSV、`Output\`、`python_path.txt`。**不要把 SKU Master 或任何业务数据放进仓库**；提交前用 `git status` 看一眼。

### 9.2 直接复制文件夹

1. 把整个 **`MD Check Tool`** 文件夹复制给对方，例如复制到对方桌面，或放在 Teams / SharePoint 共享文件夹让对方同步。
   - 可以不复制 `Output\`、`__pycache__\`、`.git\` 文件夹和 `python_path.txt`。
2. 对方按第 2 节确认 Python 和 SKU Master 已准备好。
3. 对方双击 `run_md_check.bat`。如果提示缺包，按 **Y** 安装。
4. 第一次打开时，如果 SKU Master 不在默认位置，设置面板会自动弹出：填自己电脑上的 SKU Master 路径 → 保存；需要的话再改输出文件夹。
5. 完成。之后每次双击 bat 就能用，设置会一直保留。

**Attribute 映射**（`config\attribute_map.json`）跟着文件夹一起复制。如果多人共用同一个共享文件夹，任何人在网页中修改映射，其他人都会生效。
给**其他 category** 的同事使用时，请让他们用自己的一份文件夹（推荐 9.1 方式 B），并按第 8 节修改映射，不要和 Hair Care 共用同一个文件夹。

---

## 10. 常见问题

| 问题 | 解决办法 |
|---|---|
| 双击 bat 后黑色窗口一闪就没了 / 提示找不到 Python | 安装 Miniforge / Anaconda；或者新建 `python_path.txt`，写入 python.exe 的完整路径（如 `C:\ProgramData\miniforge3\envs\xxx\python.exe`） |
| 网页打不开 / 显示「无法连接程序」 | 黑色窗口被关闭了，重新双击 bat |
| 右上角显示 SKU Master 未就绪 | ⚙ 设置 → 填正确的 SKU Master 完整路径（含 `.xlsx`）→ 保存 |
| SKU Master 读取失败 / 无法读取 | 文件可能正在同步或被别人独占打开，稍后点「重新加载」 |
| 导出失败 | 检查输出文件夹路径是否可写；或者同名文件正在 Excel 中打开 |
| 识别的行数不对 / 列错位 | 不带表头时必须从 FPC 列开始、连续复制到 SU Factor 列；或者直接连同表头一起复制 |
| 端口 8765 被占用 | 关掉其他正在运行的 MD Check 黑色窗口后重试 |
| Name in DSBP 是空的 / 提示「Attribute 映射中没有 Type = XXX」 | 映射表里没有这个 Attribute1 值，或拼写不一致；按第 8 节在 ⚙ 设置 ③ 补上 |

**命令行用法**（可选，给熟悉 Python 的同事）：
```
python scripts\md_check.py --template "New Code Validation Template.xlsx"
```
TYPE 列给出 NI / Soft / Hard，PIPO sheet 的 Phase OUT / Phase IN 提供 PO；SKU Master 路径和输出文件夹沿用网页中的设置，也可以用 `--master`、`--output` 指定。
