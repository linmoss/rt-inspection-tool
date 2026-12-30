# RT 探伤委托单生成工具

一个本地运行的 Web 工具，用于从 Excel 焊缝台账生成 RT 探伤委托单、焊接记录、SH/T 3503 标准表（J412-1/2、J413-1/2）及统计报表。原逻辑 1:1 移植自 Excel/VBA 工作流，前端为单页应用，数据存 SQLite。

> 仓库中的示例模板已完成脱敏，不含任何真实工程名称、单位名称或项目数据。首次使用请在「参数设置」中填写你自己的单位工程、监理单位、施工单位等信息。

## 功能

- **导入数据**：从 xlsx/xlsm 导入「焊缝信息」与「RT委托设置」，可记录源文件并一键同步更新。
- **参数设置**：维护工程名称、单位工程名称、监理单位、施工单位等默认值。
- **焊口台账**：按管线号、焊口编号、焊工等条件筛选查询，分配/清除委托单编号。
- **RT委托单**：按委托类型（一次/二次）批量生成 Excel 委托单，可选同时导出 PDF。
- **焊接记录**：按管线号生成，每条管线一个 sheet，可多选批量生成；支持「全部管线」一次生成。
- **3503标准表**：按管线号生成 J412-1/2、J413-1/2 四张 SH/T 3503 交工表（docx），可选 PDF。
- **统计报表**：按管线号生成检测统计。
- **焊工资质查询**：依据 TSG Z6002-2026 判定焊工资质适用范围。支持两种模式——由资质代号正查可覆盖范围，以及由焊口参数反查资质是否覆盖；反查模式可直接从焊口台账载入焊工、规格、母材类别与焊接位置，自动带入校验。
- **历史记录**：按管线号反查历史生成结果并下载。

生成过程带进度条；Excel 与 PDF 分开选择，只出 Excel/Word 时速度更快。

## 运行环境

- Windows（PDF 导出依赖本机安装的 Microsoft Excel / Word，通过 COM 调用）
- Python 3.10+

```bash
pip install -r requirements.txt
```

## 启动

### 方式一：免安装 exe（推荐）

已随本仓库提供打包好的 **RT探伤委托单生成工具.exe**，由发布流程在每次代码变更时自动重新打包，与源码保持同步。下载后单独放到一个文件夹运行即可。

双击 exe 即可。首次启动需 10~15 秒解压内置模板。程序会在 exe 所在目录自动创建 `data/`（SQLite 数据库）和 `output/`（结果文件），重启不丢。

### 方式二：源码运行

双击 `启动工具.bat`，或命令行：

```bash
python app.py
```

启动后浏览器打开 **http://127.0.0.1:8765** 。加 `--no-browser` 可不自动打开浏览器。

启动脚本内若需指定 Python，请把 `python app.py` 改成你的解释器路径，例如：

```bat
"C:\path\to\python.exe" app.py
```

## 目录结构

```
app.py                      主程序、路由与数据库
features.py                 委托单 / 焊接记录 / 统计报表生成
sht3503.py                  SH/T 3503 J412/J413 标准表生成
templates/index.html        前端主页面
`templates/welder_qual.html`（焊工资质查询）
assets/                     运行所需模板（已脱敏）
data/                       运行时生成（SQLite 数据库等），不入库
output/                     运行时生成（结果文件），不入库
dist/RT探伤委托单生成工具.exe   免安装可执行程序
```

## 服务器部署

代码已预留服务端接口，通过环境变量配置：

| 环境变量 | 说明 | 默认值 |
| --- | --- | --- |
| `RT_TOOL_HOST` | 监听地址 | `127.0.0.1` |
| `RT_TOOL_PORT` | 端口 | `8765` |
| `RT_TOOL_SERVER_MODE` | 服务器模式 | `0` |
| `RT_TOOL_API_BASE` | API 前缀 | 空 |
| `RT_TOOL_DATA_DIR` | 数据目录 | `data/` |
| `RT_TOOL_OUTPUT_DIR` | 输出目录 | `output/` |
| `RT_TOOL_DB_PATH` | SQLite 路径 | `data/app.db` |
| `RT_TOOL_TEMPLATE` | 主模板路径 | `assets/template.xlsm` |
| `RT_TOOL_IMPORT_ROOTS` | 导入路径白名单（英文分号分隔） | 空 |

健康检查 `/api/health`，能力接口 `/api/capabilities`。

**Linux 部署说明**：Excel/Word COM 相关模块为 Windows 专用，需替换 `export_pdf_fast` 等 COM 调用为 LibreOffice headless 或服务端渲染方案；其余代码（Flask + SQLite + openpyxl + docx 模板填充）可直接使用。

## API 端点

由源码路由自动生成（2026-12-30 同步）：

| 方法 | 路径 |
| --- | --- |
| `GET` | `/welder-qual` |
| `GET` | `/api/weld-qual-data` |
| `GET` | `/api/health` |
| `GET` | `/api/capabilities` |
| `POST` | `/api/import` |
| `GET` | `/api/source` |
| `POST` | `/api/source/sync-codes` |
| `GET` | `/api/source/download` |
| `POST` | `/api/sync` |
| `GET` | `/api/template` |
| `GET` | `/api/settings` |
| `POST` | `/api/settings` |
| `GET` | `/api/welds` |
| `POST` | `/api/welds/assign` |
| `POST` | `/api/welds/clear` |
| `POST` | `/api/codes` |
| `GET` | `/api/task/<tid>` |
| `POST` | `/api/generate` |
| `GET` | `/api/gens` |
| `GET` | `/api/report-options` |
| `POST` | `/api/weld-record` |
| `POST` | `/api/reports` |
| `POST` | `/api/sht-generate` |
| `GET` | `/api/history` |
| `GET` | `/api/download/<path:name>` |
| `POST` | `/api/pkg/auto-fill` |
| `GET` | `/api/pkg/tables` |
| `POST` | `/api/pkg/tables/<table>` |
| `POST` | `/api/pkg/import-reference` |
| `POST` | `/api/pkg/browse` |
| `POST` | `/api/pkg/generate` |
| `GET` | `/api/pkg/packages` |

## 模板说明

- `assets/template.xlsm`：原 VBA 工作簿，用于读取「焊缝信息」列映射与「RT委托设置」默认值；示例值已替换为占位文字。
- `assets/焊接记录模板.xlsx`：焊接记录格式模板（页边距上 2.5cm、其余 2cm）。
- `assets/焊接数据库模板.xlsm`：供下载的录入模板。清空「焊缝信息」数据区，保留日报宏（DailyWeldReport）、「焊工信息」名单与「探伤详情」公式，打开即用。
- `assets/SHT3503—J4*.docx`：J412/J413 四张标准表模板，直接按原模板填充，列宽与字体保持不变。

## 许可

仅供内部工程资料整理使用。模板版权归原标准发布方所有。
