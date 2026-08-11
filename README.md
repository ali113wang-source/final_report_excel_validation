# 菲律宾 CIC 最终上报 Excel 校验工具

用于校验菲律宾 CIC 最终上报 Excel 文件的结构、字段格式、固定值、字典值、重复数据、跨记录关联及基础业务逻辑。工具直接读取 Excel，不依赖数据库，并支持命令行校验和本地 Web 页面上传校验。

## 功能概览

- 读取 `.xlsx` / `.xlsm` 文件，默认校验 `DATA` Sheet。
- 按 `HD`、`ID`、`CI`、`FT` 四类 Record Type 分段处理。
- 校验必需表头、记录数量、上报日期和字段前后空格。
- 校验用户身份信息、姓名、地址、证件、手机号及用户编号唯一性。
- 校验合同状态、日期关系、金额、期数、余额和逾期数据。
- 校验 ID 与 CI 的用户关联关系，以及 FT 记录总数。
- 在控制台或网页展示校验汇总，并可导出失败明细 CSV。

完整业务规则文案见 [`phl_final_report_check_rule.json`](phl_final_report_check_rule.json)。

## 环境要求

- Python 3.9+
- `openpyxl`
- `Flask`（仅使用 Web 页面时需要）

建议在虚拟环境中安装依赖：

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install openpyxl flask
```

## 命令行使用

基础用法：

```bash
python phl_final_report_check_main.py "/path/to/final_report.xlsx"
```

指定上报日期并导出异常明细：

```bash
python phl_final_report_check_main.py "/path/to/final_report.xlsx" \
  --report-date 2026-06-30 \
  --failures-csv "/tmp/phl_final_report_failures.csv"
```

可用参数：

| 参数 | 说明 |
| --- | --- |
| `excel_path` | 必填，待校验 Excel 文件路径 |
| `--sheet` | 待校验 Sheet，默认 `DATA` |
| `--report-date` | 上报月份最后一天，支持 `YYYY-MM-DD` 或 `DDMMYYYY`；不传时从 `HD.File Reference Date` 推断 |
| `--failures-csv` | 可选，失败明细 CSV 输出路径 |
| `--max-samples-per-rule` | 每条规则最多保留的异常样例数，默认 `200`，`0` 表示不限制 |
| `--show-samples` | 控制台展示的异常样例数，默认 `5` |

程序退出码：

- `0`：校验通过，未发现异常。
- `1`：校验完成，但发现异常。
- `2`：输入文件不存在。

## Web 页面使用

仅供当前电脑访问时，启动本地页面：

```bash
python phl_final_report_excel_web.py --host 127.0.0.1 --port 5010
```

浏览器访问：

```text
http://127.0.0.1:5010
```

`127.0.0.1` 是所有电脑通用的本机回环地址，不属于公司或家庭局域网的固定网段。它只能从启动服务的这台电脑访问，并且切换 Wi-Fi、网线或 VPN 后仍然不变。

如果需要让同一局域网中的其他电脑访问，可监听所有本机网络接口：

```bash
python phl_final_report_excel_web.py --host 0.0.0.0 --port 5010
```

其他电脑应使用启动服务电脑当时的局域网 IP，而不是访问 `0.0.0.0`：

```text
http://<本机局域网IP>:5010
```

例如本机 IP 为 `192.168.1.50` 时，访问地址为 `http://192.168.1.50:5010`。局域网 IP 由当前网络动态分配，切换公司网络、家庭网络或 VPN 后可能发生变化，因此 README 不写死具体网段。

页面支持上传 `.xlsx` 和 `.xlsm` 文件，单个文件最大 1 GB。校验完成后会展示：

- HD、ID、CI、FT 记录数量；
- 失败总数和失败规则数；
- ID 用户异常汇总；
- CI 资产数量、金额和合同状态指标；
- 异常样例及失败明细 CSV 下载入口。

上传文件和结果暂存在 `/tmp/phl_final_report_excel_web/`，可能被操作系统定期清理。Web 服务没有登录鉴权，仅建议用于本机或可信网络；如监听 `0.0.0.0`，请确认防火墙、网络环境和访问范围均受控。

## 主要校验范围

### 全局及 HD / FT

- `DATA` Sheet 和各 Record Type 表头完整性。
- HD、FT 必须各有一条记录，ID、CI 至少各有一条记录。
- Provider Code 固定为 `PF019920`。
- HD / FT 文件日期与上报日期一致。
- FT 的 `No. of records` 等于 ID 记录数与 CI 记录数之和。

### ID 用户信息

- Provider Subject No 必填、为非负整数且唯一。
- Title、Gender、出生日期、国籍、居民状态和婚姻状态等字段规则。
- 姓名必填、长度、占位值、连续空格、数字及后缀误填检查。
- 地址类型、地址内容、占位值、纯数字及特殊 Unicode 字符检查。
- Identification / ID 证件组合、格式和重复性检查。

### CI 合同及资产信息

- Provider Subject No 必须能关联到 ID 记录。
- Provider Contract No 必填且唯一。
- 合同状态、币种、合同类型、交易类型和付款方式等固定值或字典值。
- 合同开始、申请、计划结束、实际结束、首次及末次付款日期关系。
- 放款金额、还款金额、剩余期数、余额、逾期期数和逾期金额逻辑。
- AC、CA、CL 不同合同状态下的结清和余额规则。

## 项目结构

```text
.
├── phl_final_report_check_main.py          # 推荐的命令行统一入口
├── phl_final_report_excel_web.py           # 本地 Web 页面入口
├── phl_final_report_excel_validator.py     # Excel 解析与校验调度
├── phl_final_report_check_config.py        # 默认配置和必需表头
├── phl_final_report_check_common.py        # 公共校验逻辑
├── phl_final_report_check_module1_2_5.py   # 全局、HD、FT 规则
├── phl_final_report_check_module3_id.py    # ID 用户信息规则
├── phl_final_report_check_module4_ci.py    # CI 合同及资产规则
├── phl_final_report_check_module6_output.py # 结果汇总与 CSV 输出
└── phl_final_report_check_rule.json        # 完整规则中文说明
```

## 注意事项

- 日期字段按业务规则使用 `DDMMYYYY`；命令行 `--report-date` 也支持 `YYYY-MM-DD`。
- Excel 中的实际字段名应与各 Record Type 的表头定义一致。
- Web 页面会将上传文件临时保存到本机，使用真实业务数据时请遵守数据安全要求。
- 校验发现异常并不表示程序运行失败；自动化脚本中请根据退出码区分“校验异常”和“执行错误”。
