# FX 汇率邮件

从中銀香港（BOCHK）抓取牌价及非主要货币汇率表 PDF，按 TFISF Excel 公式
计算自定义汇率，生成 xlsx 附件并通过 Microsoft Graph 发送汇率报告邮件。
只发给 `BOC_RECIEVER`（抄送 `BOC_CC`），不再抓取 HKEx 印花税率。

自定义汇率中的 `USD/KRW` 来自 BOCHK「非主要貨幣兌美元匯率表」
（`https://www.bochk.com/dam/rmbservice/Ratesheet_ENG.pdf`）：PDF 牌价口径为
1 USD 兑换若干韩元（如 1314.15），Bid/Ask 同值；生效日期取 PDF 上的
`Effective Date`。该币对需在 `RATE_PAIRS` 中配置才会写入表格。
该 PDF 原件会保存为 `temp/Ratesheet_ENG_<YYYYMMDD>.pdf`，并作为附件随汇率邮件
一起发送；同日运行复用，不重复下载。

韩币汇率统一加 5% buffer（`KRW_BUFFER = 0.05`，方向为韩币贬值）：
`KRW/HKD` 的 Buy/Sell 乘以 0.95，`USD/KRW` 的 Buy/Sell 乘以 1.05。
buffer 已并入 `MARKDOWN_FACTORS`，邮件「计算过程」列会直接显示生效因子。
已有当日快照时不会重算，需 `--no-reuse` 或 `--force` 才会按新因子重新生成。

## 用法

```bash
uv run fxmail                       # 默认流程（见「默认流程」）
uv run fxmail --date 20260930       # 默认流程，指定日期
uv run fxmail --upload-smb 20260930 # 只上传 SMB，不发邮件
uv run fxmail --no-reuse            # 忽略当日缓存，强制重新抓取 BOCHK
uv run fxmail --resend-mail         # 复用当日缓存，跳过全部上传，只重发 BOC 汇率邮件
uv run fxmail --log-level DEBUG     # 排障：输出调试级别日志
uv run fxmail --sftp-tree           # 只列出 SFTP 根目录第一层后退出（不发邮件）
uv run fxmail --sftp-tree 20261009 --sftp-depth 2
uv run baserate-update              # 单独更新利率 → 上传 SFTP → 每次发完成播报
uv run baserate-update -d 20261009 --force  # 指定日期、强制生成并上传
uv run fis-standard-fx              # 从 temp 快照原始牌价生成 FIS 表并上传共享盘
uv run fis-standard-fx --fresh      # 先抓 BOCHK 写回当日快照，再生成 FIS 表并上传
uv run fis-standard-fx -d 20261009 --force  # 指定日期、覆盖共享盘同名文件
```

## 单独生成 FIS 标准汇率表（uv run fis-standard-fx）

独立命令，默认**不抓 BOCHK**，从 `temp/custom_snapshot_<YYYYMMDD>.json` 读取当日
BOCHK 四类原始牌价（由 `fxmail` 默认流程或 `fis-standard-fx --fresh` 写入），在内存
中按 `templates/FIS_Standard_FX.xlsx` 格式生成 `FIS_Standard_FX_<YYYYMMDD>.xlsx`
（不落本地 FIS xlsx），上传到**两个 SMB**（远端均不按日期分层，固定为
`<目录>/<文件名>`）。快照不存在或缺少原始牌价时直接报错，不回退抓取、不上传；
加 `--fresh` 才去 BOCHK 抓取并把四类原始牌价写回当日快照供后续默认运行复用：
  1. FIS 专用 SMB（后缀 `_FIS` 凭据）：`<SMB_REMOTE_DIR_FIS>/<文件名>`；
  2. MO 备份 SMB（后缀 `_MO` 凭据）：`<SMB_REMOTE_DIR_MO>/<文件名>`，远端目录
     缺省沿用 `SMB_REMOTE_DIR`；不再同步到无后缀默认 SMB。

不写自定义汇率表 / 截图 / PDF 原件，不发邮件（仅 `--fresh` 更新当日快照中的原始牌价）。表格按
`From Ccy / To Ccy / Rate`：每个 `RATE_PAIRS` 币对正向用 BOCHK 客户卖出价 (Bid/F)、
不加任何 markup/markdown，并紧跟一条反向行（如 `HKD/USD = 1 / 客户买入价(Ask/H)`，
四舍五入保留 5 位小数）。FIS 专用凭据在 `.env` 中用后缀 `_FIS` 配置：
`SMB_USERNAME_FIS`、`SMB_PASSWORD_FIS`、`SMB_SHARE_FIS`、`SMB_REMOTE_DIR_FIS`，
服务器沿用 `SMB_SERVER`（可另设 `SMB_SERVER_FIS` 覆盖）；MO 备份凭据用后缀 `_MO`
配置：`SMB_USERNAME_MO`、`SMB_PASSWORD_MO`、`SMB_SHARE_MO`（兼容 `SMB_SHARE_M`），
服务器沿用 `SMB_SERVER`（可另设 `SMB_SERVER_MO` 覆盖），远端目录可另设
`SMB_REMOTE_DIR_MO`（缺省沿用 `SMB_REMOTE_DIR`）。无后缀 `SMB_*` 仍供默认流程
的自定义汇率上传使用，但不再接收 FIS 文件。
两个目标分开独立处理：远端已存在同名文件即跳过、不覆盖（仅 `--force` 时覆盖），
一个目标失败不影响另一个，各自单独报错并以退出码 1 结束（成功的目标照常上传，
失败目标发企业微信通知，`--no-wechat` 关闭）。有关键数据异常时不上传。支持
`--date`/`-d`、`--fresh`、`--force`、`--no-wechat`、`--log-level`、`--log-dir`。

默认流程 `uv run fxmail` 也会生成同一 FIS 标准汇率表并上传到上述两个 SMB（已存在
则跳过，`--force` 覆盖）；FIS 上传失败单独报错告警，不阻断 BOCHK 汇率主流程上传与发邮件。

## 单独更新利率 + 上传 SFTP（uv run baserate-update）

独立命令，只处理港元最优惠利率，不抓 BOCHK 牌价、不发邮件、不上传 SMB：

1. 重新抓取 BOCHK 港元最优惠利率，与历史快照中最近一次利率比较。生成/上传决策以「运行前 `temp/base_rate<yymmdd>.xlsx` 是否已存在」为准（本地当日文件即「今天已跑过」的标记）：
   - **本地当日文件不存在**：只有利率与历史相比有变化（或指定 `--force`）时才生成当日 `base_rate<yymmdd>.xlsx`、把利率合并写入当日快照并上传到 SFTP 的 `<SFTP_DIR>/<YYYYMMDD>/`；**利率未变化则不生成、不上传**，远端同名文件也不动；远端已存在同名文件时仅在 `--force` 时覆盖；
   - **本地当日文件已存在**（今天已跑过一次）：删除 SFTP 上当日 `base_rate<yymmdd>.xlsx`（清除待处理标记），**不再上传**，避免下游（恒生）误以为还有待处理利率；远端本就没有该文件时也算成功、无需删除。此分支只读取利率供播报，**不生成/改写本地文件、不写当日快照**，日志开头即标明「本次动作=删除SFTP当日文件(不上传)」，不会再出现误导性的「生成 base_rate」记录。
2. **`--force`** 只影响「上传分支」：强制生成并覆盖 SFTP 同名文件；不改变「当日已跑过则删除、不上传」的判定。
3. **播报用 `send_finish`（`FINISH_REPORT_WEBHOOK_KEY`），同日未变化只播一次**：
   - 本地当日文件不存在（可能上传）：利率未变化发「监控中银汇率未变化（X%）」（实际未上传），利率变化发「监控中银利率变化：X%，前值Y%，已上传sftp等待恒生同步」；
   - 删除分支（当日已跑过）：结尾改为「恒生已同步」——变化发「监控中银利率变化：X%，前值Y%，恒生已同步」，未变化发「监控中银汇率未变化（X%），恒生已同步」，不再声称本次上传；
   - **同日去重**：`send_finish` 成功后会把完整文案写入当日日志（`[FX] 利率完成播报已发送: ...`）。若当日日志已有「监控中银汇率未变化」的发送记录，且本次抓取利率仍未变化，则跳过播报，不再重复发送；利率一旦变化仍照常播报。

   首次运行无历史利率时不播报。失败用 `send_error`（`ERROR_REPORT_WEBHOOK_KEY`）发错误告警；`--no-wechat` 关闭所有企业微信通知。

未配置 SFTP（`SFTP` / `SFTP_USER`）或未配置 `FINISH_REPORT_WEBHOOK_KEY` 会按失败处理并以退出码 1 结束，不做静默兜底。支持 `--date`/`-d`、`--force`、`--no-wechat`、`--log-level`、`--log-dir`。

## SFTP 上传

`fxmail` 给 BOC_RECIEVER 发汇率邮件时，同时把该 Excel 上传到 SFTP；
港元最优惠利率表 `base_rate<yymmdd>.xlsx` 由独立的 `baserate-update` 命令生成并
上传到同一日期目录（`fxmail` 不处理利率）。两者可能出现在同一目录下：

```
<SFTP_DIR>/<YYYYMMDD>/自定义汇率<yymmdd>.xlsx     # fxmail 上传
<SFTP_DIR>/<YYYYMMDD>/base_rate<yymmdd>.xlsx       # baserate-update 上传
```

例如 `FX_Rates/20261009/自定义汇率261009.xlsx`（目录不存在会自动创建）。
`base_rate` 表的字段、取值规则与历史利率来源见上文「单独更新利率 + 上传 SFTP」。

**远端已存在同名文件时默认跳过，不覆盖**。`--force` 会强制重抓 BOCHK（获取时间刷新），并覆盖 SMB / SFTP 上的自定义汇率：

```bash
uv run fxmail --upload-sftp 20261009                    # 已存在则跳过
uv run fxmail --upload-sftp 20261009 --force            # 覆盖自定义汇率
uv run fxmail --upload-smb 20261009 --force             # 强制覆盖 SMB 同名文件
uv run fxmail --force                                   # 默认流程强制覆盖 SMB，照常发邮件+传 SFTP
uv run baserate-update -d 20261009 --force              # 强制覆盖 base_rate
```

`--force` 对默认流程、`--upload-smb` 中的 SMB 上传，以及默认流程、`--upload-sftp`
中的 SFTP 上传都生效；不加时 SMB 仍按同大小跳过。注意默认流程下强制覆盖 SMB
会被视为本轮新上传，因此会照常发邮件并同步上传 SFTP。

| 环境变量 | 说明 |
| --- | --- |
| `SFTP` | SFTP 地址 `host[:port]`，如 `10.202.5.244:2022`（端口默认 22） |
| `SFTP_DIR` | SFTP 根目录，如 `FX_Rates` |
| `SFTP_USER` | 登录用户名 |
| `SFTP_PWD` | 登录密码 |

未配置 `SFTP` / `SFTP_USER` 时跳过上传；上传失败只记日志并发企业微信通知，不影响已发出的邮件。

### 查看 SFTP 目录树

```bash
uv run fxmail --sftp-tree                     # 整个 SFTP 根目录的第一层
uv run fxmail --sftp-tree FX_Rates            # 只看 FX_Rates 这一层
uv run fxmail --sftp-tree /FX_Rates --sftp-depth 2   # 需要更深层时显式指定
```

不带 PATH 时从整个 SFTP 根目录（登录后的默认目录，通常为 `/`）开始，**不套用 `SFTP_DIR`**；
默认层级由 `sftp_upload.DEFAULT_TREE_DEPTH` 决定（当前 4），需要更深/更浅时用 `--sftp-depth N` 覆盖。
`--sftp-tree` 只连 SFTP 打印目录后即退出，不抓汇率也不发邮件；文件名后附带大小与修改时间。

## 默认流程（uv run fxmail）

`uv run fxmail` 不带参数时执行（`--upload-smb YYYYMMDD` 是它的「只上传、不发邮件」版本）：

1. **当天还没抓取过**（`temp/` 里没有当天 Excel）：抓取 **BOCHK 牌价及非主要货币汇率表 PDF**，先生成一份 `temp/FIS_Standard_FX_<YYYYMMDD>.xlsx`（按 `templates/FIS_Standard_FX.xlsx` 格式，`From Ccy / To Ccy / Rate`；每个 `RATE_PAIRS` 币对正向用 BOCHK 客户卖出价 (Bid/F)、不加任何 markup/markdown，并紧跟一条反向行如 `HKD/USD = 1 / 客户买入价(Ask/H)`（四舍五入保留 5 位小数）；同时上传到上述 FIS 与 MO 两个 SMB（两目标分开处理、已存在跳过），不随邮件发送），再生成自定义汇率 Excel。本流程**不抓港元最优惠利率、不生成 `base_rate`**（由 `baserate-update` 命令单独处理）；
2. **已配置 SMB**：把当天已抓取的汇率 Excel 上传到 `<SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/`，**远端已存在同大小同名文件时跳过，不重复上传**（`--force` 时强制覆盖）；大小不一致才重新上传；
3. **按「没有上传过的才发邮件」发邮件**：自定义汇率**上传后就发一封邮件给 `BOC_RECIEVER`**（抄送 `BOC_CC`），附件为自定义汇率 xlsx、BOCHK 截图与汇率表 PDF，并把 xlsx 发往 SFTP；**已经上传过（本轮跳过）就不发**；
4. **未配置 SMB**：只在本地生成 Excel，不上传；此时本地文件按「未上传过」处理，照常发邮件。

每次给 `BOC_RECIEVER` 发完汇率邮件后，会从 Graph 已发送邮件取回该邮件原件，保存为 `汇率报告_<YYYYMMDD>.eml` 上传到 MO 共享盘的 `SMB_REMOTE_DIR_MO`（覆盖同名文件，保证是最新一封；取回或上传失败会记日志、发企业微信告警并以退出码 1 结束，不做静默兜底）。

只想重发邮件时用 `uv run fxmail --resend-mail`：复用当日快照 / Excel / 截图 / PDF，跳过 SMB 自定义汇率、FIS/MO 共享盘与 SFTP 上传，直接给 `BOC_RECIEVER` 重发汇率邮件并照常备份 .eml 到 MO（同日可重复执行，不影响 SFTP 下游）。要求当日已有快照与自定义汇率文件（即已正常跑过一次），且与 `--force` / `--no-reuse` 互斥，否则报错退出码 1。

任一文件上传失败都会记日志、发企业微信通知并以退出码 1 结束，不做静默兜底；BOCHK 等关键数据异常时不上传、不发汇率邮件（给 `BOC_RECIEVER` 发错误报告），退出码 1。

| 环境变量 | 说明 |
| --- | --- |
| `SMB_SERVER` | 服务器地址，可写 `10.202.5.244` / `10.202.5.244/FX_Rates` / `\\10.202.5.244\FX_Rates` |
| `SMB_SHARE` | 共享名（`SMB_SERVER` 中未带共享名时必填），如 `FX_Rates` |
| `SMB_REMOTE_DIR` | 共享内的根目录，如 `FX_Rates/import`（缺省表示共享根目录） |
| `SMB_USERNAME` | 登录用户名 |
| `SMB_PASSWORD` | 登录密码 |

远端布局为 `<SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/<文件名>`，例如 `FX_Rates/2026/20261009/自定义汇率261009.xlsx`（目录不存在会自动创建）。

同日复用：自定义汇率与截图都进当日快照（`temp/custom_snapshot_yyyymmdd.json`），同日第二次及以后的运行不重复抓取、不重复改写 Excel（文件字节稳定，「已上传」判断才可靠）。港元最优惠利率由 `baserate-update` 记录到同一快照的 `prime_rate_data` 字段，`fxmail` 写快照时会保留该字段、不会抹掉利率记录。

## 日志

所有模块统一通过 `log_setup.py` 输出日志：

- 控制台（stdout）+ 文件 `logs/fx_YYYYMMDD.log`，UTF-8，单文件 5MB 轮转、保留 10 份
- 第三方库（requests / urllib3 / playwright 等）默认只输出 WARNING 以上

可用环境变量或命令行参数调整：

| 配置 | 环境变量 | 命令行参数 | 默认值 |
| --- | --- | --- | --- |
| 日志级别 | `LOG_LEVEL` | `--log-level` | `INFO` |
| 日志目录 | `LOG_DIR` | `--log-dir` | `./logs` |
| 文件名前缀 | `LOG_FILE_PREFIX` | - | `fx` |

在代码里使用：

```python
from log_setup import get_logger

logger = get_logger(__name__)
logger.info("...")
```
