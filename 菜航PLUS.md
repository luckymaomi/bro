# 菜航 PLUS：熟练检查／机长年度／120-100 怎么监控

本文写清三项怎么盯、去哪拉数、字段怎么用。结构一律：规则 → 爬虫（curl）→ 实拉样例。同文已收入 `PRD.md` R-03 讨论纪要「十」。文内样例已于 2026-12-24 用局方／门户 Cookie 逐人实拉核对；120-100 转机型起算用桂宇博、小时反例用刘宇（另附 215056）；非转机型起算＝熟练检查 `CHECK_DATE` 再＋120 天。

Cookie 会过期，正文用占位符：`{CAAC_COOKIE}`（局方 `yzzzm; JSESSIONID; home`）、`{IEB_COOKIE}`（门户 IEB 会话）。局方与门户不要串用。

---

## 一、先分清盯什么

| 盯什么 | 周期／窗口 | 主要看哪 | 系统 |
| --- | --- | --- | --- |
| 熟练检查 | 每一型别约每 **6 个日历月** 一次；有**基准月** | 下次检查基准月是否临期／过期；签注 PC-CP／PC-PIC | 局方 FSOP |
| 机长年度 | 约每 **12 个日历月** 一次（一年做一次量级） | 下次检查日期是否临期／过期 | 局方 FSOP |
| 120 天 100 小时 | 起算日 **＋120 天**内飞满 **100 小时**（转机型起算＝本场；非转机型起算＝熟练检查日） | 起算日、截止日、窗口内 `sumFly`；样例桂宇博／刘宇 | 门户或局方起算＋局方小时 |

---

## 二、熟练检查：怎么监控

### 2.1 规则

1. 所飞每一型别，前 6 个日历月内完成一次。可结合定期复训。
2. **基准月**：熟练检查在基准月前后一个月内完成都有效，基准月本身不变。超基准月一个月以上未做或未通过，要重获后再检，基准月改成这次检查所在月。
3. 通过后签注：副驾驶 **PC-CP**；机长 **PC-PIC**（可带 Cat II／III，如 `PC-PIC(Cat III)`）。
4. 监控时：拉列表 → 看 `BASE_MONTH`（本次基准月）、`NEXT_MONTN`（下次基准月，约＋6 个月）、`CHECK_DATE`、`CHECK_TYPE`、`STATE`／`RESULT`。临期／过期用下次基准月相对今天判断；不要只看页面「状态」文案。

### 2.2 状态码（实拉）

| STATE | RESULT | 页面 |
| --- | --- | --- |
| 0 | 1 | 正常 |
| 2 | 1 | 过期（如旧记录何立军） |
| 3 | 0 | 不合格 |
| 4 | 空 | 未检查 |

### 2.3 去哪拉

- 接口：`POST https://fsop.caac.gov.cn/yzzzm/check/pc/list`
- 机长：`checkType=PC-PIC`，Referer `.../check/page/121jzsljc`
- 副驾驶：`checkType=PC-CP`，Referer `.../check/page/fjs`
- 建议 `rows=100`，看返回 `total` 翻页（全量约机长 300＋、副驾 200＋，以当次为准）

```bash
curl --url 'https://fsop.caac.gov.cn/yzzzm/check/pc/list' \
  -H 'Accept: application/json, text/javascript, */*; q=0.01' \
  -H 'Content-Type: application/x-www-form-urlencoded; charset=UTF-8' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Origin: https://fsop.caac.gov.cn' \
  -H 'Referer: https://fsop.caac.gov.cn/yzzzm/check/page/121jzsljc' \
  -b '{CAAC_COOKIE}' \
  --data-raw 'isDetail=N&archiveNo=&licenseNo=&regionId=&orgId=&pilotname=&checkType=PC-PIC&gqjgstate=&page=1&rows=100&sort=CHECK_DATE&order=desc'
```

副驾驶把 `checkType` 换成 `PC-CP`，Referer 换成 `.../fjs`。按人查时带 `pilotname=`（URL 编码）。

主要字段：`PILOTNAME`、`ARCHIVE_NO`（先 strip）、`LICENSE_NO`、`CHECK_DATE`、`CHECK_TYPE`、`AC_MODEL_ID_CN`（货航主看 B-777）、`BASE_MONTH`、`NEXT_MONTN`（接口拼写少一个 H）、`RESULT`、`STATE`、`EXAMINER`。日期多为毫秒时间戳，页面基准月常显示到年月。

### 2.4 样例核对（2026-12-24 实拉＝原文）

机长 PC-PIC（B-777，STATE=0 正常）：

| 姓名 | 档案号 | 检查日期 | 类型 | 基准月 | 下次基准月 |
| --- | --- | --- | --- | --- | --- |
| 何晓东 | 00010500 | 2026-10-28 | PC-PIC(Cat III) | 2026-09 | 2027-03 |
| 余俊 | 00016414 | 2026-12-09 | PC-PIC(Cat III) | 2026-11 | 2027-05 |
| 傅安 | 00000222 | 2026-09-28 | PC-PIC(Cat III) | 2026-09 | 2027-03 |
| 冀文龙 | 00017187 | 2026-09-25 | PC-PIC(Cat III) | 2026-09 | 2027-03 |
| 冯宁 | 00004685 | 2026-09-26 | PC-PIC(Cat III) | 2026-09 | 2027-03 |

过期样例：何立军，PIC／PA44，检查 2017-10-09，基准月／下次 2017-10，**STATE=2**。

副驾驶 PC-CP（均正常）：

| 姓名 | 档案号 | 检查日期 | 类型 | 基准月 | 下次基准月 |
| --- | --- | --- | --- | --- | --- |
| 贾生琨 | 01003463 | 2026-12-23 | PC-CP | 2026-12 | 2027-06 |
| 周艺阳 | 01011650 | 2026-12-23 | PC-CP | 2026-12 | 2027-06 |
| 朱珉君 | 00123871 | 2026-12-22 | PC-CP(Cat III) | 2026-12 | 2027-06 |
| 刘育辰 | 00114421 | 2026-12-20 | PC-CP(Cat III) | 2026-12 | 2027-06 |
| 谢旭纬 | 00114851 | 2026-12-19 | PC-CP(Cat III) | 2026-11 | 2027-05 |
| 吕博文 | 00121739 | 2026-12-18 | PC-CP | 2026-11 | 2027-05 |
| 傅燧旭 | 00120514 | 2026-12-17 | PC-CP(Cat III) | 2026-11 | 2027-05 |

---

## 三、机长年度：怎么监控

### 3.1 规则

1. 机长须在 **12 个日历月**内，在所飞一个型别上通过航线检查（含人工飞行、典型航路）。相当于机长岗位权利一年维护一次。
2. 监控看 `NEXT_DATE`／`NEXT_MONTN`（约检查日或基准起算后 **＋12 个月**），相对今天判临期／过期。
3. 逾期未做：补做一次机长年度航线检查才闭合。不合格：降巡航机长，再建约 50 小时／4 起落后重检；两次补训仍不过可退出机长。
4. 副驾驶一般不盯这一项（人表常见「／」）。

### 3.2 去哪拉

- 接口：`POST https://fsop.caac.gov.cn/yzzzm/check/others/list`
- `checkType=LINE`，`gqjg_state=0`，Referer `.../check/page/hxjc`

```bash
curl --url 'https://fsop.caac.gov.cn/yzzzm/check/others/list' \
  -H 'Accept: application/json, text/javascript, */*; q=0.01' \
  -H 'Content-Type: application/x-www-form-urlencoded; charset=UTF-8' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Origin: https://fsop.caac.gov.cn' \
  -H 'Referer: https://fsop.caac.gov.cn/yzzzm/check/page/hxjc' \
  -b '{CAAC_COOKIE}' \
  --data-raw 'isDetail=N&gqjg_state=0&licenseNo=&regionId=&orgId=&pilotname=&checkType=LINE&page=1&rows=100&sort=CHECK_DATE&order=desc'
```

主要字段：`PILOTNAME`、`CHECK_DATE`、`BASE_MONTH`、`NEXT_DATE`／`NEXT_MONTN`、`CHECK_LINE`（航线）、`EXAMINER`、`RESULT`（1＝通过）、`LICENSE_NO`。

### 3.3 样例核对（2026-12-24 实拉＝原文）

| 姓名 | 检查日期 | 基准月 | 下次检查 | 航线 | 结果 |
| --- | --- | --- | --- | --- | --- |
| 田先进 | 2026-12-23 | 2026-11 | 2027-11-10 | 浦东-洛杉矶 | 通过 |
| 陆飞 | 2026-12-22 | 2026-11 | 2027-11-12 | 广州-安克雷奇 | 通过 |
| 钱树桐 | 2026-12-13 | 2026-12 | 2027-12-13 | 广州-重庆 | 通过 |
| 李杰 | 2026-12-12 | 2026-11 | 2027-11-06 | 芝加哥-广州 | 通过 |
| 郭岛 | 2026-12-04 | 2026-12 | 2027-12-04 | CAN-HAN | 通过 |
| 刘作炫 | 2026-12-02 | 2026-12 | 2027-12-02 | JFK-CAN | 通过 |

---

## 四、120 天 100 小时：怎么监控

### 4.1 规则

1. **谁盯：** **转机型与非转机型都要盯** 120 天／100 小时；差别只在**起算日从哪取**。
2. **起算（分两路）：**
   - **转机型：** 本场模拟机检查合格日（门户课表「**时间**」列里，本场相关课次的**最晚一天**；不用「填单日期」）。样例见 4.5 桂宇博。
   - **非转机型：** 以**熟练检查的检查日期**为准（局方 PC 列表字段 **`CHECK_DATE`**），不要用基准月 `BASE_MONTH`／下次基准月 `NEXT_MONTN` 当起算。起算＝该次熟练检查日。
3. **窗口：** 起算日再加 **120 天**（不是加 119）。例：起算 1 月 1 日 → 截止按＋120 天计。非转机型＝熟练检查 `CHECK_DATE`＋120 天。
4. **达标：** 窗口内航线飞行经历不少于 **100 小时**。不够 → 先模拟机熟练检查，再重新开一扇 120 天／100 小时（重建后起算跟新的熟练检查日或本场日，按当次路径）。
5. **怎么盯：** 按人判转机型／非转机型 → 取对应起算日并**记下来** → 算截止日 → 局方按起止日合计飞行，看 `sumFly` 是否 ≥100 小时。
6. **要落盘的字段（每人一扇窗）：** 路径（转机型／非转机型）、起算日来源、起算日、截止日（起算＋120）、`sumFly`、是否达标。

### 4.2 非转机型：从熟练检查取起算（爬虫）

与第二节同一接口：`POST .../yzzzm/check/pc/list`（机长 `PC-PIC`，副驾 `PC-CP`）。按人筛出当次有效／需盯的那条熟练检查，读：

| 字段 | 用途 |
| --- | --- |
| `CHECK_DATE` | **起算日**（非转机型 120-100 只用这一格） |
| `BASE_MONTH`／`NEXT_MONTN` | 熟练检查周期盯控用；**不当**本窗起算 |
| `STATE`／`RESULT` | 未通过／不合格则先按熟练检查规则处理，再谈本窗 |

算窗：`起算日 = CHECK_DATE`，`截止日 = CHECK_DATE + 120 天`，再走 4.4 的 `findPilotFlyTotal`。

示例写法（把检查日换成该人实拉的 `CHECK_DATE`）：

```text
非转机型某人  CHECK_DATE=2026-06-15
→ 起算 2026-06-15
→ 截止 2026-06-15＋120 天＝2026-10-13
→ findPilotFlyTotal(startDate=2026-06-15, endDate=2026-10-13) 看 sumFly≥100
```

（具体姓名样例可按主人点名再实拉补表；算法与字段以上为准。）

### 4.3 转机型：门户找本场、取最晚「时间」

列表：

```bash
curl --url 'https://ieb.csair.com/newieb/basics/trainResultList' \
  -H 'Accept: text/html, */*; q=0.01' \
  -H 'Content-Type: application/x-www-form-urlencoded; charset=UTF-8' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Origin: https://ieb.csair.com' \
  -H 'Referer: https://ieb.csair.com/index/index' \
  -b '{IEB_COOKIE}' \
  --data-raw 'staffNum={工号}&trainName='
```

课名常见：

| 情形 | 列表课名 |
| --- | --- |
| 新副驾本场 | `模拟机本场训练（副驾驶转机型）` |
| 新机长本场 | `模拟机本场训练（机长转机型）` |
| 老机长本场嵌在转机型里 | `机长转机型`（类型＝模拟机），要点开详情看课次 |

详情（列表点「查看」后）：

```bash
curl --url 'https://ieb.csair.com/newieb/simulation/showZhftcTrainingClassDetailList?staffNum={工号}&yearPlanId={从列表来}&classBookedId={从列表来}&trainName={URL编码课名}&ifTheory=0' \
  -H 'Accept: text/html, */*; q=0.01' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Referer: https://ieb.csair.com/index/index' \
  -b '{IEB_COOKIE}'
```

### 4.4 局方：窗口内小时（爬虫）

先查人得 `pilotId`：

```bash
curl --url 'https://fsop.caac.gov.cn/yzzzm/rygl/queryPilotByParamForPage' \
  -H 'Accept: application/json, text/javascript, */*; q=0.01' \
  -H 'Content-Type: application/x-www-form-urlencoded; charset=UTF-8' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Origin: https://fsop.caac.gov.cn' \
  -b '{CAAC_COOKIE}' \
  --data-raw 'archiveNo=&idCode=&regionId=&nationality=&pilotname={URL编码姓名}&orgId=&licenseType=&medicalStatus=0&copType=&page=1&rows=10&sort=archiveNo&order=asc'
```

再合计（`type=OPER`，起止＝起算日～起算日＋120 天；起算来自本场或 `CHECK_DATE`）：

```bash
curl --url 'https://fsop.caac.gov.cn/yzzzm/rygl/findPilotFlyTotal' \
  -H 'Accept: application/json, text/javascript, */*; q=0.01' \
  -H 'Content-Type: application/x-www-form-urlencoded; charset=UTF-8' \
  -H 'X-Requested-With: XMLHttpRequest' \
  -H 'Origin: https://fsop.caac.gov.cn' \
  -b '{CAAC_COOKIE}' \
  --data-raw 'pilotId={pilotId}&type=OPER&startDate={起算日}&endDate={截止日}'
```

监控以返回里的 **`sumFly`** 为准（是否 ≥100 小时）。

### 4.5 实拉样例：桂宇博（转机型·本场起算）

**角色：** 副驾驶转机型 → 用「模拟机本场训练（副驾驶转机型）」取起算日。  
**工号：** `298838`  
**爬：** `trainResultList` + 详情 `showZhftcTrainingClassDetailList`（yearPlanId=`S2001530129876127744`，classBookedId=`S2001530100339838976`，trainName＝模拟机本场训练（副驾驶转机型））

列表命中（2026-12-24 实拉）：

| 序号 | 来源 | 列表日期 | 机型 | 课名 | 类型 |
| --- | --- | --- | --- | --- | --- |
| 7 | 门户 | 2026-03-08 | 777 | 模拟机本场训练（副驾驶转机型） | 模拟机 |

详情课次（看「时间」列，不看填单日期）：

| 填单日期 | 时间 | 表单名称 | 课号 | 课程类型 | 教员 |
| --- | --- | --- | --- | --- | --- |
| 2026-03-09 15:49 | 2026-03-08 16:00~20:00 | B777模拟机本场训练（副驾驶转机型）_第18课 | 18 | 训练课 | 程春林(181681) |
| 2026-03-11 23:46 | **2026-03-09 16:00~20:00** | B777模拟机本场训练（副驾驶转机型）_第18课 | 18 | 训练课 | 程春林(181681) |

**监控结论：** 起算日＝**2026-03-09**；截止日＝2026-03-09＋120 天＝**2026-07-07**；再拿局方 `findPilotFlyTotal`（startDate=2026-03-09，endDate=2026-07-07）看 `sumFly` 是否满 100 小时。

### 4.6 实拉样例：刘宇（小时是否达标／反例）

**角色：** 机长侧 120-100；本场按「模拟机本场训练（机长转机型）」取日（原文末课到 2026-02-18），再用局方合计小时。  
**局方：** 姓名查人 → `pilotId=23367`，档案 `00022475`，公司南货航，执照类型航线运输驾驶员执照。

查人实拉要点：

| 字段 | 值 |
| --- | --- |
| pilotname | 刘宇 |
| pilotId | 23367 |
| archiveNo | 00022475 |
| chineseOrg | 中国南方航空货运有限公司 |

小时合计爬虫（窗口＝本场起算～＋120 天）：

```bash
# 先 pilotname=刘宇 拿到 pilotId=23367，再：
--data-raw 'pilotId=23367&type=OPER&startDate=2026-02-18&endDate=2026-06-18'
```

2026-12-24 实拉返回：

| 字段 | 值 | 监控怎么用 |
| --- | --- | --- |
| sumFly | **91小时36分钟** | 主指标；＜100 → **未达标** |
| sumLand | 4 | 着陆次数，不替代小时 |
| captionTimes | 36小时59分钟 | 勿当 sumFly |
| spicTotalTime | 0小时0分钟 | 勿当 sumFly |

**监控结论：** 窗口 2026-02-18～2026-06-18 内 `sumFly` 未满 100 小时 → 120-100 **未闭合**（反例）。告警应指向：未满小时／须熟练检查后重建窗口（按规则办理）。

### 4.7 补充样例：机长转机型嵌本场（工号 215056）

列表课名「机长转机型／模拟机」；详情最晚「时间」**2024-05-31**（第19课）→ 起算 2024-05-31。用于对照「老形态本场不单独叫模拟机本场训练」时怎么取日。

---

## 五、日常监控顺序（可照做）

1. **熟练：** 局方拉 PC-PIC／PC-CP 全员（或按人）→ 滤 B-777 → 用下次基准月盯临期／过期；看 STATE／RESULT。样例见第二节表。非转机型 120-100 的起算也从这里的 `CHECK_DATE` 取。
2. **机长年度：** 局方拉 LINE → 用下次检查日盯一年窗；RESULT≠通过单独告警。样例见第三节表。
3. **120-100：**  
   - 转机型起算：门户按人（如桂宇博 298838）找本场课 → 详情最晚「时间」；  
   - 非转机型起算：局方熟练检查同一人记录的 **`CHECK_DATE`**（检查日期再＋120）；  
   - 两种都记：路径、起算日、截止日（＋120）、再局方 `findPilotFlyTotal` 看 `sumFly`≥100（小时反例见刘宇）。  
4. Cookie 失效就重新登录复制；过程响应可落 `_tmp/`，完整会话不要写进仓库正文。

---

## 六、修订

| 日期 | 说明 |
| --- | --- |
| 2026-12-24 | 初写数据源；删截图与完整 Cookie。 |
| 2026-12-24 | 逐人实拉原文样例全部对齐；改成「怎么监控」在前；STATE=2＝过期；去掉外指套话。 |
| 2026-12-24 | 120-100 单列桂宇博（起算）／刘宇（小时反例）完整「规则＋爬虫＋实拉」；补充 215056。 |
| 2026-12-24 | 钉非转机型也盯 120-100：起算＝熟练检查 `CHECK_DATE`＋120；与转机型本场起算分两路；落盘字段写入规则。 |
