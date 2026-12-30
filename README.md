# 大树口碑助手

把大众点评、美团的中差评自动变成门店能执行的整改任务：每天下载评价 → AI 分类并给出整改方法 → 在钉钉群 @ 店长 → 记入执行台账 → 汇总给管理层。

服务对象：大树餐厅（上海艺森餐饮管理有限公司），约 35 家门店。

## 当前进度（2026-11-11）

| 模块 | 状态 |
|---|---|
| 评价自动下载（点评 + 美团，全部门店，T-1） | ✅ 已上线，服务器每天 09:30 运行 |
| 经营宝登录过期 → 钉钉私聊发二维码 → 扫码继续 | ✅ 已上线，支持多人接收 |
| 中差评 AI 分类、整改方法、截止时间、申诉判断（第一期） | ✅ 测试模式运行中（发到测试群，不 @ 店长） |
| 执行台账（服务器 SQLite + CSV） | ✅ 已上线 |
| 每日汇总（数字可对账） | ✅ 已上线 |
| 正式派发给店长 | ⏳ 等门店人员名单 |
| 第二期：店长回传凭证、验收、逾期升级、自动核验回复与申诉 | 📋 待开发 |
| 企业知识库（让整改方法基于公司自己的标准） | 📋 方案阶段 |

详细进度、已做的决定和待办见 [docs/STATUS.md](docs/STATUS.md)。

## 目录

```
server/      服务器版（Ubuntu 22.04，Python 3.10），生产环境运行的就是这里
  review_bot.py   下载评价 + 经营宝扫码登录 + 钉钉企业应用机器人（私聊）
  phase1.py       中差评 AI 分类 + 派发 + 台账 + 汇总
  run.sh          下载（在虚拟显示器里跑浏览器）
  process.sh      处理中差评
  daily.sh        每日任务 = run.sh && process.sh（定时任务调用）
  install.sh      首次安装      update.sh  已安装后的升级
  setup_cron.sh   设置每天运行时间
  .env.example    配置模板（真实 .env 不进仓库）
mac/         早期的 Mac 版下载脚本（借用本机 Chrome，已被服务器版取代，留作备用）
templates/   门店人员名单模板（业务填写后放到服务器 config/）
assets/      机器人图标、消息预览图
tests/       模拟通义千问和钉钉接口的本地测试
docs/        项目状态、接口说明、项目排期页面
```

## 架构

```
cron 09:30 → daily.sh
  ├─ run.sh → review_bot.py
  │    Playwright + Chromium（xvfb 虚拟显示器，持久化登录 chrome-profile/）
  │    打开经营宝评价页 → 在页面内调用评价列表接口（页面安全组件自动加签）
  │    登录过期 → 截取扫码二维码 → 上传钉钉 → 私聊发给 DINGTALK_LOGIN_MOBILES
  │    逐日、逐页读取 → data/点评美团评价_YYYY-MM-DD.csv / .json
  └─ process.sh → phase1.py
       评价入库 data/koubei.db（按评价 ID 去重）
       ≤3.5 星全部处理；4–4.5 星由 AI 判断有没有具体问题；5 星不分析
       通义千问（阿里云百炼，OpenAI 兼容接口）输出 JSON：类型、严重程度、整改方法、回复话术、是否申诉、是否上报
       截止时间按类型计算；派发到钉钉群（自定义机器人，加签，按手机号 @）
       更新 data/执行台账.csv；发每日汇总
```

两个钉钉机器人的分工：
- **企业内部应用机器人「大树口碑助手」**：私聊（登录二维码、出错提醒），能直接发图片；第二期用它接收店长回传（Stream 模式）。
- **群自定义机器人**：在派发群里发差评并按手机号 @ 店长（每分钟最多 20 条，程序每条间隔 3.5 秒）。

## 本地测试

```bash
pip install playwright openpyxl
python3 tests/test_phase1.py
```

不连真实服务。改动 `server/` 后请先跑通再部署。

## 部署（生产服务器）

- 服务器：阿里云 ECS，Ubuntu 22.04，用户 `admin`，目录 `/home/admin/review-bot`
- 同一台机器上还跑着票据识别平台（`/home/admin/receipt-platform`，uvicorn 8765 + Nginx），**不要动它**
- 用户通过阿里云 Workbench 网页终端操作：上传文件 → 命令行执行
- 更新方式：把改动的文件打成 `review-bot/…` 结构的 tar.gz，上传到 `/home/admin` 后 `tar -xzf`，再 `bash update.sh`
- 不用 Docker；不开端口；`.env` 权限 600

首次安装和日常命令见 [server/使用说明.md](server/使用说明.md)。

## 配置（server/.env）

| 变量 | 说明 |
|---|---|
| `DINGTALK_APP_KEY` / `DINGTALK_APP_SECRET` | 钉钉企业内部应用凭证 |
| `DINGTALK_ROBOT_CODE` | 机器人编码，留空 = AppKey |
| `DINGTALK_NOTIFY_MOBILES` | 管理员手机号（出错提醒、正式模式下名单外门店 @ 谁） |
| `DINGTALK_LOGIN_MOBILES` | 谁收登录二维码，可多人；留空 = NOTIFY |
| `DINGTALK_GROUP_WEBHOOK` / `DINGTALK_GROUP_SECRET` | 派发群的自定义机器人 |
| `DASHSCOPE_API_KEY` / `AI_MODEL` | 阿里云百炼 Key，模型默认 `qwen-plus` |
| `DISPATCH_MODE` | `test`（发群不 @）/ `live`（@ 店长） |
| `CC_MOBILES` | 抄送给谁过目；留空 = 试点模式抄送管理员，`off` = 关闭 |
| `DISPATCH_CHANNEL` | `group` / `private`；配置了群机器人默认 group |
| `STORE_ROSTER` | 门店人员名单 xlsx，留空 = `config/门店人员名单.xlsx` |
| `STAR_MUST_HANDLE` / `STAR_AI_CHECK` | 必须处理的星级上限（3.5）/ 交给 AI 判断的上限（4.5） |
| `MAX_SEND_PER_RUN` | 单次最多发送条数（40） |

注意：程序只读取 `.env` 里**写了的**键（环境变量只能覆盖已存在的键），新增配置项要同步加到 `update.sh` 的补全列表里。

## 安全

- 不保存经营宝账号密码，只保存浏览器登录状态（`chrome-profile/`，等同登录凭证）
- `.env`、`data/`、`config/`（含员工手机号）、`chrome-profile/`、`logs/` 都不进仓库
- 程序只读取评价，不回复、不投诉、不修改平台数据
