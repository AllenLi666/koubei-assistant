# 给接手开发的 Agent

先读 README.md、docs/STATUS.md、docs/经营宝接口说明.md。

## 用户与沟通

- 用户：李超鹏，负责大树餐厅的 AI 自动化落地。默认用**中文**沟通，解释要通俗，给可以直接复制执行的命令。
- 用户通过**阿里云 Workbench 网页终端**操作服务器：上传文件、粘贴命令。每一步给出“怎么判断成功”。
- 区分事实、建议和待确认；排期日期都标注为建议。
- 涉及账号密码、密钥：让用户自己填进服务器的 `.env`，不要让用户发给你。

## 代码约定

- 生产环境：Ubuntu 22.04 + **Python 3.10**（不要用 3.11+ 语法，比如 f-string 里复用同种引号）。
- 只用标准库 + `playwright` + `openpyxl`，新增依赖要同步改 `install.sh` 和 `update.sh`。
- 面向用户的输出（日志、钉钉消息）全部中文，简短具体。
- 新增 `.env` 配置项：同时加到 `.env.example` 和 `update.sh` 的 `add` 列表（`load_env` 只读取 `.env` 里已有的键）。
- 钉钉消息：群机器人每分钟最多 20 条；Markdown 段落之间用空行。
- 不要改成按日期范围查询评价（见接口说明里的坑）。
- 不要动同一台服务器上的票据平台（`/home/admin/receipt-platform`、Nginx、8765 端口）。

## 改完之后

1. `python3 tests/test_phase1.py` 全部通过；新功能补测试，模拟接口在 `tests/mock_server.py`。
2. 用 Python 3.10 编译检查：`python3.10 -m py_compile server/*.py`。
3. 打部署包：只包含改动文件，路径保持 `review-bot/…`（服务器目录名），例如
   `tar -czf review-bot-update.tar.gz -C <临时目录> review-bot/phase1.py review-bot/update.sh`
4. 给用户的部署步骤：上传到 `/home/admin` → `tar -xzf` → `cd review-bot && bash update.sh` → 验证命令。
5. 更新 docs/STATUS.md。

## 安全

- 不提交 `.env`、`data/`、`config/`、`chrome-profile/`、`logs/`、任何真实手机号或密钥（测试里只用 138000000xx 这类假号码）。
- 程序只读取评价，不做回复、投诉、申诉等写操作；任何会替用户对外发送或修改平台数据的功能，先和用户确认。
