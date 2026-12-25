# 餐费报销一键成稿 · meal-reimbursement

把「报销表 + 微信/支付宝/美团账单」变成三件可直接交的报销材料，一条命令搞定：

| 产物 | 内容 |
| --- | --- |
| `支付截图.zip` | 每笔支付一张账单详情截图，微信 / 支付宝 / 美团三套模板，单文件夹、命名 `MM-DD 项目名` |
| `支付截图排版A3.pdf` | A3 横版 420×297mm，每页 3 行 × 8 列，图下标注文件名（12pt），可直接打印 |
| `2026.12.25餐费报销表.xlsx` | 金额（单笔封顶 25 元）、`周末*2(25+19)` 算式、合计已填，原表格式不动 |

跑完只在输出目录留这三个文件，不留任何中间文件。

---

## 一、安装

### 1. 拿到文件

```bash
git clone https://github.com/13229311695/meal-reimbursement.git
cd meal-reimbursement
```

不会用 git 就在仓库页右上角 **Code → Download ZIP**，解压即可。

### 2. 装依赖

需要 Python 3.9 以上。

```bash
pip install -r requirements.txt
python3 -m playwright install chromium
```

Linux 服务器还要装中文字体，否则截图里中文是方块：

```bash
sudo apt install -y fonts-noto-cjk        # Debian / Ubuntu
```

macOS / Windows 自带中文字体，跳过这一步。

### 3. 装进 AI Agent（可选）

想让豆包、Claude Code 这类 Agent 自动调用，把整个 `meal-reimbursement` 目录放进对应客户端的技能目录：

| 客户端 | 技能目录 |
| --- | --- |
| 豆包办公 / Doubao（本地） | `~/.doubao/agent_mode/workspace/.user_skills/`（Windows：`C:\Users\<你>\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\`） |
| Claude Code | `~/.claude/skills/` |
| 其他支持 SKILL.md 的 Agent | 任意 `skills/` 目录，保持目录名 `meal-reimbursement` |

放好后 Agent 读到 `SKILL.md` 就会按规则调用，触发词：餐费报销、加班餐、支付截图、报销表填金额。

### 4. 手动跑（不装 Agent 也能用）

```bash
python3 scripts/run_all.py --inputs ./账单目录 --outdir ./报销
```

### 5. 交给 AI Agent 的一句话提示词

不用自己敲命令，把下面两段分别贴给你的 Agent（豆包 / Claude Code / Cursor 等都行）。

**① 安装（贴一次就够）**

```text
帮我安装一个 GitHub 上的技能：https://github.com/13229311695/meal-reimbursement

1. 用 git clone 或下载 ZIP 把仓库拿到本地，得到 meal-reimbursement 文件夹
2. 确认 python 版本 ≥ 3.9，在该文件夹里执行 pip install -r requirements.txt，
   再执行 python3 -m playwright install chromium
   （如果是 Linux 服务器，先执行 sudo apt install -y fonts-noto-cjk 装中文字体）
3. 把这个文件夹整体复制进你的技能目录，文件夹名保持 meal-reimbursement 不变：
   豆包办公 → ~/.doubao/agent_mode/workspace/.user_skills/
   Claude Code → ~/.claude/skills/
   其他 Agent → 它自己约定的 skills 目录
4. 装完读一遍 meal-reimbursement/SKILL.md，然后告诉我：它需要哪几个输入文件、
   会输出哪几个文件、触发词是什么。先别执行任务。
```

**② 执行（每次报销贴这次）**

```text
用 meal-reimbursement 技能帮我做餐费报销。四个文件已经放在 <这里写文件夹路径>：
- 餐费报销表（xlsx）
- 微信支付账单流水（xlsx）
- 支付宝交易明细（csv）
- 美团账单（csv）

按这个口径来：只处理支付来源=微信支付/支付宝/美团的行，其他来源忽略；
按报销表里的日期逐个对应，每个日期优先挑饮食/零食/奶茶/超市类金额最大的一笔，
备注是“周末*2”的当天取两笔；单笔超过 25 元按 25 记，两笔各自封顶后相加（上限 50），
并在备注里写成“周末*2(25+19)”这种算式；最后在合计行补合计金额。

交付只要三个文件：支付截图.zip、支付截图排版A3.pdf、<今天日期>餐费报销表.xlsx，
不要留任何中间文件。最后只回我一句：一共多少钱、共多少天、缺哪几天。
```

Agent 跑不动（比如没有 shell 权限）时，就退回第 4 步手动执行 `run_all.py`，或者把四个文件
连同一个装好依赖的技能包交给它，让它只做取数和填表。

---

## 二、准备输入

`--inputs` 后面给文件或目录都行，脚本按内容识别，与文件名无关。四样东西：

| 文件 | 从哪来 |
| --- | --- |
| 餐费报销表.xlsx | 公司/自己的报销模板，必须有「日期」「金额」表头（序号、事由、票据类型、张数、支付截图、备注为可选列） |
| 微信支付账单.xlsx | 微信 → 我 → 服务 → 钱包 → 账单 → 常见问题 → 下载账单 → 用于个人对账，填邮箱收 xlsx |
| 支付宝交易明细.csv | 支付宝 → 我的 → 账单 → 右上角 … → 开具交易流水证明 → 用于个人对账，邮箱收 csv（GBK 编码，脚本自动识别） |
| 美团账单.csv | 美团 → 我的 → 账单 → 开发票/导出账单，可给多份不同时间区间 |

> 只处理**微信支付 / 支付宝 / 美团**三种来源，其他来源（云闪付、银行 App、现金记录）一律忽略。

---

## 三、运行

```bash
python3 scripts/run_all.py \
  --inputs 微信支付账单流水.xlsx 支付宝交易明细.csv 美团账单.csv 餐费报销表.xlsx \
  --outdir ./报销
```

| 参数 | 说明 |
| --- | --- |
| `--inputs` | 账单文件或目录，可混给；报销表放里面或用 `--form` 另指 |
| `--form` | 手动指定报销表（自动识别失败时用） |
| `--outdir` | 产物输出目录，默认当前目录 |
| `--name` | 报销表文件名（默认 `<执行当天 YYYY.MM.DD>餐费报销表`） |
| `--mark-color red\|none` | 填入的金额是否标红，默认 `red` 便于核对，直接打印可设 `none` |
| `--keep-work` | 保留中间文件（`.work/plan.json` 可核对每天取了哪笔），默认删除 |

跑完终端最后一行是给用户的汇报：

```
【交付摘要】合计 1171.60 元，共 44 天；无缺失
```

有日期没取到支付时：

```
【交付摘要】合计 960.00 元，共 41 天；缺失 3 天：2026-08-23、2026-09-13、2026-11-22
```

---

## 四、取数与填表规则

**取数**

- 以报销表的日期为基准，一天一行，不跨天累计
- 每个日期取「饮食零食奶茶超市类」金额最大的 1 笔；备注含 `*2`（`x2`、`×2` 同义）的日期取最大的 2 笔
- 饮食类判定：商品 / 交易对方 / 商户名 / 订单标题命中品类词或品牌词即算；命中药品、数码、机票、酒店、电影、打车、通勤、转账、红包、还款、理财、话费、物业等排除词的一律不算
- 美团账单里的餐饮单标题常常只有商户名（如「常平竹升云吞面」「丰圆轩·粤式茶楼」），按来源兜底算饮食，非餐饮单仍由排除词拦住
- 当天完全没有饮食类时才用其他消费补位，仍没有则该日期留空并计入「缺失」
- 美团订单与微信里同一笔美团小程序支付（同日同额、文本高度重合）自动去重，保留美团记录

**填表**

- 单笔超过 25 元按 25 元填
- 备注含 `*2` 的日期：两笔各自封顶后相加（都超 25 就是 50），备注追加算式 `周末*2(25+19)`；当天只有一笔时写 `周末*2(20)`
- 合计行沿用表内 `=SUM(...)` 公式，没有就补一行「合计」
- 只写金额和备注列，字体、字号、边框、行高列宽全部保持模板原样

---

## 五、目录结构

```
meal-reimbursement/
├── SKILL.md                    # Agent 调用说明与硬性汇报格式
├── README.md
├── requirements.txt
├── assets/templates/           # 微信 / 支付宝 / 美团三套账单详情模板
├── scripts/
│   ├── run_all.py              # 一键串联
│   ├── bills.py                # 三平台解析 + 饮食分类 + 跨源去重
│   ├── integrate.py            # 按报销表日期取数
│   ├── layout_a3.py            # A3 横版拼版 PDF
│   ├── fill_form.py            # 金额 / 算式 / 合计回填
│   └── screenshot/             # prep.py + render.py（Playwright 渲染）
└── references/
```

也可分步跑：

```bash
python3 scripts/integrate.py --form 餐费报销表.xlsx --bills 账单... --workdir .work
python3 scripts/screenshot/prep.py --xlsx .work/清单.xlsx --workdir .work/pay
python3 scripts/screenshot/render.py --workdir .work/pay \
    --templates assets/templates --out .work/截图 --zip 支付截图.zip --folder 支付截图
python3 scripts/layout_a3.py --dir .work/截图 --out 支付截图排版A3.pdf
python3 scripts/fill_form.py --workdir .work --output 2026.12.25餐费报销表.xlsx
```

---

## 六、常见问题

| 现象 | 处理 |
| --- | --- |
| 提示找不到报销表 | 确认 xlsx 里有「日期」「金额」表头，或用 `--form` 指定 |
| 全部日期都没取到支付 | 确认账单是原始导出文件：微信 xlsx 表头「交易时间」、支付宝 csv「交易时间」、美团 csv「交易创建时间」 |
| 截图空白 / 中文变方块 | Linux 装 `fonts-noto-cjk`；再执行 `python3 -m playwright install chromium` |
| 某个日期金额明显偏低 | 该日饮食类只有小额单，属正常；加 `--keep-work` 后看 `.work/plan.json` 核对当天取了哪笔 |
| 支付宝 csv 乱码 | 脚本已自动试 utf-8 / gbk；仍乱码说明拿的是加密压缩包里的文件，请重新导出未加密 csv |
| 想改每页行列 / 字号 | `layout_a3.py --cols 8 --rows 3 --font 12 --page 420x297` |

---

## 七、声明与字体说明

- 截图仅用于还原你本人的真实支付记录，请勿用于伪造凭证
- 报销口径（25 元封顶、`*2` 合并）按本仓库默认规则执行，各公司制度不同，请以自家财务要求为准

**字体**：`assets/templates/meituan03.html` 内嵌了 Replica Latin / Replica CJK 字体（base64），
目的是让美团账单截图的分行、字宽与真实 App 一致。该字体版权归原作者所有，本仓库**仅出于个人
学习与非商业研究目的**内嵌引用，不做任何商业分发。请勿将本仓库或其产物用于商业用途；如需商用，
请自行替换为已获授权的字体（删除 `<style id="font-css">` 内的 `@font-face` 即可回落到系统字体）。

## License

MIT
