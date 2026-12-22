# 发布指南（SkillHub / GitHub）

本文件说明如何把「公益财务经理」发布到 SkillHub.cn 与 GitHub。发布前先跑构建脚本，它会校验结构
并生成两套包。

## 1. 发布前检查

```bash
python tools/build_release.py --check
python tools/build_release.py
```

确认：

- [ ] `SKILL.md` 的 `name` 与目录名一致（`charity-finance-manager`）
- [ ] `description` ≤1024 字符，含中文触发词与「不用于」边界
- [ ] `metadata.version` 为 SemVer（当前 `1.1.0`）
- [ ] `references/` 22 篇 + INDEX + 99 日志齐全，`knowledge.json` 已重建
- [ ] `templates/` 与 `examples/` 齐全
- [ ] 脚本可运行（`python scripts/demo.py`）
- [ ] 上传包内**没有无扩展名文件**（`LICENSE`、`.gitignore`）**和图片**
- [ ] 上传包目录层级 ≤ 两级，zip ≤ 3 MB，单文件 ≤ 1 MB，文件数 ≤ 100
- [ ] 无真实机构数据、个人信息、密钥、本机绝对路径
- [ ] `README.md` 中的 GitHub 地址已替换为实际仓库
- [ ] `LICENSE` 版权人确认

构建产物：

```text
dist/
├── skillhub/charity-finance-manager/            # 平台文件类型合规，可直接发布
├── charity-finance-manager-v1.1.0.zip           # 上传 SkillHub（顶层目录 charity-finance-manager/）
├── charity-finance-manager-github-v1.1.0.zip    # GitHub 仓库包（保留 LICENSE / .gitignore）
└── SHA256SUMS.txt
```

## 2. SkillHub.cn

### 2.0 文件类型规则（最容易踩的坑）

上传后被 400 拒绝，先看这条：**平台只接受白名单扩展名，无扩展名文件和图片一律拒收。**

| 会被拒收 | 报错 | 处理 |
|---|---|---|
| `LICENSE`、`.gitignore`、`.nojekyll` | `400 不允许的文件类型: LICENSE` | 移出包外，或改名 `LICENSE.md` |
| `png / jpg / jpeg / gif / svg / webp / ico` | 同上 | 包内不放图；图标在网页端单独上传 |
| `zip` / `.skill` / 打包产物 | 同上 | 打包产物放在技能目录之外 |
| 自定义后缀（`.lock`、`.xlsx`、`.docx`） | 同上 | 改为 `.csv` / `.md` / `.json`；成品表格由脚本运行时生成 |
| 无扩展名的隐藏文件、`__pycache__`、`.DS_Store` | 同上或解析失败 | 构建前清掉 |

白名单（实测可过）：`.md` `.txt` `.json` `.yaml` `.yml` `.csv` `.py` `.sh` `.html` `.css`。

> 本技能**不在包内放 XLSX/DOCX/PDF/图片**。报表与文档由 `scripts/*.py` 运行时生成，示例中的
> PDF/PNG 发票也由 `demo.py` 在运行时合成，既避开平台限制，也避免模板与代码版本漂移。

此外：网页上传 zip ≤ 3 MB；单文件 ≤ 1 MB；文件数 ≤ 100；目录层级不超过两级
（`根/SKILL.md` 与 `根/子目录/文件`）。

> `skillhub publish --dry-run` 只校验 frontmatter，**不校验文件类型**，dry-run 通过不代表能发成功。

### 2.1 为什么需要单独构建

Agent Skills 标准只允许 `name`、`description`、`license`、`compatibility`、`metadata`、
`allowed-tools` 六个字段；claude.ai 上传遇到其它字段会报错。SkillHub 则要求 `slug`、`version`、
`displayName`、`description_zh`、`description_en`、`author`、`tags`。

因此仓库里的 `SKILL.md` 保持标准字段，`tools/build_release.py` 在构建时把平台字段注入
`dist/skillhub/charity-finance-manager/SKILL.md`。**不要手改 dist 里的文件**，改源文件后重新构建。

### 2.2 平台必填字段

> **双平台展示名**：WorkBuddy 开放平台要求 `display_name`（公益财务经理）与 `display_name_en`（Charity Finance Manager），均为下划线；SkillHub.cn 要求驼峰 `displayName`。构建脚本三者并列注入，同一个包可同时投两个平台。勿手改 dist，改源后重建。

| 字段 | 值 |
|---|---|
| `name` | `charity-finance-manager` |
| `slug` | `charity-finance-manager` |
| `displayName` | `公益财务经理` |
| `version` | `1.1.0` |
| `description` | 见 SKILL.md（≤1024 字符）|
| `description_zh` | 面向用户的中文简介（构建脚本内置）|
| `description_en` | 英文简介（构建脚本内置）|
| `author` | `杨汉淳` |
| `tags` | 行内数组：公益财务、非营利会计、民非制度、慈善组织、合规、票据、预算、现金流 |

### 2.3 路径 A：网页上传（推荐，最稳）

1. 打开 [skillhub.cn](https://skillhub.cn)，登录后点「发布 Skill」。
2. 上传 `dist/charity-finance-manager-v1.1.0.zip`（**不要传 GitHub 包**，含 `LICENSE`/`.gitignore` 会被拒）。
3. 逐项填写表单（用 `description_zh`，不要把给 AI 看的 `description` 当市场简介）：

| 平台字段 | 取值 |
|---|---|
| Slug | `charity-finance-manager` |
| 显示名称 | `公益财务经理` |
| 图标 | 平台预设图标任选（建议绿色系）|
| 描述 | 面向公益组织财务人员的核算、报表、预算、审计、披露助手 |
| 版本号 | `1.1.0` |
| 变更说明 | v1.1.0：新增报销发票整理（PDF/PNG/JPG 识别 → 个人报销单 → 批量导出）与跨多层文件夹发票核查 |

4. 提交后等审核（通常 1–3 个工作日）。
5. 审核通过后去「技能列表」手动点「上架」，否则搜不到。

### 2.4 路径 B：官方 CLI（可选）

先确认命令确实是 SkillHub.cn 的工具：

```bash
skillhub --help   # 输出中应包含 publish
```

```bash
skillhub login --key "$SKILLHUB_KEY" --host "https://api.skillhub.cn"
skillhub auth whoami

skillhub publish dist/skillhub/charity-finance-manager --dry-run
```

看到 `✓ Dry-run passed` 再正式发布：

```bash
skillhub publish dist/skillhub/charity-finance-manager \
  --changelog "公益财务经理 v1.1.0：新增报销整理与发票核查"
```

发布成功后：记录 `skillId` 与版本；审核通过后手动上架；检查标签是否生效；用
`skillhub install charity-finance-manager --dir <临时目录>` 验证安装。

> 不要把 API Key 写进仓库或截图。

### 2.5 版本迭代

1. 修改源文件，更新 `CHANGELOG.md`。
2. 升 `SKILL.md` 的 `metadata.version`（patch/minor/major）。
3. 重新构建、`--dry-run`。
4. 同一 slug 发布，写清 changelog；不要重复发布同一版本。

## 3. GitHub

### 3.1 创建仓库

```bash
git init
git add .
git commit -m "feat: charity-finance-manager v1.1.0"
git branch -M main
git remote add origin https://github.com/你的用户名/charity-finance-manager.git
git push -u origin main
```

建议设置：

- About：一句话简介 + topics：`agent-skills`、`claude-skills`、`nonprofit`、`charity`、
  `fund-accounting`、`chinese`、`compliance`。
- Releases：tag `v1.1.0`，上传两个 zip 与 `SHA256SUMS.txt`。
- LICENSE：MIT（已在仓库）。
- 不提交 `dist/`（已在 `.gitignore`），发布包放 Release 附件。

### 3.2 仓库结构约定

- 仓库根目录就是技能目录：`SKILL.md` 在根，`references/`、`templates/`、`scripts/`、`examples/` 平级。
- `tools/` 只用于构建，不属于运行时依赖。
- 引用保持一层：`SKILL.md` → `references/` / `templates/`，最多两级目录。
- 不提交 `__pycache__`、`.venv`、本机路径、真实机构数据。

## 4. 版本与变更

语义化版本：

- **patch**：措辞、错别字、模板小修。
- **minor**：新增文书/脚本功能/参考章节、法规口径更新。
- **major**：调整任务路由、删除模板、改变核算或合规口径。

`CHANGELOG.md` 按版本记录：新增、变更、修复、移除。

## 5. 发布前实测

```bash
python scripts/demo.py
python scripts/knowledge.py validate
python tools/build_release.py
```

预期：

- `demo.py` 11 个环节全部返回 0；
- 三表勾稽 3 项全通过；
- 合规体检 80 分（示例数据刻意保留 1 高 2 中）；
- 知识库 24 个文件、约 275 个章节校验通过；
- 构建脚本输出文件清单，zip ≤ 3 MB。

## 6. 发布后核对

- [ ] SkillHub 详情页标题、简介、标签、版本正确
- [ ] 安装后能被触发（说「帮我核验这批票据」「算出慈善活动支出比例」）
- [ ] 模板路径可读，脚本可执行（`python scripts/demo.py`）
- [ ] GitHub Release 附件可下载，SHA256 一致
- [ ] README 中的链接、命令可直接复制运行
- [ ] 没有泄露个人信息、机构内部数据或密钥

## 7. 常见问题

| 问题 | 原因 | 处理 |
|---|---|---|
| `SKILL_MD_FRONTMATTER_MISSING` | 缺 `description_zh`/`description_en`/`author`/`version` | 用构建产物，不手写 |
| SkillHub.cn 报 `缺少 displayName` | 未注入驼峰字段 | 用构建产物，脚本已注入 `displayName` |
| WorkBuddy 报 `缺少 display_name` / `display_name_en` | 只有驼峰 `displayName`，缺下划线字段 | 用本次修复后的构建脚本重建，三方展示名并列注入 |
| slug 冲突 | 已被占用 | 换 slug 并同步所有引用 |
| 标签为空 | `tags` 写成块列表 | 用行内数组，发布后核对 |
| 400 不允许的文件类型 | 包内含 xlsx/docx/LICENSE/图片 | 只放 md/csv/json/py/html，成品运行时生成 |
| claude.ai 报未知字段 | 把 SkillHub 字段写进源 `SKILL.md` | 源文件只保留标准字段 |
| 版本 409 | 版本未递增 | 升 `metadata.version` 后重建 |
| 脚本找不到文件 | 未在仓库根目录运行 | `cd charity-finance-manager` 后执行 |