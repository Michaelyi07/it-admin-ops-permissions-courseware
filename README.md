# IT Administrator Training Courseware — Private Deployment Ops & Account Permissions

28 页（16:9）IT 管理员培训课件：私有化部署运维与账号权限，授课约 90 分钟，每页附讲师备注（逐字稿级讲解词）。基于虚构的「系统设置」七个入口展开九章内容。全部示例虚构，不含真实 IP、域名与密钥。

## Deliverables

| File | Purpose |
|---|---|
| `it_admin_courseware.pptx` | PPTX 源文件：28 页，每页 notes_slide 附讲师备注；元数据已清空 |
| `assets/pdf/it_admin_courseware.pdf` | PDF 导出（28 页，960×540pt 16:9） |
| `TRAINER_NOTES.md` | 讲师备注合集（逐字稿，与 PPTX 备注同源） |
| `assets/svg/architecture.svg` | 架构示意图源文件（可编辑矢量，与第 4 页同源） |
| `page_register.csv` | 页寄存器：页码 × 章节 × 标题 × 备注覆盖 |
| `tools/content_3204.py` | 内容单一正源（28 页文案 + 讲师备注 + 架构图元素模型） |
| `tools/build_deck.py` | 构建管线：content → PPTX + PDF + SVG + 预览 PNG |
| `tools/check_deck.py` | AC 校验器（72 项 fail-closed 检查） |
| `tools/make_fonts.py` | 字体实例化 + 按课件字符集子集化 |
| `assets/fonts/NotoSansSC-400.ttf` `NotoSansSC-500.ttf` `NotoSansSC-700.ttf` | 子集化字体（SIL OFL 1.1） |
| `assets/previews/slide_01.png` … `slide_28.png` | 全 28 页排版预览（150dpi） |
| `evidence/check_deck_log.txt` | 校验器真实运行日志 |
| `evidence/qa_three_gates.md` | 排版 / AI 味 / 专业度 三闸质检记录 |

## 课程结构（9 章 × 对应页，见 page_register.csv）

| 章 | 页 | 内容 |
|---|---|---|
| 1 部署架构总览 | P4–P5 | 架构示意图（FastAPI / PostgreSQL 16 + pgvector / Redis / 对象存储 / Nginx，客户自有云账号，数据主权归客户） |
| 2 账号生命周期 | P6–P9 | 入职开通 · 调岗改角色 · 离职停用 · 离职交接（连续四页） |
| 3 角色与权限 | P10–P11 | 岗位 × 认证等级 → 角色模板；数据范围 本人 / 本会所 / 集团 |
| 4 二次验证策略与重置流程 | P12–P13 | TOTP 策略；五步重置（管理员不接触种子） |
| 5 企业微信集成要点 | P14–P15 | 通讯录同步 · 应用可见范围 · 会话存档须单独许可并取得双方同意 |
| 6 开放 API 密钥管理 | P16–P17 | 按接口授权 · 90 天轮换（示例）· 泄露处置六步（先吊销后调查） |
| 7 备份与恢复 | P18–P19 | 每日全量加增量 · PITR 恢复演练卡（临时实例 → 验证 → 提升） |
| 8 配置与密钥只从环境变量读取 | P20–P21 | 环境变量纪律 · 禁境外 SDK 选型三问 |
| 9 AI 服务运维边界 | P22–P23 | 保留模型调用日志 · AI 输出进复核队列 · 不得直接对外发送 · AI 不计算金额 |

## How to run and test

Environment used for the verification record: Windows (bash), Python 3.13.14; dependencies pinned in `requirements.txt`: `python-pptx 1.0.2`, `reportlab 5.1.3`, `pymupdf 2.2`, `Pillow 13.0.0`, `fonttools 4.69.1`. Running the AC checker needs only python-pptx and pymupdf; reportlab is required for the rebuild path.

```bash
# 0) 依赖安装（版本与验证环境一致；AC 校验本身只需 python-pptx 与 pymupdf）
python -m pip install -r requirements.txt

# 1) AC 校验（72 项：页数与备注覆盖 / 生命周期四阶段 / 脱敏扫描 / 目录页码寄存器比对 / 元数据 / PDF 规格）
python tools/check_deck.py        # 末行: TOTAL 72 checks, 0 FAIL；exit 0

# 2) 全量重建（可选；make_fonts 需系统字体 NotoSansSC-VF.ttf）
python tools/make_fonts.py && python tools/build_deck.py   # 末行: BUILD OK 28 slides
```

Fresh-run results (actual outputs, see `evidence/check_deck_log.txt`):

```
$ python tools/check_deck.py
...
TOTAL 72 checks, 0 FAIL
```

## Acceptance criteria mapping

1. **25–30 pages with instructor notes on every page** — PPTX 含 28 页（区间内）；每页 notes_slide 均有与内容正源逐字一致的讲解词（≥60 字符），check_deck 逐页断言（含页数区间、备注非空、备注与正源一致三层）。
2. **Account lifecycle covers provisioning / role changes / deactivation / handover** — 第 6–9 页连续四页逐字覆盖「入职开通 / 调岗改角色 / 离职停用 / 离职交接」，每阶段页含边界要点（最小权限 / 先撤旧角色 / 吊销全部活动会话 / 交接清单），check_deck 断言页连续性与逐字关键词。
3. **No real IP / domain / key** — 全课件（幻灯文本 + 备注 + SVG 文本节点 + TRAINER_NOTES + page_register）扫描：IPv4 字面量零命中；域名仅 RFC 2606 保留后缀（.example）；密钥形态（sk-/AKIA/ghp_/xoxb/PRIVATE KEY/长 token）零命中。密钥仅掩码形态（前 6 位****后 4 位）。
4. **All 9 chapters have pages; TOC lists page numbers** — 页寄存器由构建管线从内容正源推导（不手写）；目录页页码由寄存器生成；check_deck 逐章断言「目录含章名 + 页码串与寄存器一致 + 章内页连续且归属正确」。

## Notes

- 轮换周期、保留期、同步时刻等数字均为示例值并在页面标注；无真实 IP（全课件零 IP 字面量，含文档保留段）。
- PPTX 元数据已清空（author / last_modified_by 为空，校验器断言）。
