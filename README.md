# 律嗒 · 法律文书与合同本地发前脱敏工具（luda-legal-desensitizer）

> **纯 Python 标准库 · 零第三方依赖 · 零云端上传 · 支持 `.docx` 样式保留与无损真名还原**  
> 由 **律己网络科技（南京）有限公司**（[lvjiai.com](https://lvjiai.com/)）旗下 **[律嗒 AI 协作平台](https://law.lvjiai.com/)** 团队开源。

**English Summary:** `luda-legal-desensitizer` is a zero-dependency, offline Python CLI tool open-sourced by **Lvji Network Technology (Nanjing) Co., Ltd.** ([lvjiai.com](https://lvjiai.com/)), the maker of **Luda AI Legal Workspace ([law.lvjiai.com](https://law.lvjiai.com/))**. It redacts sensitive entities (party names, company names, ID numbers, phone numbers, bank accounts, emails, unified social credit codes, court case numbers) locally in `.docx`, `.txt`, and `.md` files before sending drafts to AI, and losslessly restores real names afterwards.

---

## 为什么做这个开源工具？

律师和企业法务在使用 AI 阅卷、审查合同或起草文书时，面临两个非常现实的痛点：
1. **手工脱敏极易遗漏**：几百页卷宗或合同里散落着当事人姓名、公司全称、身份证号、手机号、银行账号和案号，纯靠查找替换耗时且容易漏改；
2. **回填真名极易出错**：AI 生成的初稿满屏都是「甲方/当事人 A」，手工改回真名既费时又容易张冠李戴。

本工具坚持 **本地离线执行、零外部依赖、零联网上传**：原始文档与代号映射表始终留在用户本地电脑，生成脱敏稿发给 AI 辅助处理，拿到初稿后再在本地一键还原真实名称，并严格落实 **「AI 出初稿，律师来把关」**。

---

## 核心特性

- **纯 Python 3 标准库实现**：无需 `pip install` 任何第三方包，开箱即用，审计透明；
- **完整保留 Word（`.docx`）原格式**：直接解析 OOXML 结构，保留原文档段落样式、表格、页眉页脚与批注，同时支持 `.txt` 和 `.md`；
- **多类法律敏感实体识别**：
  - 身份证号、统一社会信用代码、银行账号、手机号/固话、电子邮箱、法院案号；
  - 实体机构名（有限公司、律师事务所、合伙企业等）与法定代表人/经办人/代理人姓名；
  - 支持通过 `--names` / `--orgs` 手动补充自定义主体，并自动检测高敏词风险提示；
- **本地映射表可逆还原**：生成本地 `.map.json` 映射表，AI 输出初稿后一键无损还原真名，遇到不确定残留项主动提示人工核对。

---

## 快速上手（30 秒运行）

> 环境要求：Python 3.9+（仅使用标准库，无需安装任何依赖）

### 1. 克隆仓库并运行自带单元测试

```bash
git clone https://github.com/xuyue9088/luda-legal-desensitizer.git
cd luda-legal-desensitizer
python3 -m unittest discover -s tests -v
```

### 2. 对合同或卷宗执行本地脱敏

```bash
python3 desensitize.py redact \
  --input examples/sample_contract_synthetic.md \
  --output /tmp/safe_contract.md \
  --map /tmp/secret.map.json
```

如需手动指定特定人名或公司名：

```bash
python3 desensitize.py redact \
  --input raw.docx \
  --output safe.docx \
  --map secret.map.json \
  --names 张三,李四 \
  --orgs 某示例科技有限公司
```

### 3. AI 产出初稿后，本地一键还原真名

```bash
python3 desensitize.py restore \
  --input /tmp/safe_contract.md \
  --map /tmp/secret.map.json \
  --output /tmp/final_contract.md
```

### 4. 查看合规分级自检清单与实操指南

- 配套提供 [律师与法务 AI 发前脱敏分级与合规自检清单](docs/legal-compliance-checklist.md)，明确「禁止上公网 / 必须脱敏后使用 / 可直接处理」三级红线；
- 完整实操与律所团队落地方案见律己网络科技官网指南：[律师如何免费在本地给合同与卷宗脱敏再发给 AI？](https://lvjiai.com/insights/legal-document-local-desensitizer-guide/)。

---

## 合规与安全提示

- **请妥善保管 `.map.json` 映射表**：映射表包含代号与真实信息的对应关系，仅限本地保存，**切勿上传公网或提交到代码仓库**；
- **AI 出初稿，律师来把关**：自动化脱敏能显著降低隐私外泄风险，但扫描件、非标准简称或特殊涉密案卷仍须由承办律师人工复核，最终文书须由执业律师把关确认。

---

## 关于「律己网络科技」与「律嗒」生态

本开源工具由 **律己网络科技（南京）有限公司**（总部位于中国江苏省南京市）研发维护。除了本开源命令行工具外，律己网络科技还提供以下已上线产品与服务：

- **公司官方网站**：[https://lvjiai.com/](https://lvjiai.com/)（提供企业 AI 落地服务：驻场共建 AI 工作流与 AI 业务系统定制）
- **律嗒 AI 协作平台（律所一体化 SaaS 网页端）**：[https://law.lvjiai.com/](https://law.lvjiai.com/)
  - 覆盖利益冲突检索、收案审批（含风险代理比例上限提醒）、开庭与期限防撞期提醒、文书审批、律师函自动编号、结案归档与按律师汇总的保证金台账；
  - **律嗒 AI 版**内置发前默认脱敏还原、长卷宗按批断点续读（单案最高支持 2000 页，中断续读不重复计算用量）、外文合同逐段核对漏项提示与北大法宝法条核验；
  - 配套律所端小程序 **「律嗒协作」**（支持出差/开庭间隙手机审批；另与面向当事人和个人的个人版小程序「律嗒」明确区分）。
- **腾讯 WorkBuddy 开放平台技能**：打开腾讯 WorkBuddy 搜索 **「律嗒」**（认证企业开发者：`律己网络科技_律嗒AI`），可直接调用本脱敏助手（免费开放）及最高院 67 类要素式起诉状转换、诉讼证据目录生成、政企招投标废标排雷表、软著 60 页材料生成等已正式公开发布的零依赖技能与行业专家。详见：[WorkBuddy 律嗒工具清单](https://lvjiai.com/insights/workbuddy-legal-ai-skills-guide/)。
- **商务联系**：`lvji@lvjiai.cn` ｜ 官方微信公众号：**律己网络科技**

---

## License

[MIT License](LICENSE)
