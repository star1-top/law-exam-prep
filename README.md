<div align="center">

<h1>⚖️ law-exam-prep</h1>

**面向中国法学院本科生与法硕的期末复习全链路 AI Agent Skill**

把几百页法学 PPT / 法考书脱水成**考场可直接默写的背诵讲义**（支持**零基础“人话+30秒生活小剧场”女娲补天**），<br/>搭配**法理线索唤醒抽背**与**高校标准期末模拟试卷（AB双册 Word `.docx` + A4 `.pdf`）拆点精批**。

<p align="center">
  <img src="assets/hero-showcase.png" alt="law-exam-prep 真实生成效果：零基础女娲补天背诵讲义、高校标准期末模拟试题卷、拆点评分细则卷" width="880" />
</p>

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.8+](https://img.shields.io/badge/Python-3.8%2B%20%7C%20Zero%20pip%20Deps-3776AB?logo=python&logoColor=white)](#零依赖导出引擎)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skill-SKILL.md%20Standard-00b0aa)](#30-秒安装)
[![Compatible](https://img.shields.io/badge/Works%20With-Claude%20Code%20%C2%B7%20Antigravity%20%C2%B7%20Cursor%20%C2%B7%20Codex-7c3aed)](#agent-兼容矩阵)
[![GitHub Stars](https://img.shields.io/github/stars/star1-top/law-exam-prep?style=social)](https://github.com/star1-top/law-exam-prep)

[真实排版效果](#真实生成效果实拍) · [解决什么痛点](#为什么直接用通用-ai-复习法学期末必翻车) · [30 秒安装](#30-秒安装) · [三大模式与工作流](#工作流架构) · [五大部门法矩阵](#五大部门法专属方法论矩阵) · [开箱提示词模板](#开箱即用提示词模板)

</div>

---

> [!IMPORTANT]
> **学术求实三大底线**：本技能严格内置 **「绝不玄学押题 · 绝不瞎编法条（遇不确定法条/最新司法解释/教材定义强制联网核验） · 遇法考资料强制甄别马工程/本院期末标准」** 前置硬门禁（Hard Gates），拒绝一切考场幻觉误导。

---

## 为什么直接用通用 AI 复习法学期末必翻车？

法学生期末周直接把课件丢给普通 ChatGPT / Claude，90% 会踩中以下五个致命失分坑。`law-exam-prep` 在指令层与脚本层逐一做了工程化根治：

| 期末真实翻车痛点 | 普通大模型直出表现 ❌ | `law-exam-prep` 工程化解法 ✅ |
| :--- | :--- | :--- |
| **1. 一学期没听课，打开讲义全是天书** | 堆砌“物权行为无因性”“构成要件该当性”等黑话，零基础死记硬背根本记不住 | 开局诊断听课水位；`L1 零基础`自动开启**「💡人话秒懂 + 🎬30秒生活小剧场 + 故事与考场采分词对号入座」**，先讲透再背标准法言法语 |
| **2. 拿法考书复习期末，答完卷严重偏题** | 照搬法考二阶层与实务细则，漏掉期末必考的概念特征，甚至与马工程四要件冲突扣分 | **法考资料自动拦截门禁**：检测到法考讲义必先询问期末是否按**马工程/统编教材**阅卷，自动补齐教材学理定义并双轨标注口径差异 |
| **3. 瞎编法条号 & 引用已废止旧法** | 把《民法典》条号记串，或沿用 2024 前旧《公司法》《行政复议法》废止规则 | **强制查证 + 开闭卷双口径**：存疑条号与新修法必先检索官方原文；同步生成`【精确法条（开卷用）】`与`【闭卷安全替代话术（防写错倒扣分）】` |
| **4. 十几个 PPT 一次丢进去“虎头蛇尾”** | 前两章写得极细，第三章以后受输出长度限制偷懒缩成干巴巴标题提纲，根本背不了 | **两阶段满血深写协议**：先扫全套课件出《考纲知识点覆盖地图》，再分批/并行逐章满血撰写，硬性锁定名解 100~150 字四步句式与简答展开度 |
| **5. 案例题不会涵摄 & 模拟卷没法打印** | 拍脑袋套默认题型乱出卷；案例批改只夸好话，抓不住“只抄法条不涵摄”核心病因 | **出卷前必问清本院题型**；零 `pip` 依赖直出**高校标准试卷版式 AB 双册（`.docx` + A4 `.pdf`）**；按四维拆点批改，专治“三段论涵摄断层” |

---

## 真实生成效果实拍

所有 Word (`.docx`) 与 A4 打印版 (`.pdf`) 均由内置零第三方依赖 Python OpenXML 引擎原生生成，开箱即用。

<details>
<summary><b>📖 点击展开查看单页高清大图（零基础讲义 / 标准期末试题卷 / 拆点评分细则卷）</b></summary>
<br/>

| ① L1 零基础「女娲补天」背诵讲义 | ② 高校标准期末模拟试卷（试题卷） | ③ 参考答案及踩分点评分细则卷 |
| :---: | :---: | :---: |
| <img src="assets/preview-zero-base.png" alt="零基础背诵讲义预览" width="280" /> | <img src="assets/preview-exam-paper.png" alt="高校标准期末试题卷预览" width="280" /> | <img src="assets/preview-answer-rubric.png" alt="参考答案及评分细则预览" width="280" /> |
| 人话破冰 + 30秒小故事映射采分词 + 标准默写块 | 密封线考生栏 + 总登分表 + 大题`得分\|评卷人`框 | 采分点逐分拆解 + 开闭卷法条 + 阅卷失分警示 |

</details>

---

## 30 秒安装

### 方式一：通过 `npx skills` 一键安装（推荐）

```bash
npx skills add star1-top/law-exam-prep
```

### 方式二：全平台一键脚本安装（自动识别 `.agents` 与 Claude Code）

```bash
git clone https://github.com/star1-top/law-exam-prep.git
cd law-exam-prep && chmod +x install.sh && ./install.sh
```

### 方式三：手动克隆至对应 Agent 技能目录

<a id="agent-兼容矩阵"></a>

| 你使用的 AI Agent | 全局安装命令（安装后在任意复习文件夹均自动生效） |
| :--- | :--- |
| **Antigravity / Cursor / Codex / Gemini CLI** | `mkdir -p ~/.agents/skills && git clone https://github.com/star1-top/law-exam-prep.git ~/.agents/skills/law-exam-prep` |
| **Claude Code** | `mkdir -p ~/.claude/skills && git clone https://github.com/star1-top/law-exam-prep.git ~/.claude/skills/law-exam-prep` |
| **仅挂载到单个期末复习文件夹** | `mkdir -p .agents/skills && git clone https://github.com/star1-top/law-exam-prep.git .agents/skills/law-exam-prep` |

<a id="零依赖导出引擎"></a>
> [!TIP]
> **零环境配置门槛**：`scripts/` 下的 `.docx` 与 Anki `.tsv` 导出工具完全基于 Python 3 标准库原生构造 OpenXML，**无需 `pip install python-docx` 等任何第三方包**；只要电脑装有 Chrome / Edge / Chromium 浏览器，即可自动无头渲染输出印刷级 A4 `.pdf`。

---

## 工作流架构

遵循 **渐进式披露（Progressive Disclosure）** 架构：平时仅占用百余 Token 元数据，触发复习任务后才按科目动态挂载专属方法论手册，并在学生工作区维护 `exam-prep/<科目>/` 跨会话记忆档案。

```mermaid
flowchart TD
    Trigger["触发复习任务"] --> Profile["Step 0: 建档握手 (00-course-profile.md)<br/>询问: ①听课基础水位(L1/L2/L3) ②距考试天数 ③指定教材/老师立场"]
    Profile --> Gate{"前置刚性门禁拦截"}
    Gate -->|"检测到法考书/讲义"| AskStd["拦截确认: 按马工程/统编教材标准 还是 法考口径?"]
    Gate -->|"遇不确定法条/司解/定义"| Search["强制检索现行有效法律、最新司解与权威教材原文"]
    Gate -->|"本校课件/笔记"| Route{"三大核心模式路由 + 按需加载部门法手册"}
    AskStd --> Search --> Route

    Route -->|"模式① 资料脱水"| M1["生成背诵讲义 (01-recitation-guide.md)<br/>• L1零基础: 人话破冰 + 30秒小剧场 → 考场默写块<br/>• >3天体系内嵌题型 vs <=48h纯考卷题型分册"]
    Route -->|"模式② 互动抽背"| M2["主动回忆唤醒 + 大白话→法言法语替换表<br/>(冲刺期可一键切为秒对答案极速流)"]
    Route -->|"模式③ 期末模拟卷"| AskQ["出卷前必先确认: 本院具体题型、分值配比、开闭卷与时长"]
    AskQ --> M3["组卷导出高校标准 AB双册 (.docx + A4 .pdf)<br/>四维拆点阅卷批改 (支持对话作答/文档/拍手写答卷照片)"]

    M1 --> Export["多模态交付: 讲义 Word+PDF / Anki记忆卡(.tsv) / 对话翻卡UI"]
    M2 --> Ledger["沉淀掌握度与失分病因账本 (02-mastery-tracker.md)"]
    M3 --> Ledger
```

---

## 五大部门法专属方法论矩阵

拒绝用同一种万金油套路应付所有法学科目，按科目自动加载纯正的大陆法系分析框架：

| 部门法集群 | 参考手册 | 内置核心答题范式与口径校准重点 |
| :--- | :--- | :--- |
| **民商法**<br/>`民总/物权/合同/侵权/公司法` | [`methodology-civil-commercial.md`](references/methodology-civil-commercial.md) | **请求权基础法定检索顺序**（契约→准契约→无因管理→物权→侵权→不当得利）；权利产生/未消灭/可行使三阶抗辩审查；2024 新《公司法》决议瑕疵与出资加速/失权核验 |
| **刑法**<br/>`刑法总论/刑法分论` | [`methodology-criminal.md`](references/methodology-criminal.md) | **马工程四要件 vs 二/三阶层双模板对照**（严防拿法考二阶层答马工程期末简答偏题）；一行为一议、**先正犯后共犯**铁律；易混罪名唯一区分锚点表 |
| **行政法与行诉**<br/>`行政法/行政诉讼法` | [`methodology-administrative.md`](references/methodology-administrative.md) | **行为定性 → 合法性六要素全检视（重点抓程序违法） → 救济途径定位**三步法；2024 新《行政复议法》复议前置与管辖重构核查；国务院纲要六原则 vs 教材学理原则打通 |
| **诉讼法**<br/>`民事诉讼法/刑事诉讼法` | [`methodology-procedural.md`](references/methodology-procedural.md) | 管辖→当事人/多数人诉讼→本证反证与证明责任分配/非法证据排除三分法→审理与再审救济**全程序节点挑刺清单**；补齐法考讲义缺失的诉权/诉讼标的/既判力理论 |
| **理论法·宪法·法史**<br/>`法理学/宪法学/中外法史` | [`methodology-jurisprudence-history.md`](references/methodology-jurisprudence-history.md) | 宪法**基本权利三阶层合宪性审查**（保护范围-国家干预-法律保留与比例原则）；法史**断代四维坐标卡片**防朝代串记；压轴论述题「概念原理—制度规范—中国法治实践」三层升华法 |

---

## 开箱即用提示词模板

安装完成后，把老师的 PPT / PDF / Word 讲义或法考书放进你的复习文件夹，直接复制以下任一话术发送给 Agent：

### 🆘 场景 1：一学期没听课，零基础“女娲补天”整理背诵稿
```text
救命，还有 5 天闭卷考《物权法》，我这学期几乎没听过课（零基础）！文件夹里是老师发的全部章节 PPT。
帮我按马工程和老师课件口径整理期末背诵讲义：先给我出全书考纲覆盖地图，再分章满血生成带“人话小例子+考场标准默写块”的背诵讲义，并导出打印版 Word 和 PDF。
```

### 🔄 场景 2：手头只有法考书，需要转换成高校期末马工程口径
```text
我没存课堂 PPT，手头只有这本《刑法》法考精讲 PDF，但我们学校期末按马工程《刑法学》（四要件体系）阅卷。
帮我把共同犯罪和犯罪停止形态这两章转换成符合马工程期末标准的背诵讲义，并标出法考口径和期末教材的差异点防我考场写串。
```

### 🧠 场景 3：考前靶向抽背 + 大白话矫正为法言法语
```text
距离《民法总则》考试还有 36 小时，开启互动抽背模式！重点抽背我“意思表示瑕疵、无权代理与表见代理、诉讼时效”，我漏点时先给一句线索提示我，答完帮我把大白话翻译成考场标准法言法语，记入错题账本。
```

### 📝 场景 4：直出高校标准期末模拟卷（AB双册 Word + PDF）与手写拍照精批
```text
帮我出一套《行政法与行政诉讼法》期末模拟试卷并导出高校标准试卷格式的 Word 和 PDF（拆试题卷与参考答案评分细则双册）。
本院今年题型我确认过了：单选 10×2分、名词解释 4×5分、简答题 3×10分、综合案例分析题 2×15分，闭卷 120 分钟。
```
```text
这是我刚手写做完拍下来的两道综合案例分析题照片（见附件图片），请按法学院严格阅卷官标准做四维拆点批改，重点帮我挑出“三段论事实涵摄断层”和漏掉的程序违法点！
```

---

## 项目架构

```text
law-exam-prep/
├── SKILL.md                                   # 主控路由、建档握手与五大前置刚性门禁
├── install.sh                                 # 跨 Agent 平台一键安装/更新脚本
├── LICENSE                                    # MIT 开源许可证
├── assets/                                    # 真实生成物高清排版实拍展示图
├── references/                                # 按需渐进加载的部门法方法论与阅卷标准库
│   ├── methodology-civil-commercial.md        # 民商法：请求权基础检索与准鉴定式审查
│   ├── methodology-criminal.md                # 刑法：马工程四要件 vs 阶层论双模板对照
│   ├── methodology-administrative.md          # 行政法：定性-合法性审查-复议诉讼救济三步法
│   ├── methodology-procedural.md              # 民诉/刑诉：全程序节点挑刺与证据审查清单
│   ├── methodology-jurisprudence-history.md   # 法理/宪法/法史：基本权利三阶层与三层论述法
│   ├── exam-question-templates.md             # 各题型满分默写字数规范、微案例防坑与四维评分表
│   └── student-archive-templates.md           # 学生本地科目档案三件套模板 (画像/讲义/错题账本)
└── scripts/                                   # 零第三方 pip 依赖的原生 OpenXML / PDF / Anki 引擎
    ├── export_exam_paper.py                   # 高校标准期末试卷 AB双册 (.docx + A4 .pdf) 导出器
    ├── export_recitation_doc.py               # 背诵讲义走廊打印版 (.docx + A4 .pdf) 导出器
    └── export_anki_tsv.py                     # 背诵主档一键提取 Anki 记忆卡包 (.tsv)
```

---

## 贡献与反馈

欢迎各法学院同学提交 PR 补充更多部门法（如国际公法/国际私法/国际经济法、经济法、环境资源法、知识产权法分论）的专属案例审查清单，或在 Issue 中反馈各院校特色题型版式需求！如果这个 Skill 帮你在期末周顺利过关斩将，欢迎点一颗 ⭐ **Star** 分享给室友！
