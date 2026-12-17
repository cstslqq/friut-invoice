🍎 水果票据 (Fruit Invoice)

纯本地离线 OCR · PDF 发票直读 · 智能结构化提取 · 无缝粘贴神器

保护您的数据隐私，像切水果一样轻松处理发票、名片与表格。

水果票据 是一款无需联网、完全在本地运行的轻量级文字识别提取工具。只需截图、拖入图片或拖入电子发票 PDF，即可利用本地 AI 引擎极速提取文字，并自动结构化为发票字段、名片信息或 CSV 表格，一键复制直接粘贴至 Excel、飞书或 Notion。

✨软件截图

![2A0A3865-C1D4-4195-B9B1-2B74C0E3B36C.png](https://raw.gitcode.com/user-images/assets/11515233/7ec84234-7353-4874-9ee5-4071e5e42465/2A0A3865-C1D4-4195-B9B1-2B74C0E3B36C.png '2A0A3865-C1D4-4195-B9B1-2B74C0E3B36C.png')
![7EC35380-2F86-418e-B9C7-2177CA5F2683.png](https://raw.gitcode.com/user-images/assets/11515233/d6c57e33-393c-4816-a717-1f2c7e4fff56/7EC35380-2F86-418e-B9C7-2177CA5F2683.png '7EC35380-2F86-418e-B9C7-2177CA5F2683.png')
![06D692D5-867C-41f8-ACE3-C48A53400B33.png](https://raw.gitcode.com/user-images/assets/11515233/1022f1f0-9b54-4c9f-9298-5bae088dde50/06D692D5-867C-41f8-ACE3-C48A53400B33.png '06D692D5-867C-41f8-ACE3-C48A53400B33.png')
![067BE4F7-211C-476f-824D-0AC73BA5E7BB.png](https://raw.gitcode.com/user-images/assets/11515233/549e402a-3220-4461-b15a-69c3dd9bc9f3/067BE4F7-211C-476f-824D-0AC73BA5E7BB.png '067BE4F7-211C-476f-824D-0AC73BA5E7BB.png')

📥 下载地址

GitCode（含绿色免安装包，推荐）：https://gitcode.com/cstslqq/friut-invoice

GitHub（无安装包，需自行编译打包）：https://github.com/cstslqq/friut-invoice

说明：GitHub 仓库不提供安装包下载，需自行编译打包；图省力可直接到 GitCode 下载现成绿色免安装包。

🔗 访问地址

https://gitcode.com/cstslqq/friut-invoice

https://github.com/cstslqq/friut-invoice

✨ 核心功能

🔒 绝对离线，杜绝泄密：内置轻量级本地 AI 引擎，断网状态下完美运行，数据 100% 留在您的电脑中，不传云端。

📄 PDF 电子发票直读：支持直接拖入含文本层的电子发票 PDF（如全电发票），毫秒级直读发票号码、开票日期、金额、税号、明细等字段，无需截图，准确率极高；扫描件 PDF（无文本层）可使用截图识别。

⚡ 极简工作流：截图/拖图/拖 PDF → 自动识别 → 一键复制 → Ctrl+V 粘贴，告别繁琐的手动录入。

🧠 智能结构化：自动提取发票核心字段（金额、日期、税号、明细）、名片信息（姓名、电话）以及复杂表格，支持一键转为 Markdown / CSV / Excel。

🚀 极速启动：基于 PySide6 打造原生 Windows 界面，轻量无广告，即开即用。

💼 适用场景

财务/报销：纸质发票拍照或拖入电子发票 PDF，一键提取金额与税号，直接粘贴到报销单。

商务/销售：名片拍照，秒提姓名电话公司，轻松导入通讯录。

数据分析：网页或 PDF 截图中的表格，直接转为可编辑的 CSV 格式，粘贴进 Excel 不乱码。

涉密办公：处理敏感合同、内部报表，物理隔绝外部网络风险。

🛠️ 技术栈

Python：python>=3.10.11

GUI：PySide6

OCR 引擎：支持 PaddleOCR / PaddlePaddle（PP-OCR 移动端离线模型） 与 RapidOCR（ONNX Runtime，PP-OCR 移动端离线模型，纯 CPU 推理）

PDF 解析：pdfplumber + pypdfium2（文本层直读 + 内嵌预览）

图像处理：OpenCV（opencv-python-headless）、NumPy、Pillow

结构化提取：正则与规则引擎

本地持久化：SQLite3

剪贴板与导出：pyperclip、openpyxl（CSV / Markdown / Excel）

打包分发：PyInstaller

🚨 【必读】安装与使用重要提示

在您首次安装和使用本软件之前，请务必了解以下三点（非常重要）：

🛡️ 关于杀毒软件误报
由于本软件采用原生编译打包，并内置了本地 AI 模型库（包含大量动态链接库 .dll 文件），部分杀毒软件（如 360、火绒、Windows Defender 等）可能会弹出“未知风险”或“拦截提示”。

解决方法：这是独立软件常见的误报现象。请放心，本软件无任何恶意代码。若被拦截，请点击“允许程序所有操作”或将其“添加至信任区/白名单”。

⏳ 关于首次启动速度
双击软件快捷方式后，程序可能会在后台“黑屏”或“无响应”约 1~3 秒。

原因：这是因为软件正在将本地的离线 AI 模型从硬盘加载到您的电脑内存中。

说明：这属于正常现象，请耐心等待界面弹出。加载完成后，后续的识别速度均可达毫秒级。若本批次全部是 PDF 文件，则无需等待 OCR 引擎加载，直接进入识别。

🔒 关于隐私安全

本软件为纯本地工具。您可以尝试拔掉网线或关闭 Wi-Fi 后再进行识别，软件依然能完美工作。它不会偷偷收集您的任何图片、PDF、文字或个人信息。

🚀 快速开始

1.下载安装：

前往 GitCode 下载页 获取绿色免安装包。（GitHub 仓库需自行编译打包）

2.唤起软件：

双击桌面的“水果票据”快捷方式。

3.导入图片 / PDF：

将图片或电子发票 PDF 拖拽到软件窗口，或按下 Win + Shift + S 截图后在软件内按 Ctrl + V 粘贴。

4.提取与粘贴：

点击“开始识别”，在下方选择您需要的格式（Markdown / CSV / 纯文本 / 导出 Excel），点击“一键复制”，前往目标软件 Ctrl + V 即可。

❓ 常见问题 (FAQ)

Q: 提示缺少 VCRUNTIME140.dll 怎么办？

A: 极少数未更新过系统补丁的 Windows 可能会遇到此问题，请去微软官网下载并安装最新的 Microsoft Visual C++ Redistributable 即可解决。

Q: 为什么识别出来的文字有错别字？

A: 本版本基于开源的 PP-OCR 同源模型（通过 RapidOCR / ONNX Runtime 推理），对印刷体准确率极高。若拍摄的发票存在严重弯曲、反光或模糊，可能会影响准确率。建议尽量在光线充足、拍摄平整的情况下使用；低置信度结果会以红字标记，可双击单元格手动修改或右键重识别。

Q: 拖入 PDF 后提示“无文本层 / 请截图识别”？

A: 说明该 PDF 是扫描件，内部不含可提取的文本层。请使用系统截图（Win + Shift + S）后按 Ctrl + V 粘贴，或在 PDF 阅读器中打开后截图识别。

Q: 拖入 PDF 后提示“被文档加密系统透明加密”？

A: 该文件被单位的文档加密/防泄漏系统（如亿赛通 E-SafeNet、绿盾、IP-Guard 等）保护，当前程序不在加密系统白名单中，读到的是密文。请让 IT 将 FruitInvoice.exe 加入加密系统受信任进程，或先用白名单程序（Adobe / WPS / 浏览器）打开 PDF 另存为明文副本再拖入。

Q: 支持苹果 Mac 电脑吗？

A: 目前 v1.X 版本主要针对 Windows 环境（Windows 10 / 11）编译发布。Mac 版本正在适配计划中。

☕ 赞助与支持

如果“水果票据”帮你节省了宝贵的时间，或者你单纯喜欢这个无广告、纯本地的良心小工具，欢迎请开发者喝杯咖啡 ☕！你的每一份支持，都是持续更新、适配更多场景（如接入更强大的表格识别、Mac 版本等）的最大动力。

<div align="center"> <img src="https://raw.gitcode.com/user-images/assets/11515233/0db10e1a-632a-4074-b1d8-1d9d573ec29c/IMG_8976.jpeg" width="220" alt="微信赞赏码" style="margin-right: 30px; border-radius: 8px;"/> <img src="https://raw.gitcode.com/user-images/assets/11515233/f03efb3f-79e4-4355-88df-7fa551b335a0/IMG_8975.jpeg" width="220" alt="支付宝赞赏码" style="border-radius: 8px;"/> </div>