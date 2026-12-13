# 同一 PPTX 的两种字体环境

这是本工具的**真实静态渲染适配器**。它不会推断 Windows 或 WPS 的实际排版。基线是当前 Linux 电脑对渲染器可见的系统字体（以及你显式提供的字体目录），目标是同一批字体中仅屏蔽指定字体族。两个私有 LibreOffice 配置各从同一份未改动的 PPTX 导出 PDF。系统字体不会被卸载，不修改用户的 Office 配置，全程本地，无账户、网络服务或模型 API。

## 运行

需要 Python 3.9+（推荐 3.10 及以上）、Linux、LibreOffice Impress、Fontconfig、Poppler 工具和 libseccomp2。Debian/Ubuntu 上相应的软件包通常为 `libreoffice-impress fontconfig poppler-utils libseccomp2`。用包管理器安装与实际运行是分开的；本程序不联网安装任何东西。包内仅附 [OFL 授权的样例字体](../fixtures/fonts/OFL.txt) Barlow Condensed 常规字重，不会自动安装，其他字体请自行合法提供。

从项目根目录：

```sh
python3 fixtures/build_fixture.py # 如尚未生成样例；额外依赖见 ../fixtures/README.md
python3 render_profiles.py fixtures/font-switch.pptx out/example --font-dir fixtures/fonts --hide-font "Barlow Condensed"
python3 render_profiles.py my-talk.pptx out/mytalk --font-dir /path/to/local-fonts --hide-font "My Heading Font"
```

`--hide-font` 可多次传入。默认会优先从幻灯片直接声明的字体中选一个本机已安装的字体，没有才尝试主题或样式声明；自动选择不是在确定哪种字体最危险。显式指定的字体在基线中不存在时，会报错而不是制造差异。可用 `fc-list : family` 查看本机字体。输出目录可以不存在，但不能含同名结果，以免误覆盖。不能保证所有被屏蔽字体都影响内容；工具会区分“环境有变”和“PDF 确有变化”。

- `base.pdf`：本机字体基线。
- `target.pdf`：仅隐藏所选字体的对照环境。
- `render.json`：同一源文件 SHA-256、实际 LibreOffice 版本、源页数和 PDF 页数、隐藏字体、两个 PDF 中的字体名及嵌入状态和差集。字体清单来自 Poppler 的 `pdffonts`，不是根据源码猜的。若版式和字体名均无变化，这是有价值的阴性结果；不要用 PDF 文件哈希不同断定有排版问题，因为时间等元数据可能变化。
- 在 `base/target.fontconfig_match` 中看到的匹配仅是 Fontconfig 的预测，不等于 LibreOffice 针对每个字符的回退决定。文档级 `font_diff.added/removed` 也不能证明某个文本框的字体映射；结合逐页视觉和文本证据使用。没有文字的幻灯片可能根本没有字体条目。

## 支持边界

只收本地、未加密的普通 PPTX。导出包括隐藏页；输出页数必须与源幻灯片顺序表一致，否则拒绝发出可能错位的报告。宏、活动对象、外部链接、嵌入式工作簿／OLE 和内嵌字体等暂不进入自动渲染。标准打印设置二进制只有在路径、关系及 MIME 均吻合时接受。输入被保护机制拒绝时不会悄悄放开限制；可自行用原演示软件导出两份 PDF，直接走项目的 PDF 对比流程。

每个进程使用独立的私有临时 HOME、Fontconfig 缓存和 LibreOffice 配置，没有受信任的宏目录。Linux seccomp 禁止转换子进程创建非 Unix-domain 网络套接字，配合超时、子进程组退出和归档限额。不修改原文件。这不是完整的虚拟机或敌对附件服务；只应从自己或可信来源的资料渲染。不要把它直接暴露为公共上传服务。

**不是跨 Office 保真性证明。** 本机译成 PDF 的效果不能充当 PowerPoint、WPS、macOS、指定教室或投影机上的实测。播放、动画、音视频、颜色配置、显示器缩放等不在此适配器范围内。要判定某台电脑的真实结果，请在那台电脑的实际应用里导出目标 PDF，与作者提供的基准 PDF 比较。

## 验证

```sh
python3 -m unittest discover -s renderer -p 'test_*.py' -v
```

测试使用已有的四页合成 PPTX，不读取私人演示文稿。它验证普通打印设置、防止外部链接／内嵌附件、实际隐藏字体后的 PDF 嵌入字体差、无关字体时不捏造变化、隐藏幻灯片仍被导出、原文件内容与已有结果不被改写。没有指定字体或本地渲染环境时，真实字体测试会明确跳过。无需联网。对于不同 Linux 环境，实际替代字体可能不同；正因如此，发布物记录 PDF 里的字体而不预设替代名。
