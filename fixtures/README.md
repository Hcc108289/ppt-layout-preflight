# 换电脑时，标题会不会跑版？

这套脚本用于 Linux 缺字体复现。公开包的 [双 PDF 示例](../example/sample-report.html) 是另一个独立、无嵌入字体的合成案例；下面的 PPTX 与实际导出图需在本机生成，不随包分发。

## 示例里实际放了什么

| 页 | 内容 | 应该看到的结果 |
|---|---|---|
| 1 | 校园活动封面，英文标题用 Barlow Condensed，下方另有中文副标题 | 屏蔽这一字体后，原来在同一行的 “midnight” 移到下一行，压住中文副标题。 |
| 2 | 可编辑的普通站点时刻表，未使用被屏蔽字体 | 两次实际渲染一致，不应报警。 |
| 3 | 整页图片路线图 | 两次图像一致；报告应该说明本页没有可提取的文字，不能声称查过换行。 |
| 4 | 值班表，只有右上角的小标签 B7 使用目标字体 | 字形略有不同，但信息没有重新换行，不应报成版式问题。 |

由脚本生成的 **font-switch.pptx** 是可编辑样例；全篇为虚构的课程答辩和校园路线，不代表真实运营信息。样例中的文本、形状和路线图均在此项目中创作。**fonts/** 仅附复现必需的 Barlow Condensed 常规字重（未经修改）以及其原始 SIL Open Font License 1.1。这个目录不会安装字体或改动系统。

## 怎样复现

在支持独立 Fontconfig 配置的 Linux 环境安装主项目依赖。为重现示例中的中文，应安装 **Noto Sans CJK SC**；另用 **Liberation Sans** 排西文。字体缺失时，其他机器的实际替代字体和版面可能不同。

安装 python-pptx（仅样例生成需要）后，从项目根目录运行：

~~~sh
python fixtures/build_fixture.py
~~~

再运行：

~~~sh
# 两次真实渲染、对比、独立测量和“同一份 PDF 对自身”负对照
python fixtures/check_fixture.py new-run

# 只重算对比和独立测量，核对输入文件与原渲染记录中的 SHA-256 后进行
python fixtures/check_fixture.py new-run --reuse-pdfs
~~~

如只想试产品命令：

~~~sh
python render_profiles.py fixtures/font-switch.pptx render-test --hide-font "Barlow Condensed" --font-dir fixtures/fonts
python compare_render.py render-test/base.pdf render-test/target.pdf render-test/report.html --render-meta render-test/render.json --json render-test/comparison.json
~~~

重新生成样本需要额外的 python-pptx、Pillow、Fontconfig、本地 Noto Sans CJK SC 和 Liberation Sans：

~~~sh
python fixtures/build_fixture.py --out rebuilt.pptx
python fixtures/make_preview.py new-run new-preview.png
~~~

本次两份 PDF 都是从**同一份 PPTX** 的原始字节经 LibreOffice 导出的。只有目标配置隐藏 Barlow Condensed。PDF 内实际字体清单显示基准使用 BarlowCondensed-Regular，目标出现 NotoSans-Regular。标题由 1 行变 2 行；其余三页无版式报警。包含的测试记录以 72 DPI 对比图像，在 RGB 任一通道差异超过 18 时计数。它与产品报告使用不同的分辨率、平滑和阈值，两个百分比不应直接比较。详细数据由检查脚本写入所选输出目录。

验证的是**这个真实样例对一个缺字体情景的静态响应**，不是 PowerPoint、WPS、目标电脑、动画、视频、放映效果或所有演示稿的实测通过率。
