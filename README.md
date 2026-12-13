# PPT 换电脑预检

答辩前一天，你在自己电脑上看过好几遍，封面没问题。到了教室，标题多折了一行，把下面的名字压住了。

这个工具把两台电脑导出的 PDF 逐页对照，优先告诉你哪里可能跑版。打开 [四页离线报告](example/sample-report.html) 就能试读：第 1 页标题被刻意移动，另外 3 页不变。这个合成样例演示工具怎么报位置变化，不是 PowerPoint 换字体的实测。

## 在 Windows 上怎么用

1. **两台电脑各导出一份 PDF。** 用同一版 PPT 和实际放映的软件，保持页序相同。还没拿到教室电脑？用 [原页 PDF](example/baseline.pdf) 和 [移位 PDF](example/shifted.pdf)。
2. **全部解压，双击 `Start-Windows.cmd`。** 缺组件时按 Y 下载到项目目录，按 N 退出。只想先看效果，直接双击样例报告，不用配置依赖。
3. **选两份 PDF，点「比较 PDF」。** 先看排在前面的页。要保留结果，点「下载离线报告」后再关窗口；报告含文稿原图。

不更改原稿，比较在本机完成。**只能看静态页面，不能测试动画、音频、视频、演讲者视图或投影。** 不会自动判断问题究竟来自字体、软件还是导出设置。Windows 仅支持对比两个 PDF；Linux 的单文件缺字体预演是可选项。

## 为什么同一页有时会变

同一个字体名换到另一台电脑，可能找不到对应的字体。替代字体稍宽一点，标题就装不下了。程序会对照文字的行数、位置和渲染出的画面；纯图片只能比较画面。它能告诉你哪里变了，不会把所有变化都归咎于字体。请保持两份 PDF 的页序相同，程序不自动匹配重排的页面。

## 首次配置与离线使用

工具优先使用已配好的环境。在包含共享 Python 的整合包中，程序会认出 `../runtime/python/python.exe`，缺 Poppler 就**只补 Poppler**。单独下载本项目且依赖不齐时，需要全部三个组件。按 Y 后才会联网；校验成功后解压到 `.runtime`，自动比较四页样例。无需管理员权限，不修改系统 PATH。

如果网络不方便，按下面的链接预先准备好文件。共享运行环境已就绪时，只需把第三项保存为 `offline/poppler.zip`，再双击启动并按 Y。也可以把完整 Poppler 解压进 `.runtime/poppler/`，保留 DLL 和数据目录，在命令行运行 `Start-Windows.cmd --check`，看自检结果。

**配置要求**：Windows 10/11 x64，系统自带的 `curl.exe`、`tar.exe`、Windows PowerShell。仅使用经固定 SHA-256 校验的 [Python 嵌入包](https://www.python.org/downloads/release/python-31411/)、[Pillow 官方 wheel](https://pypi.org/project/pillow/13.0.0/#files) 与 [Poppler Windows 第三方构建](https://github.com/oschwartz10612/poppler-windows/releases/tag/v26.09.0-0)。依赖二进制未随仓库分发，请勿将装好后的 `.runtime` 或 `offline` 目录推送到仓库。

**单独使用且没有 Python 时**，将三个原始文件分别下载并改为链接文字所示的文件名，放入 `offline` 子目录，缺少的部分会在你确认后联网补齐。检查摘要失败即停，不要跳过校验。

- [python.zip](https://www.python.org/ftp/python/3.14.11/python-3.14.11-embed-amd64.zip)：`52b9775fe08eb7344068fb2ea161482cd78fdccbbe921603271cd60aaaec5964`
- [pillow.whl](https://files.pythonhosted.org/packages/50/e2/7ad17747517e4c813dca78257d6bb593466f8231baf1384bc98d92745edb/pillow-13.0.0-cp314-cp314-win_amd64.whl)：`f7cbb7a64e7ec664775195e4f81923bc8a93d9451b963f844e59118f63147a7a`
- [poppler.zip](https://github.com/oschwartz10612/poppler-windows/releases/download/v26.09.0-0/Release-26.09.0-0.zip)：`7a6f256a0ddf7536182246a5733331bf4677cbcc34f4663774947ad34556c8d0`

**排错**：在工具目录运行 `Start-Windows.cmd --check` 检查依赖，或 `Start-Windows.cmd --self-test` 试比较 4 页样例报告，二者不会下载。遇到下载失败可用上面的离线方法，失败残留 `.prepare-*` 目录可自行移除。若现有 `.runtime` 不能工作，请先将该目录移走或重命名，再重开。若机器策略限制脚本或缺 DLL，请勿绕过系统限制，改用已配置好依赖的电脑。可用 `Start-Windows.cmd --no-open` 手动将显示的网址复制到浏览器。

## Linux 与手动启动

需要 Python 3.10+、Pillow、Poppler（`pdfinfo`、`pdftotext`、`pdftoppm` 在 PATH）。缺字体预演另需 Linux、LibreOffice、Fontconfig、libseccomp2 和 `pdffonts`；详情见 [渲染依赖](renderer/README.md)。可运行 `python launcher.py --self-test` 验证双 PDF 样例，再运行 `sh Start-Linux.sh` 启动。

    python -m pip install -r requirements.txt
    python launcher.py

检查结束后页面会自动打开按风险排序的报告。网页单次最多比较 100 页，长材料可在两份 PDF 中选择相同的页码范围分批比较。程序只监听本机 127.0.0.1。浏览器在本机交换文件，不上传云端；程序正常退出时清理临时目录。建议只分析你信任的文件。报告是自包含 HTML，包含两份材料的页面图像，请确认谁能看后再分享。

## 命令行（CLI）

手选要模拟缺失的字体只支持 Linux 命令行。先按 [样例说明](fixtures/README.md) 生成 PPTX。以下第一条用生成的样例和包内的样例字体；检查自己的文稿时换成自己的 PPTX 与本机已装字体。若需加入合法的本地字体目录，可用 `--font-dir`。直接比较两份 PDF 不需要模拟或指定字体。

    python render_profiles.py fixtures/font-switch.pptx output --font-dir fixtures/fonts --hide-font "Barlow Condensed"
    python compare_render.py output/base.pdf output/target.pdf 报告.html --render-meta output/render.json --json metrics.json
    python compare_render.py 原机.pdf 目标机.pdf 报告.html

## 验证范围

- Linux：样例四页比较、单元测试及本机网页报告入口；Linux 单文件预演的复现方式见 [样例说明](fixtures/README.md)。
- Windows x64：使用预先校验的便携 Python、Pillow 和 Poppler，通过启动器生成并下载了四页 PDF 对照报告。测试使用本机网页接口；未验证默认浏览器自动打开和首次联网下载。详见 [RELEASE.md](RELEASE.md)。
- 两份公开 PDF 由 [原始生成脚本](example/build_demo.py) 制作，没有内嵌字体文件。

原创代码和文档采用 MIT；第三方项目及样例字体授权见 [THIRD_PARTY.md](THIRD_PARTY.md)。
