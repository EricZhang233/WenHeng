# <img src="Resources/WenHeng.png" width="52" alt=""> 文衡公文 · WenHeng

文衡是面向 Windows 桌面版 Microsoft Word 的公文排版加载项。打开 **视图** 右侧的 **文衡公文** 选项卡，可以从空白模板起草、整理已有文字稿，或在右侧窗格查阅 GB/T 9704—2012《党政机关公文格式》。

## 安装

使用 x64 Windows、桌面版 Word 和 .NET Framework 4.8。需要 Office 互操作程序集。网页版 Word、macOS 和 WPS 不在本项目支持范围内。

1. 保存文档并退出所有 Word 窗口。
2. 运行 `WenHeng_Setup_<版本>.exe`。ESI 默认安装到当前用户的 `%LOCALAPPDATA%\Programs\EricSoft\WenHeng`。
3. 重新启动 Word。如果找不到选项卡，打开 **文件 → 选项 → 加载项 → 管理 COM 加载项 → 转到**，查看「文衡公文」是否勾选。

安装不需要导入 VBA 或降低宏安全级别。加载项随 Word 加载，普通新建仍使用 Word 的默认模板。只有点 **新建公文** 才会使用内嵌的无宏模板。

## 从起草到交稿

| 任务 | 入口 | 对文档的影响 |
| --- | --- | --- |
| 起草正式通知 | 机关信息 → 保存设置 → 生成通知 | 用已保存的机关全称和代字生成框架，文号年份及序号须人工核对 |
| 整理已有稿件 | 整理文稿 → 生成排版副本 | 新建副本，识别标题、主送机关、正文、附件和落款，保留手打序号 |
| 清理空格 | 整理文稿 → 清洗并生成 | 副本会去掉段首尾空格及汉字之间的连续空格，注意复核人名 |
| 调整页面 | 页面版式 | 更改当前文档的纵向节，保留横向节 |
| 调整标题与分页 | 整理文稿 → 分行或优化当前公文 | 修改当前公文，可用 Ctrl+Z 撤销 |
| 对照标准 | 排版自查 → 查标准 | 查看相关条文，也可以在执行标准中搜索文号、条款号或图名 |

副本功能面向单节纯文字稿，最多 800 段。页眉、页脚、书签和原有格式不会复制。含表格、自动列表、修订或域的稿件请单独处理。自查只覆盖部分格式要求，发文前仍需核对文种、用印、署名和版记。

标准阅读页根据所提供的 PDF 转排，包含 12 幅式样图。条文以[国家标准全文公开系统](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=F3CC9BEF482524C895FDA7A08BB4A70E)公布的版本为准。

## 命令行

在安装目录使用 PowerShell 7。执行编辑命令前请确认当前 Word 窗口和选区。帮助、标准检索和机关信息管理可离线使用。

```powershell
.\WenHeng.exe -help
.\WenHeng.exe skill
.\WenHeng.exe standard 7.2.5
.\WenHeng.exe agency get
.\WenHeng.exe report review
.\WenHeng.exe run new
```

若 ESI 安装结束后注册失败，退出 Word，在安装目录运行 ` .\WenHeng.exe register` 后重新打开 Word。日志位于 `%LOCALAPPDATA%\EricSoft\WenHeng\WenHeng.log`。

## 从源码构建

构建机需要 PowerShell 7、Git、.NET Framework 4.8 编译器，以及带 MSVC 和 Windows SDK 的 Visual Studio C++ 工具链。构建时无需安装 Office。首次构建从 NuGet 获取 MicrosoftOfficeCore 15.0.0，校验包的 SHA-256 和程序集标识后用作编译引用。运行加载项仍需桌面版 Word。请在仓库根目录运行。

```powershell
pwsh.exe -NoProfile -File .\build.ps1 -Configuration Debug
pwsh.exe -NoProfile -File .\build.ps1 -Setup
```

普通构建产出命令行程序和 Word 加载项。打包命令读取 [Version.cs](Version.cs)，用 [ESI 配置](installer/installer.yaml) 指定的版本构建安装程序。生成物位于 `bin\Release`，临时工作区位于同级的 `.temp\WenHeng`。已有同级 EricSoftInstaller 源码时，可加 `-LocalEsi` 使用本地构建器。

## 卸载与数据

退出 Word，在 Windows **设置 → 应用 → 已安装的应用** 中卸载 WenHeng。机关配置位于 `HKCU\Software\EricSoft\WenHeng`，默认保留。卸载时取消保留数据可清除这项配置。本机维护程序、模板缓存和日志位于 `%LOCALAPPDATA%\EricSoft\WenHeng`，卸载后可能保留。已创建的文档不会随卸载删除。

开发者 **EricSoft** · 作者 [EricZhang](https://github.com/EricZhang233)
