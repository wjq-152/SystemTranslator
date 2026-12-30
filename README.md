# 划词翻译（Windows 全局取词，第一版）

把“浏览器划词翻译插件”的能力搬到整个 Windows 桌面：**鼠标悬停非中文文字 → 出现蓝色「译」按钮 → 点击弹出译文卡片**。系统右键菜单保持原样，不修改、不拦截。

> **📝 新手小白制作**
> 这是一个新手小白边学边做的练手项目：界面比较朴素、代码也还比较青涩，可能存在 bug 或未覆盖的场景。欢迎 Issue / PR 指正；使用前请自行评估风险，作者不对使用本程序造成的任何损失负责。

- 正式程序：[dist/SystemTranslator.exe](dist/SystemTranslator.exe)
- 懒人下载：[dist/SystemTranslator-分享包.zip](dist/SystemTranslator-分享包.zip)（exe + 默认配置 + 说明）
- 默认翻译引擎：MyMemory（免费、无需注册、无需 API Key）
- 可选增强：DeepSeek API，仅在手动点击「AI 精译」时调用
- 运行环境：Windows 10/11 x64，系统自带 .NET Framework 4.8（无需安装 Python / Node / AutoHotkey）
- 程序图标：蓝底白字「译」，与托盘图标一致，已嵌入 exe

## 功能简介

- **全局悬停取词**：鼠标停在浏览器、Word 等程序的非中文文字上约 0.5 秒，光标旁出现蓝色「译」按钮；出现按钮时不调用翻译接口，点击后才翻译。
- **划词翻译**：拖选文字，选区旁出现「译」按钮；中文自动译英文，其他语言自动检测后译中文。
- **保留系统右键菜单**：选中文字右键时，系统菜单照常弹出，同时程序在旁边提供「译」按钮。
- **范围可选**：译文卡片可在「单词 / 句子 / 段落」间切换，支持「复制译文」；卡片置顶但不抢输入焦点。
- **省额度设计**：普通翻译默认走 MyMemory 免费引擎；DeepSeek 只在手动点击「AI 精译」时调用；相同文本命中本地缓存。
- **轻量常驻**：单文件 exe、系统托盘常驻、默认配置自动生成；不需要安装 Python、Node 或 AutoHotkey。
- **快捷操作**：`Alt + T` 翻译当前选区，`Esc` 关闭译文卡片或悬浮按钮。

## 效果

![翻译弹窗预览](docs/preview.png)

## 快速开始

1. 双击运行 `dist/SystemTranslator.exe`（文件图标即蓝底白字的「译」）。
2. 右下角托盘出现蓝色「译」图标，并提示“划词翻译已启动”。
3. 打开浏览器或 Word，把鼠标停在**非中文单词**上约 0.5 秒，光标旁出现蓝色「译」按钮。
4. 点击「译」，弹出译文卡片；可在 `单词 / 句子 / 段落` 之间切换范围，点击「复制译文」复制结果。
5. 退出：右键托盘图标 →「退出」。右键托盘图标还可以暂停、打开配置文件、打开程序目录；双击托盘图标打开配置文件。

> **找不到托盘图标时**：Windows 11 默认会把新出现的托盘图标放进任务栏右下角的 `^`（显示隐藏的图标）里；把它拖到任务栏，或在「设置 → 个性化 → 任务栏 → 其他系统托盘图标」中打开「划词翻译」。如果那里也没有，请确认 exe 没有继承 Low 完整性标签（见下方“已知边界”）。

## 三种使用方式

### 1. 悬停取词
- 鼠标在非中文文字上停留约 0.5 秒，出现「译」按钮；**出现按钮时不调用翻译接口**。
- 点击「译」后弹窗，默认翻译光标所在的句子；可切换为单词或段落。
- 中文不触发悬停按钮；数字、纯标点不触发。

### 2. 划词翻译
- 用鼠标拖选文字，松开后选区旁出现「译」按钮，点击即弹出译文。
- 中文选区会自动译为英文；其他语言自动检测并译为中文。
- **系统右键菜单完全保留**。选中文字后右键，系统菜单照常弹出，同时程序也会尝试在光标旁显示「译」按钮。
- 如果系统右键菜单挡住了「译」按钮：先按 `Esc` 收起系统菜单，再点「译」；或者直接使用选区旁自动出现的按钮。

### 3. 快捷键
- `Alt + T`：直接翻译当前选中的文字（不需要找按钮）。
- `Esc`：关闭译文卡片或悬浮按钮。
- 点击译文卡片外部区域也会关闭卡片。

## 翻译引擎与额度

### 默认：MyMemory（免费）
- 无需注册。匿名额度约 5,000 字符/天，按字符计算，回复缓存后可减少消耗。
- 需要更多额度时，可在配置里填写 `myMemoryEmail`（MyMemory 官方说明填写有效邮箱可提升到 50,000 字符/天；邮箱会作为 `de` 参数发送给 MyMemory）。
- 长文本会自动按句/空白切块为不超过约 480 字符的片段再拼接；相同文本命中本地缓存时不发请求。
- 注意：MyMemory 是机器翻译记忆库，译文质量一般，适合先跑通；对质量要求高时请启用 DeepSeek。

### 可选：DeepSeek（手动精译）
1. 用记事本打开程序同目录的 `translator.config.json`。
2. 填写：
   - `"deepSeekEnabled": true`
   - `"deepSeekApiKey": "你的 API Key"`
   - 可选修改 `"deepSeekModel"`（默认 `deepseek-chat`）和 `"deepSeekBaseUrl"`（默认 `https://api.deepseek.com`）。
3. 保存后退出并重新启动程序。
4. 译文卡片底部会多出「AI 精译」按钮。**只有点击它才会调用 DeepSeek**；普通翻译始终走 MyMemory，不会偷偷消耗 DeepSeek 额度。
5. 发送给 DeepSeek 的提示词只要求翻译当前范围文本并限制输出长度；结果同样写入本地缓存。

> API Key 以明文保存在本机的 `translator.config.json`，不会上传到除 DeepSeek 以外的服务。请不要把这个配置文件分享给别人。

## 配置文件 `translator.config.json`

程序首次运行会在 exe 同目录自动生成；修改后需要重启程序（托盘「打开配置文件」会直接打开它）。

| 字段 | 默认值 | 说明 |
|---|---|---|
| `hoverDelayMs` | `550` | 悬停多久后出现「译」按钮（毫秒，允许 200–5000） |
| `hoverEnabled` | `true` | 是否启用悬停取词 |
| `selectionPillEnabled` | `true` | 拖选文字后是否显示「译」按钮 |
| `rightClickPillEnabled` | `true` | 右键选中文字时是否同时显示「译」按钮 |
| `myMemoryEmail` | `""` | 可选，填 MyMemory 账号邮箱以提升每日额度 |
| `deepSeekEnabled` | `false` | 是否显示并使用「AI 精译」 |
| `deepSeekApiKey` | `""` | DeepSeek API Key |
| `deepSeekBaseUrl` | `https://api.deepseek.com` | DeepSeek 或兼容接口的 Base URL |
| `deepSeekModel` | `deepseek-chat` | 模型名 |
| `debug` | `false` | 调试日志开关；开启后会在 exe 同目录写入 `translator.log`，其中可能包含被翻译的文字，排障完请关闭或删除 |

## 文件说明

| 文件 | 说明 |
|---|---|
| `dist/SystemTranslator.exe` | 可直接运行的正式程序 |
| `dist/translator.config.json` | 默认配置（DeepSeek 关闭、调试日志关闭） |
| `dist/SystemTranslator-分享包.zip` | 可直接发给别人的压缩包：exe + 默认配置 + 本说明 |
| `docs/preview.png` | 实测译文卡片截图 |
| `docs/app_icon_preview.png` | 程序图标各尺寸预览 |
| `src/Translator.cs` | 全部源码（单文件 C#，WinForms + UI Automation） |
| `src/app.manifest` | DPI 与权限清单（asInvoker，不要求管理员） |
| `src/app.ico` | 多尺寸程序图标（16–256 像素），编译时通过 `/win32icon` 嵌入 exe |
| `docs/make_icon.py` | 生成 `app.ico` 与图标预览的脚本（仅重新制作图标时需要） |
| `docs/pack_share.py` | 生成 `SystemTranslator-分享包.zip` 的打包脚本 |
| `build.ps1` | 使用 Windows 自带 `csc.exe` 一键编译，并修正输出文件完整性标签 |
| `test/sample.html`、`test/sample.txt` | 手动测试用的英文/法文/中文样例 |

运行后 exe 同目录会出现 `translator.cache.json`（翻译缓存）和可选的 `translator.log`（仅 `debug` 开启时）。

## 发给其他人使用

**可以发送给其他人直接使用。** 最简分发只需要一个 `dist/SystemTranslator.exe`；`translator.config.json` 不是必需文件，程序首次运行时会自动在 exe 同目录生成默认配置（MyMemory 免费引擎、DeepSeek 关闭、调试日志关闭）。

推荐直接发送 `dist/SystemTranslator-分享包.zip`，里面包含：

- `SystemTranslator.exe`
- `translator.config.json`（干净的默认配置，不含个人密钥）
- `README.md`

给对方的使用说明：

1. 把压缩包**解压到一个普通且可写的文件夹**后再运行 exe（不要在压缩包里直接双击，也不要放到 `Program Files` 等只读目录）。
2. 需要 Windows 10/11 x64，系统自带 .NET Framework 4.8；翻译时需要联网（默认调用 MyMemory 免费接口）。
3. exe 未做代码签名，首次运行可能出现 SmartScreen 或安全软件提示，需要选择“仍要运行/允许”。
4. Windows 11 默认会把新托盘图标放进右下角 `^` 隐藏区域；可在 `^` 中把它拖到任务栏，或在「设置 → 个性化 → 任务栏 → 其他系统托盘图标」中打开“划词翻译”。

关于配置与密钥：

- **只发 exe 就能用**：无需附带配置文件，对方首次运行自动生成默认配置。若想让对方少一步配置，可把干净的 `translator.config.json` 一并发送或使用分享包。
- **不要发送自己的 DeepSeek 配置**：包含 `deepSeekApiKey` 的配置文件等于把 API Key 明文交给别人；如果要让对方用 DeepSeek，让对方在自己的 `translator.config.json` 里填写自己的 Key 并重启。
- 如果对方调整了悬停延迟、MyMemory 邮箱或 DeepSeek 设置，配置会保存在对方 exe 同目录的 `translator.config.json` 中，互不影响。

> 完整性标签提醒：本机 `dist\SystemTranslator.exe` 已标为 High，可在当前管理员高完整性环境正常显示托盘图标。普通用户从压缩包解压后运行于常规 Medium 完整性环境即可。如果接收方也关闭了 UAC / 以高完整性运行资源管理器而托盘图标不出现，可在 PowerShell 中执行 `icacls "exe完整路径" /setintegritylevel High` 后再启动。

## 重新编译

在 Windows 上运行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build.ps1
```

编译器使用 `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`（Windows 自带），不需要安装额外的 SDK。`build.ps1` 会把 `src\app.ico` 通过 `/win32icon` 嵌入 exe，并在编译后修正完整性标签；输出在 `dist\SystemTranslator.exe`。图标如需重新生成，可运行 `python docs\make_icon.py`（需要 Pillow）或直接用现有 `src\app.ico`。

## 实现要点

- **全局输入**：`WH_MOUSE_LL` + `WH_KEYBOARD_LL` 低级钩子；只监听，不拦截系统右键菜单，也不修改你的剪贴板。
- **悬停取词**：UI Automation `TextPattern`。先取光标所在元素并向上找到提供文字模式的元素；Chromium 上 `RangeFromPoint` 可能返回错误位置，所以用「词框是否包住光标」校验，必要时从命中元素用 `RangeFromChild` 逐词比对 `GetBoundingRectangles`。
- **划词取词**：UI Automation 读取当前选区；若目标程序不暴露 UIA 选区，对浏览器/Word/记事本等白名单程序才回退到模拟 `Ctrl+C`，并在读取后恢复原剪贴板。
- **展示**：无边框、置顶、不抢焦点的悬浮按钮与译文卡片；卡片高度随内容自适应，支持复制和范围切换。
- **引擎**：`TranslationService` 统一封装 MyMemory / DeepSeek，带分块、超时、错误提示和本地缓存。
- **系统托盘**：暂停/启用、打开配置、打开程序目录、退出。

## 已知边界与验证情况

**已验证（真实桌面会话 + 真实网络）**
- 悬停非中文文字 → 出现蓝色「译」按钮 → 点击 → 弹窗显示 MyMemory 译文（用 UI Automation 文本控件模拟，系统鼠标事件触发）。
- 拖选文字 → 出现「译」按钮 → 点击 → 弹窗；划词抓取成功且原剪贴板内容保持不变。
- 右键选中文字 → 同时出现「译」按钮（系统右键钩子未拦截）。
- `Alt+T`、`Esc`、点击「复制译文」、范围切换 `单词/句子/段落`、关闭按钮。
- MyMemory 真实联网翻译：英文、法文、中文→英文、长文本分块、缓存命中。
- DeepSeek 路径：用本地模拟的 OpenAI 兼容接口验证了请求、`Authorization` 头、系统提示词、响应解析和缓存（未消耗真实 DeepSeek 额度）。
- 程序图标：重新编译后从 exe 中提取到 32×32 的蓝底白字「译」图标，与托盘图标一致。

**边界**
- 悬停取词依赖目标程序向 UI Automation 暴露文字模式。Edge/Chrome、Word、WinForms 文本框、记事本等通常支持；图片、扫描件、游戏画面、部分聊天软件/自绘界面不暴露文字，悬停不会触发（后续可加 OCR 兜底）。
- 由于本次自动化会话无法把 Edge/Word 切到前台，最终浏览器与 Word 的悬停效果**建议你打开一个英文网页和 Word 文档各确认一次**。如果某个页面/文档悬停不触发，请用拖选「译」按钮或 `Alt+T`；划词路径不依赖悬停取词。
- MyMemory 是第三方免费服务，可能限流或调整规则；额度用完后可填写 `myMemoryEmail`、改用 DeepSeek，或明天再试。
- 悬停按钮只在停顿时出现，不调用翻译接口；普通翻译不会自动调用 DeepSeek。
- 右键菜单由系统/目标程序绘制；在菜单打开状态点击我们独立的「译」按钮可能需要先用 `Esc` 收起系统菜单。
- 未包含：开机自启、OCR 兜底、自定义快捷键、设置图形界面（目前改配置文件后重启即可）。
- 本程序未做代码签名；如果 Windows SmartScreen 或安全软件拦截，请选择“仍要运行/允许”。
- **从 DSH 沙箱工作区直接运行 exe 时托盘图标不出现**：DSH 的 `workspace-write` 沙箱会给工作区文件加上 `Low Mandatory Level` 标签，Explorer 启动的进程也会变成低完整性，Windows UIPI 会拒绝它注册托盘图标（`Shell_NotifyIcon` 返回错误 5）。`build.ps1` 已在编译后自动把 `dist` 与 exe 设为 `High` 完整性标签，本交付中的 `SystemTranslator.exe` 已修正并在 Windows 11 专业版 26H2（10.0.26300.9974）上验证可成功注册托盘图标。如果你把 exe 重新复制到了会被加上 Low 标签的位置，可在普通 PowerShell 中执行：

  ```powershell
  icacls "SystemTranslator.exe 的完整路径" /setintegritylevel High
  ```

  然后重新双击运行。
- **验证环境**：在 Windows 11 专业版 26H2（10.0.26300.9974）上，修复后的正式 exe 启动后已在系统 `NotifyIconSettings` 中注册成功，托盘提示为“划词翻译 · 运行中”。

## 隐私说明

- 默认翻译会把所取的文本发送给 MyMemory；点击「AI 精译」会把当前范围文本发送给 DeepSeek。
- 缓存与配置保存在 exe 同目录；`debug=false` 时不写包含取词内容的日志。
- 程序不收集、不上传任何遥测数据。
