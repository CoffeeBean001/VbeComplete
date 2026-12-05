# VbeComplete

Windows 上给 **VBA 编辑器（VBE）** 用的代码补全与输入辅助工具，常驻托盘。
支持 Microsoft Office（Excel / Word / PowerPoint）与 WPS，靠 COM 读 VBE 里的代码、
靠键盘钩子接管按键，不往 VBE 里注入任何东西。

## 功能

**候选补全**
- 名词 / 过程名 / 变量 / 控件 / 类型名全工程补全，模糊匹配（整块连续优先、词边界加成、大小写加成）
- 当前过程 / 本模块的声明优先，最近用过的名字优先
- `对象.` 之后默认让位给 VBE 自己的成员列表；需要时也可以由本工具出（`MEMBER_POPUP`）
- 名字打全自动收窗；不打断打字、不让候选窗压住 VBE 自己的提示窗

**输入辅助**
- 关键字后补空格、过程名后补 `()`、括号 / 引号自动配对（仅半角；输入法在中文标点档时不干预）
- 回车自动缩进、块收尾自动补 `End Sub` / `Next` / `Loop`
- 退格一次删整行空白 / 删成对的空括号
- `Else` / `Case` 等分支的缩进对齐

**快捷键**

| 按键 | 作用 |
| --- | --- |
| `Ctrl+Space` | 强制弹候选（不受 `MEMBER_POPUP` 影响） |
| `Shift+↑/↓` | 在候选列表里上下移动 |
| `Ctrl+↑/↓` | 跳到本过程最后一个 `Dim` 行 / 收尾行上方最后一条代码 |
| `Ctrl+/` | 批量注释 / 取消注释（有选区 = 选中的几行） |
| `Ctrl+D` | 复制当前行（有选区 = 选中的几行）到下方 |
| `Ctrl+K` | 删除当前行（有选区 = 选中的几行） |
| `Ctrl+Shift+Enter` | 在当前行上方插入新行 |
| `Ctrl+Q` | 代码片段窗 |

以上每一条都能在「设置…」里单独关掉，关掉后按键原样还给 VBE。

## 构建

需要 .NET 10 SDK。

```
build.bat
```

产物是单文件 `dist\VbeComplete.exe`（依赖已装的 .NET 运行时，不打包运行时）。
双击 `run-cs.bat` 启动，`stop-cs.bat` 结束；发布时报 "Access denied" 说明旧进程还占着
`dist\VbeComplete.exe`，先 `stop-cs.bat`。

## 首次使用

1. 启动后托盘出现图标，双击 = 打开设置。
2. 托盘右键 →「允许访问 VBA 工程（WPS / Office）」：WPS 默认关着 VBE 的自动化访问
   （`AccessVBOM=0`），不打开这个开关，工具在 WPS 里看起来"完全没反应"。写的是
   HKCU，不需要管理员。
3. 托盘右键 →「开机自动启动」按需勾选。

## 配置

`settings.example.ini` 是模板（每一项都注释着），程序**不会**自动读它 —— 要改就把
它复制成同目录下的 `settings.ini`，改完重启；或者在「设置…」界面里改，那部分即时生效。
优先级：环境变量（`VBECOMPLETE_` + 键名）> `settings.ini` > 代码默认值。

运行时会用到这几个文件（首次运行自动生成，都在 exe 所在目录或 `settings.ini` 同目录）：

| 文件 | 内容 |
| --- | --- |
| `keywords-cs.db` | 关键字词库，表 `keywords(word, wants_space, enabled)` |
| `functions-cs.db` | 函数 / 类型词库，表 `functions(word, kind, wants_parens, enabled)` |
| `snippets-cs.db` | 代码片段库 |
| `recent.json` | 最近使用过的名字（排序用） |
| `autostart.txt` | 开机自启的用户意图（1/0） |

词库推荐在「设置…→ 词库」里改（支持一行一个批量粘贴，改完立刻生效）；外部用
DB Browser for SQLite 之类的工具改也可以，那种改法要重启程序。

## 结构

```
src/          C# 源码（WinForms + 托盘，单文件发布）
settings.example.ini   配置模板
build.bat / run-cs.bat / stop-cs.bat
性能开销清单.md         CPU / 内存开销的逐项账目
```

关键分层：键盘钩子线程只做纯字符串判断（一次 COM 都不许碰），补全逻辑在 UI 线程上
通过 COM 读 VBE 快照，候选窗是自绘的无焦点窗口（不抢焦点、不打断输入）。

## 注意

- 只在 VBE 代码窗格获得焦点时工作，其他窗口一律不接管按键。
- 补全依赖 COM 读工程，宿主卡死或正在退出时会主动退避，不会把键盘一起拖住。
- 仓库里不含任何运行时数据（见 `.gitignore`）。
