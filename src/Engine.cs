// 候选引擎：攒池子、匹配、排序、决定弹不弹、选完之后补什么。
// ★不引用 WinForms（窗口靠回调接进来），所以"弹不弹 / 排第几 / 补什么"都能离线测。
// ★排序口径对齐现代编辑器，**不按"自定义 / 内建"一刀切分组**：
//   主判据是匹配质量（VSCode fuzzyScore 那套逐字符给分：命中 / 连续 / 词首 / 大小写），
//   次判据是作用域就近与最近使用（IDEA 的 locality / usage），最后才看名字长短与字母序。
//   把内建整组按字母序排，打 `msg` 时 `IsMissing` 会跑到 `MsgBox` 前面 ——
//   字母序不该压过"像不像"。

using System;
using System.Collections.Generic;
using System.Linq;

namespace VbeComplete
{
    internal sealed class Candidate
    {
        public string Name;
        public string Kind;        // func / prop / var / type / kw —— 图标档位
        public int Pos;            // 首个命中下标（越小越好）
        public int Span;           // 命中跨度（越小越好）
        public int[] Hits;         // 逐字符命中的下标（UI 高亮用；空 = 全都算命中）
        public int HitKind;        // 4 完全相等 / 3 前缀 / 2 词首缩略 / 1 连续块 / 0 分散
        public int Run;            // 最长连续命中段长度
        public int WordStarts;     // 命中里落在词边界上的个数（驼峰 / 下划线后）
        public int CaseHits;       // 命中里大小写与输入一致的个数
        public int ScopeKind;      // 4 本过程局部 / 3 本模块 / 2 别的模块 Public
        public int RecentRank;     // 最近使用次数
        public bool IsBuiltin;
        /// <summary>
        /// 匹配质量分（VSCode fuzzyScore 那套），**构造时算一次**。
        /// 不能在 Cmp 里现算 —— 一次排序要比较 n·log n 次，每次都把两边重算一遍，
        ///   纯属白烧 CPU。
        /// </summary>
        public int Score;
        /// <summary>
        /// 属于"你自己这边"的名字（变量 / 常量 / 过程 / 类型 / 窗体控件）。
        /// 不再是排序的**分组开关**，只作为 locality 的一个加成 ——
        ///   同等的匹配质量下，你自己的名字排在内建前；但如果内建匹配得明显更好
        ///   （`msgbox` 之下的 `MsgBox` vs 你的 `msgBoxTitleText`），内建就该在前。
        /// 与 <see cref="IsBuiltin"/> 不是取反关系：`Dim Left As Long` 之后的 `Left`
        /// 既是内建名，也是你的变量，那种要算"你自己的"。
        /// </summary>
        public bool IsOwn;
    }

    internal sealed class Engine
    {
        public IVbeSource Backend;
        public Recent Recent;

        // ★一屏最多几行：默认 15。候选不足时
        //   窗口自己变矮 —— 用户口径是"显示几行就几行高"，不是固定 15 行留白。
        // **现读**而不是启动快照 —— 设置界面改完要立刻生效，否则用户勾掉"打全即收"
        //   还得重启程序，看起来像没保存。
        //   每次弹窗读几次 Settings 是字典查表 + 两个环境变量，代价可以忽略。
        public int ViewRows => Settings.Int("VIEW_ROWS", 15, 3, 30);
        public bool HideOnComplete => Settings.Flag("HIDE_ON_COMPLETE", true);
        public bool MemberPopup = Settings.Flag("MEMBER_POPUP", false);
        public bool DeclPopup => Settings.Flag("DECL_POPUP", false);

        // UI 回调
        public Action<IReadOnlyList<Candidate>, int, int> OnShow;   // items, selected, top
        public Action OnHide;
        public Action OnMove;                                        // 选中项变了，重画
        /// <summary>
        /// "现在该不该让位给 VBE 自己的成员列表"。非 null 且返回 true 时本次
        /// 触发直接收起 —— 两个列表叠在一起，用户分不清在看哪一个。
        /// 抽成回调是为了让引擎本身不依赖 Win32（传 null 即关闭让位）。
        /// </summary>
        public Func<bool> YieldToVbe;

        private List<Candidate> _items = new List<Candidate>();
        private int _sel;
        private int _top;
        public bool Visible { get; private set; }

        // 池：全工程的声明。★按行数缓存在 VbeBackend 那一层（ProjectScopes），
        //   这里只留当前这一轮的解析结果。
        private List<ModuleScope> _scopes = new List<ModuleScope>();
        private List<string> _poolNames = new List<string>();
        // 池里哪些名字【必须】通过作用域判定才能出现（= 声明出来的名字）。
        // 内建 / 组件名 / 词库 / "引用过但没声明"这些是结构性的，不受作用域约束。
        private readonly HashSet<string> _poolScoped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private Dictionary<string, string> _procKinds =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private HashSet<string> _typeNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private string _poolKey;

        // 档位表（名字 → 4/3/2）只取决于"池子是哪一版 + 当前在哪个过程里"。
        //   打字过程中这两样都不变，而每次按键都重建一张全工程字典纯属白费
        //   （7 个模块 43µs / 49KB 垃圾）。键与池子同源，池子一换它自动失效。
        private Dictionary<string, int> _ranks;
        private string _ranksKey;

        // 刚按 Tab 确认过的那个词。同一行、同一个词不再提示自己 ——
        // 口径：按完 Tab 意味着本次录入完成，不要再匹配提示。
        private string _acceptedWord;
        private string _acceptedModule;
        private int _acceptedLine;
        private long _acceptedTicks;
        private const long AcceptQuietMs = 2000;

        // 这一次触发时"光标前的词是不是已经打全了"（空格确认要用）
        private bool _wordComplete;

        // 让位给 VBE 成员列表时的宽限状态（键 = 模块|行|显示列）。
        private string _yieldKey;
        private long _yieldUntil;
        private const int YieldGraceMs = 250;

        // 这一轮候选是"哪个模块、哪一行、从哪个字符列起、什么词"算出来的。
        //   AcceptName 拿它复核：候选算出来之后用户可能按了 Home / End，或者
        //   用鼠标点到了同一行的别处 —— 行列变了但我们手里还是旧候选，
        //   照旧写进去就是"把候选插到行首"或者"把另一个词截成两半"。
        //   为 null 表示"没有上下文"（直接调 AcceptName 时走这条路）。
        private string _ctxModule;
        private int _ctxLine;
        private int _ctxWordStart;
        private string _ctxWord;

        public IReadOnlyList<Candidate> Items => _items;
        public int SelectedIndex => _sel;
        public int TopIndex => _top;

        /// <summary>
        /// 上一次触发里被**截断掉**的命中总数（0 = 没截断）。
        /// 池子可能几百条，列表只留前 240 条（再往后滚也没人看）。
        /// </summary>

        /// <summary>当前裸名池的条目数（诊断用：池子空了会表现为"什么都不弹"）。</summary>
        public int PoolCount => _poolNames.Count;

        /// <summary>
        /// 预热：把全工程作用域先算一遍。冷算一次要 19ms（每个组件一次 COM + 解析），
        /// 落在第一次按键上就是"切到 VBE 后第一次弹特别慢"。空闲时先付掉。
        /// </summary>
        public void WarmScopes()
        {
            try { Backend?.ProjectScopes(out _); } catch { }
        }

        // ------------------------------------------------------------------
        // 池子
        // ------------------------------------------------------------------

        /// <summary>
        /// 重建池子。key 带"全工程签名 + 当前模块挖掉正在输入那个词之后的文本哈希"：
        /// 本模块边打字边重解析（新写的变量立刻能提示），别的模块只在行数变了之后才重解析。
        /// blank*(1-based) 是正在输入的那个词 —— 解析前挖成空格，池子里就不会出现它自己。
        /// <para>key 用**内容哈希（忽略空白与正在输入的那个词）**，而不是文本长度：
        /// 长度每敲一个字母就变 ⇒ 每键都要把整模块重新解析一遍（200 行约 2.3ms，
        /// 上千行的模块更贵）；而打同一个词的过程中（m → ms → msg），挖掉这个词之后的
        /// 代码其实一字未变 —— 池子当然不用重建。</para>
        /// </summary>
        private void EnsurePool(string moduleName, string moduleText,
            int blankLine = 0, int blankStart = 0, string blankToken = null)
        {
            int sig = 0;
            List<ModuleScope> others = null;
            if (Backend != null)
            {
                others = Backend.ProjectScopes(out sig);
            }

            // ★键 = 工程签名 + 当前模块"挖掉正在打的词"之后的内容指纹。打同一个词的
            //   过程中（m → ms → msg）这三样一模一样 ⇒ 池子不重建；一旦词打完/换了位置/
            //   别处改了代码，键就变。行号与词起点也带上：它们只在"换词"时变，
            //   带着不放只会多重算一次，绝不会漏算。
            string key = "h|" + (moduleName ?? "") + "|" + sig + "|" + blankLine + ":" + blankStart +
                         "|" + PoolHash(moduleText, blankLine, blankStart, blankToken);
            if (_poolNames.Count > 0 && _poolKey == key) return;
            BuildPool(key, moduleName ?? "", moduleText, blankLine, blankStart, blankToken, others);
        }

        /// <summary>
        /// 触发路径用的重载：**先算键，键没变就一个字节都不读**。
        /// <para>键来自后端维护的"逐行指纹异或"（换掉正在输入那一行即可算出），
        /// 于是每敲一个键既不拼整模块全文（3000 行 = 64µs + 150KB 垃圾），
        /// 也不用再扫一遍全文算哈希（52µs）。真要重建时才去取全文。</para>
        /// </summary>
        private void EnsurePool(string moduleName, Snapshot snap, int wordStart, string word)
        {
            int sig = 0;
            List<ModuleScope> others = null;
            if (Backend != null) others = Backend.ProjectScopes(out sig);

            string key = StampKey(moduleName, snap, sig, wordStart, word);
            if (key != null && _poolNames.Count > 0 && _poolKey == key) return;

            // 走到这里才真的要文本。★取完再算一次指纹：换行 / 粘贴会顺手把全文重读一遍，
            //   指纹已经跟着换了；还拿取文本之前那个键去建池，下一个键又会"键变了"
            //   再重建一次（白解析一遍）。
            string text = Backend?.ModuleText();
            string key2 = StampKey(moduleName, snap, sig, wordStart, word);
            if (key2 != null) key = key2;
            else if (key == null)
                key = "h|" + (moduleName ?? "") + "|" + sig + "|" + snap.Line + ":" + wordStart +
                      "|" + PoolHash(text, snap.Line, wordStart, word);
            BuildPool(key, moduleName ?? "", text, snap.Line, wordStart, word, others);
        }

        /// <summary>
        /// 内容指纹版的池子键；后端给不出指纹（没有逐行缓存 / 模块对不上）时返回 null，
        /// 调用方退回"扫全文算哈希"。
        /// </summary>
        private string StampKey(string moduleName, Snapshot snap, int sig, int wordStart, string word)
        {
            if (Backend == null) return null;
            if (!Backend.TryContentStamp(snap, wordStart, word, out ulong stamp, out int count)) return null;
            return "s|" + (moduleName ?? "") + "|" + sig + "|" + snap.Line + ":" + wordStart +
                   "|" + count + ":" + stamp.ToString("X");
        }

        private void BuildPool(string key, string moduleName, string moduleText,
            int blankLine, int blankStart, string blankToken, List<ModuleScope> others)
        {
            var scopes = new List<ModuleScope>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            _procKinds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            _typeNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1) 当前模块：用传进来的文本（最新鲜），不吃缓存；解析时顺手把半截词挖掉
            ModuleScope cur = null;
            if (moduleText != null)
            {
                cur = Scope.Analyze(moduleName ?? "", moduleText, blankLine, blankStart, blankToken);
                // Analyze 出来的新对象没有组件类型（默认 0 = 未知），而"这个模块是
                //   标准模块还是类模块"决定了 Property / Me 该不该提示。缓存里同名的那个
                //   是 ProjectScopes 给的，类型已经填好 —— 抄过来。抄不到就保持未知（不过滤）。
                if (others != null)
                    foreach (var ms in others)
                        if (string.Equals(ms.Module, moduleName ?? "",
                                          StringComparison.OrdinalIgnoreCase))
                        {
                            cur.ComponentType = ms.ComponentType;
                            // 窗体控件名也不在文本里（见 Scope.ModuleScope.Controls），
                            //   同样只能从缓存里那份抄过来 —— 不抄的话池子里只有一个"空窗体"。
                            if (ms.Controls != null && ms.Controls.Count > 0)
                                cur.Controls = ms.Controls;
                            break;
                        }
                scopes.Add(cur);
                seen.Add(moduleName ?? "");
            }

            // 2) 其他模块
            if (others != null)
                foreach (var ms in others)
                {
                    if (!seen.Add(ms.Module)) continue;
                    scopes.Add(ms);
                }
            _scopes = scopes;

            // 3) 合并名字
            var names = new List<string>();
            var nameSeen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            _poolScoped.Clear();
            foreach (var ms in scopes)
            {
                // ★对象模块（类模块 2 / 窗体 3 / 文档模块 100）的声明是**成员**，只能
                //   `c.s1` 这样访问，绝不能当裸名提示（"变量泄露"）。正在编辑的
                //   那个模块例外；类型未知（0）按标准模块处理，宁可多提示。
                bool isCur = ReferenceEquals(ms, cur) ||
                             string.Equals(ms.Module, moduleName ?? "",
                                           StringComparison.OrdinalIgnoreCase);
                if (!isCur && ms.ComponentType != 0 && ms.ComponentType != 1) continue;

                // 窗体控件名。控件是**本窗体的模块级名字** —— 在窗体自己的代码里
                //   裸名直接可用（`TextBox1.Text = "x"`），在别的模块里必须写
                //   `UserForm1.TextBox1`。所以只收当前模块的：收别的窗体的控件名，它永远
                //   不会在这个模块里可见，只是白占池子、把用户的候选挤下去。
                //   放在 Decls 之前：控件是用户最想补全的那一类，同分时靠前更顺手。
                if (isCur && ms.Controls != null)
                    foreach (var n in ms.Controls)
                    {
                        if (nameSeen.Add(n)) names.Add(n);
                        _poolScoped.Add(n);
                    }

                foreach (var d in ms.Decls)
                {
                    if (nameSeen.Add(d.Name)) names.Add(d.Name);
                    // ★声明出来的名字一律要过作用域判定：查不到档位 = 当前位置
                    //   看不见它（别的过程的局部 / 别的模块的 Private），必须剔除。
                    _poolScoped.Add(d.Name);
                    if (d.Proc == null && d.KindHint != null && d.KindHint != "type" && d.KindHint != "enum")
                        _procKinds[d.Name] = d.KindHint;
                    if (d.KindHint == "type" || d.KindHint == "enum") _typeNames.Add(d.Name);
                }
                foreach (var t in ms.TypeNames) if (nameSeen.Add(t)) names.Add(t);
                foreach (var f in ms.FreeIdents)
                {
                    if (nameSeen.Add(f)) names.Add(f);
                    // 无 Option Explicit 时"用过但没声明"的名字在 VBA 里是模块私有。
                    //   不进 _poolScoped 的话，A 模块的 `foo = 1` 会让 B 模块打 `fo` 也冒出它。
                    _poolScoped.Add(f);
                }
                foreach (var p in ms.Procs)
                {
                    if (nameSeen.Add(p.Name)) names.Add(p.Name);
                    _poolScoped.Add(p.Name);
                    _procKinds[p.Name] = p.Kind;
                }
            }

            // 4) 组件名（模块 / 类模块 / 窗体）
            if (Backend != null)
                foreach (var n in Backend.ComponentNames())
                    if (nameSeen.Add(n)) names.Add(n);

            // 5) 词库：keywords-cs.db + functions-cs.db 里的全部词条（受 VBA_BUILTINS /
            //   VBA_KEYWORDS 两个开关控制）。两个库在启动时已全量读进内存，这里直接并进池子。
            //   它们不受作用域约束（不进 _poolScoped），排序时靠 IsBuiltin 往后排。
            foreach (var n in VbaBuiltins.Pool())
                if (nameSeen.Add(n)) names.Add(n);

            _poolNames = names;
            _poolKey = key;
        }

        /// <summary>
        /// 池子键用的哈希：这段文本"除空白、除正在输入的那个词"之外的内容指纹。
        /// <para>为什么要忽略空白：VBE 保存时会把一行重排空白（`n=n+1` → `    n = n + 1`），
        /// 让键跟着变就等于白重建一次；而解析（Scope.Analyze）本来就对缩进不敏感。</para>
        /// <para>为什么要忽略正在输入的词：那个词在解析前被挖成空格，池子里本来就不该有它；
        /// 忽略之后 m → ms → msg 三步的键完全一样 ⇒ 只解析一次。</para>
        /// <para>措词上"要挖的位置"先按 (行, 列) 定位，再核对那一段确实就是这个词
        /// （与 <see cref="Rules.BlankTokenInLine"/> 同一条判据）—— 对不上就不挖，宁可多重算一次，
        /// 也不能让键漏掉真实代码。</para>
        /// </summary>
        private static ulong PoolHash(string text, int blankLine, int blankStart, string blankToken)
        {
            const ulong FnvOffset = 14695981039346656037UL;
            const ulong FnvPrime = 1099511628211UL;
            ulong h = FnvOffset;
            if (string.IsNullOrEmpty(text)) return h;

            // 定位"正在输入的那个词"与算哈希**合成一遍**：先单独扫全文找 (行, 列)、
            //   再扫第二遍算哈希，80KB 的模块每键就白扫一次（约 0.06~0.1ms）。
            //   现在遇到该位置就当场核对、核对通过就整段跳过，行/列只在还没定位到之前维护。
            bool locating = blankLine >= 1 && blankStart >= 1 && !string.IsNullOrEmpty(blankToken);
            int line = 1, col = 1;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];

                if (locating)
                {
                    if (ch == '\r') continue;
                    if (ch == '\n') { line++; col = 1; continue; }
                    if (line == blankLine && col == blankStart)
                    {
                        // 位置对上了，还要核对这一段**确实就是**那个词 —— 对不上就不挖，
                        // 宁可多重算一次，也不能让键漏掉真实代码。
                        locating = false;
                        int len = blankToken.Length;
                        if (i + len <= text.Length)
                        {
                            bool same = true;
                            for (int k = 0; k < len; k++)
                                if (char.ToLowerInvariant(text[i + k]) !=
                                    char.ToLowerInvariant(blankToken[k])) { same = false; break; }
                            if (same)
                            {
                                i += len - 1;      // 整段跳过（哈希时不参与）
                                continue;
                            }
                        }
                    }
                    else
                    {
                        col++;
                        if (line > blankLine) locating = false;
                    }
                }

                if (char.IsWhiteSpace(ch)) continue;
                h = (h ^ ch) * FnvPrime;
            }
            return h;
        }


        /// <summary>把每个名字折算成"作用域档位"，key 为小写名。</summary>
        private Dictionary<string, int> Ranks(string curModule, string curProc)
        {
            string key = (_poolKey ?? "") + "|" + (curProc ?? "");
            if (_ranks != null && string.Equals(_ranksKey, key, StringComparison.Ordinal)) return _ranks;
            _ranks = BuildRankMap(curModule, curProc);
            _ranksKey = key;
            return _ranks;
        }

        private Dictionary<string, int> BuildRankMap(string curModule, string curProc)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var ms in _scopes)
            {
                bool isCur = string.Equals(ms.Module, curModule, StringComparison.OrdinalIgnoreCase);
                // 对象模块的成员也不能进 rank 表。否则同名的名字从别的路（比如别的
                //   模块的隐式变量 s1）进池后，会在这里被"认领"成 rank 2 并通过作用域判定
                //   —— 就是"模块1 打 s 冒出 cls1 的 s1"那个问题。
                if (!isCur && ms.ComponentType != 0 && ms.ComponentType != 1) continue;
                var src = isCur ? ms.Visible(curProc) : ms.Exported();
                foreach (var kv in src)
                {
                    int r = kv.Value.Value;
                    int old;
                    if (map.TryGetValue(kv.Key, out old) && old >= r) continue;
                    map[kv.Key] = r;
                }
            }
            return map;
        }

        /// <summary>把池子按给定源码算出来（运行期由 Trigger 调）。</summary>
        public void PrimePool(string moduleText, string moduleName)
        {
            EnsurePool(moduleName ?? "", moduleText);
        }

        public void InvalidatePool()
        {
            _poolKey = null;
            _poolNames.Clear();
            _ranks = null;
            _ranksKey = null;
        }

        // ------------------------------------------------------------------
        // 触发
        // ------------------------------------------------------------------

        /// <summary>
        /// 判断现在该不该弹。manual=true 是 Ctrl+Space（豁免"打全即收"等收束规则）。
        /// 返回 true 表示窗口已显示。
        /// </summary>
        public bool Trigger(bool manual, Snapshot snap = null)
        {
            snap = snap ?? Backend?.Snapshot();
            if (snap == null) { Hide(); return false; }

            // VBE 自己的成员列表正画着 —— 一律让位：它的列表有真类型信息，比我们准，
            // 等它关掉之后下一次触发我们再补位。
            // 让位带 250ms 宽限期（它的列表要等 WM_TIMER 才 Show，我们往往先跑完，
            //   只判"此刻可见"会闪一下）。同一位置让过一次后 250ms 内继续让，之后照常弹。
            if (!manual)
            {
                string ykey = (snap.Module ?? "") + "|" + snap.Line + "|" + snap.CaretCol;
                if (YieldToVbe != null && YieldToVbe())
                {
                    _yieldKey = ykey;
                    _yieldUntil = Environment.TickCount64 + YieldGraceMs;
                    Hide();
                    return false;
                }
                if (string.Equals(_yieldKey, ykey, StringComparison.Ordinal) &&
                    Environment.TickCount64 < _yieldUntil)
                {
                    Hide();
                    return false;
                }
            }

            string line = snap.Text ?? "";
            // ★GetSelection 给的是**显示列**，后面所有取词/判据都按字符列算
            //   —— 含中文/全角的行不换算就会取到空词，连弹窗都不出现。
            int caret = CaretMapper.For(line).CharColFromDisp(snap.CaretCol);

            // 注释（`'` 或 `Rem`）里 / 字符串里一律不弹 —— 判据见 Rules.InDeadZone。
            // （对标 IDEA）：手动 Ctrl+Space 也拦。IDEA 在注释/字符串里同样不给
            //   代码补全 —— 那里弹出的候选按 Tab 只会把注释或字符串内容改写掉，
            //   没有任何语义价值。
            if (Rules.InDeadZone(line, caret)) { Hide(); return false; }
            // ★声明位置一律不弹（含 `As` 之后、裸声明 `Public x` 之后）。
            //   见 Rules.InDeclarationPosition 的说明。
            if (!manual && !DeclPopup && Rules.InDeclarationPosition(line, caret)) { Hide(); return false; }

            // 先取词：池子要拿"这个词被挖掉之后"的文本去解析。
            int wordStart;
            string word = Rules.WordBefore(line, caret, out wordStart);

            // ★`As` / `New` 之后一律不弹（用户口径）。
            //   与上面的 InDeclarationPosition 互补：那条管 `Dim x As |` 这种
            //   声明开头的整行，这条管 `Set c = New |` / `dic.Add 1, New |` /
            //   `For i As |` / 过程参数 `a As |` —— 行首都不是声明关键字，
            //   旧实现里它们会照常弹出全工程候选（用户报的第 2 条）。
            if (!manual && !DeclPopup && Rules.AfterTypeKeyword(line, wordStart))
            {
                Hide();
                return false;
            }

            // 点号之后**一个候选都不出**，整个让给 VBE（用户原话：
            //   "输入 student.，点号后面就不要出提示框"）。池子是裸名池，出在点号后面就是噪音。
            //   位置判据只有一份：Rules.MemberDotCol。
            //   ⚠️ 放在 EnsurePool 之前：点号是高频键，这一步不需要池子也不需要 COM。
            //   ⚠️ MEMBER_POPUP=1 恢复旧行为；Ctrl+Space（manual）两种情形照弹。
            if (!manual && !MemberPopup && Rules.MemberDotCol(line, caret) >= 0)
            {
                Hide();
                return false;
            }

            EnsurePool(snap.Module, snap, wordStart, word);

            // `Type` / `Enum` 块里的**成员名**也是造新名字（`Name As Long` / `clRed = 1`）——
            //   把 `student2` 补成 `student2 = 1` 就是一条同名声明。块的行范围由解析器给，
            //   这里只判"是不是落在块体内 + 这一段还没有等号"（等号右边是常量表达式，
            //   `clRed = vbRed` 那种位置名字照留）。
            if (!manual && !DeclPopup && InMemberNameSlot(snap, line, caret))
            {
                Hide();
                return false;
            }

            // ---- `对象.` 位置（只剩 MEMBER_POPUP=1 和 Ctrl+Space 走得到）----
            // 能定出 `root` 的声明类型就按类型收窄到真成员；定不出来就照旧出
            // 全工程候选（同一口径：宁可给宽的，也不给"查到了类型但
            // 一个成员都没收进来"的空窗）。
            List<string> memberPool = null;
            bool atMemberPos = false;
            if (Rules.MemberRoot(line, caret, out string root, out int dotCol))
            {
                atMemberPos = true;
                memberPool = MemberPool(root, snap);
            }

            if (word.Length == 0)
            {
                if (memberPool != null || ((manual || MemberPopup) && atMemberPos))
                {
                    // 刚打点号 / 手动唤出：列出全部（0 个字符的 query 匹配一切）
                }
                else if (!manual) { Hide(); return false; }
                else wordStart = caret;      // Ctrl+Space 在空位置：列出全部
            }

            // 刚确认过的词不再提示自己（按 Tab 之后光标处那个词）
            if (!manual && QuietFromAccepted(word, snap)) { Hide(); return false; }

            // ★声明关键字后面（`Private Fu|` / `Preserve re|`）只留该位置合法的东西：
            //   关键字位置只出关键字（不然 `Private P|` 会把 Public / Print 一起塞进来），
            //   纯语法位置（End / Exit / GoTo …）连名字也不合法，`Implements` 后面只有
            //   模块名。四态见 Rules.DeclSlotOf。
            string[] declFollow = null;
            bool declNamesBlocked = false;
            bool declComponentsOnly = false;
            if (word.Length > 0)
            {
                // 形参表里"一个新参数的开头"是独立的一格 —— 那里要的是
                //   ByVal / ByRef / Optional / ParamArray（参数名照留）。只看形参本身
                //   "声明位置不弹"整条封死（用户报：形参列表里这两条一条都不提示）。
                declFollow = Rules.ParamStartFollow(line, wordStart);
                if (declFollow == null)
                {
                    var slot = Rules.DeclSlotOf(line, wordStart, out declFollow);
                    if (slot == Rules.DeclSlot.None) declFollow = null;
                    declNamesBlocked = slot == Rules.DeclSlot.KeywordsOnly;
                    declComponentsOnly = slot == Rules.DeclSlot.ComponentNamesOnly;
                }
            }

            // 关键字的"使用场合"限制（用户报：标准模块里冒出 Property、
            //   函数体里冒出 Private）。两个事实就够：这个模块是什么种类、
            //   光标在不在某个过程体内。拿不准时（类型未知 / 解析不到过程）一律放行。
            string curProc = ProcOf(snap);
            var ranks = Ranks(snap.Module, curProc);
            var modKind = Rules.KindOfComponent(ComponentTypeOf(snap.Module));
            // 过程声明头那一行是**模块级**位置 —— ProcOfLine 把 StartLine 也算进
            //   过程体（形参 / 局部变量作用域要用），直接拿它当 inProc 会把 Private /
            //   Public / Static / Declare 全剔掉。用户"在写好的函数前插入 private 关键字，
            //   打 pri / pub 都不提示"就是这条。两道闸一起过才算：
            //     ① 这一行文本长得像过程头（允许半截修饰符 Rules.IsProcHeaderLine）；
            //     ② 解析确实把它当成某条过程的 StartLine（ProcStartsAtLine）。
            //   只放宽关键字的场合判定，curProc 本身不变（变量可见性照旧）。
            bool inProc = curProc != null &&
                          !(Rules.IsProcHeaderLine(line) && ProcStartsAtLine(snap));

            var hits = new List<Candidate>(64);
            foreach (var name in memberPool ?? _poolNames)
            {
                if (string.IsNullOrEmpty(name)) continue;
                FuzzyHit fh;
                if (!Fuzzy.Match(name, word, out fh)) continue;

                // 单字母只认前缀/精确 —— 否则打一个 `e` 会命中几百个
                if (word.Length == 1 && fh.Kind < 3) continue;

                bool isBuiltin = VbaBuiltins.IsBuiltin(name);

                // 关键字只在它合法的场合出现。`Property` 进不了标准模块，
                //   `Private` / `Public` 进不了过程体，`ReDim` 出不了过程体 —— 这些位置
                //   按 Tab 补进去就是一行红的代码，不如一条都不给。手动 Ctrl+Space 同样拦
                //   （位置根本不合法，多给一条只是多一次踩坑机会）。
                if (isBuiltin && !Rules.KeywordAllowed(name, modKind, inProc)) continue;

                // 声明关键字后面的位置：把"这个位置根本不可能出现的东西"剔掉。
                // 判据从 IsKeyword 放宽到 IsBuiltin —— `Reset` / `Unload` / `Round`
                //   这类词不在关键字库里（在语句/函数表里），打 `ReDim Preserve res|`
                //   会把 `Reset` 塞进来，正是用户说的"这里不该出东西"。
                // 纯语法位置连**名字**一起剔（`Preserve re|` 只该有 ReDim）。
                if (declFollow != null && !manual)
                {
                    if (isBuiltin && !Rules.InList(declFollow, name)) continue;
                    if (!isBuiltin && declNamesBlocked) continue;
                }

                // `Implements IFoo`：只有模块名合法。本模块声明过的名字（变量 / 过程 /
                //   类型 / 枚举）补进去就是一行红的代码 —— 它们都在 _poolScoped 里，
                //   模块名不在（组件名是最后一步单独并进池子的）。
                if (declComponentsOnly && _poolScoped.Contains(name)) continue;

                // 2~3 个字符的短输入，内建词汇只接受"首字母相同"的跳步命中：
                //   ve -> VarType 可以；xl -> Explicit 不行（纯噪音）
                if (isBuiltin && fh.Kind == 0 && word.Length >= 2 && word.Length <= 3 &&
                    !string.Equals(name.Substring(0, 1), word.Substring(0, 1),
                        StringComparison.OrdinalIgnoreCase))
                    continue;

                int rank;
                if (memberPool != null)
                {
                    rank = 3;                     // 成员：天然属于当前对象
                }
                else if (!ranks.TryGetValue(name, out rank))
                {
                    // 声明出来的名字查不到档位 = 当前位置看不见它（别的过程的局部 / 别的
                    // 模块的 Private），直接剔除。
                    // 内建是全局可见的 —— 用户在某过程里 `Dim Left As Long`，别的过程
                    //   里内建的 Left 就会被这条一票否决（词库那份已因同名去重没进池）。
                    if (!isBuiltin && _poolScoped.Contains(name)) continue;
                    rank = 2;
                }

                var c = new Candidate
                {
                    Name = name,
                    Pos = fh.First,
                    Span = fh.Span,
                    Hits = fh.Positions,
                    HitKind = fh.Kind,
                    Run = fh.Run,
                    WordStarts = fh.WordStarts,
                    CaseHits = fh.CaseHits,
                    ScopeKind = rank,
                    IsBuiltin = isBuiltin,
                    // 内建名一旦是你自己声明的（`Dim Left As Long` 之后的
                    //   `Left`、某个窗体控件叫 `Date`），它就是"你的名字"，不该跟着词库
                    //   去后面按字母序排。memberPool 是 `xx.` 之后的成员名单，全算自己的。
                    IsOwn = memberPool != null ||
                            !isBuiltin ||
                            _poolScoped.Contains(name) ||
                            _typeNames.Contains(name),
                    RecentRank = Recent != null ? Recent.Rank(name) : 0,
                };
                c.Kind = Classify(c.Name);
                c.Score = FuzzyScore(c);      // ★只算一次：Cmp 里比较的是这个字段
                hits.Add(c);
            }

            if (hits.Count == 0) { Hide(); return false; }

            hits.Sort(Cmp);

            // （对标 IDEA）：命中太多就截断。池子里光词库就 261 条，打一两个
            //   字母很容易命中几百个 —— 滚动条长得没有意义，每次重画也白费。
            //   排序已经保证"最像的"在前 240 条里，继续输入一个字母就能收窄。
            //   截断只发生在给 UI 的列表上，匹配与排序本身是全量的。
            const int MaxCandidates = 240;
            if (hits.Count > MaxCandidates)
                hits.RemoveRange(MaxCandidates, hits.Count - MaxCandidates);
            // 完全相同的名字只留一条（工程名与内建表可能重名），保留排在前面的那条
            var dedup = new List<Candidate>(hits.Count);
            var seenName = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var h in hits) if (seenName.Add(h.Name)) dedup.Add(h);
            hits = dedup;

            // ★单字符输入**永远不算打全**：`For` 后面的位置把内建全剔了，候选只剩 `i` 一条
            //   ⇒ PrefixIsResolved 认为"打全了" ⇒ 窗口刚算出来就被 HideOnComplete 收掉，
            //   用户看到的是"没提示"。打一个字母还没到"确认完毕"的阶段。
            _wordComplete = word.Length > 1 &&
                            Rules.PrefixIsResolved(word, hits, static (Candidate c) => c.Name);

            if (!manual && HideOnComplete && _wordComplete)
            {
                // 打全了：候选一并不留 —— 否则按 Tab 会把已经打完的名字再补一遍
                Hide();
                return false;
            }

            _items = hits;
            _sel = 0;
            _top = 0;
            // 记下"这批候选属于哪个位置"，Accept 时复核（见 AcceptName）。
            _ctxModule = snap.Module ?? "";
            _ctxLine = snap.Line;
            _ctxWordStart = wordStart;
            _ctxWord = word;
            Visible = true;
            OnShow?.Invoke(_items, _sel, _top);
            return true;
        }

        /// <summary>
        /// 光标这一行是不是**某条过程的声明头行**（解析出来的 StartLine 正好是它）。
        /// 光看文本不够 —— 过程体里写 `    Declare Ptr` 也长得像过程头，
        ///   但那条过程体的外层过程 StartLine 更早，这里必须返回 false，
        ///   否则"过程体里不给 Declare / PtrSafe"会被一起放宽成假绿。
        /// </summary>
        private bool ProcStartsAtLine(Snapshot snap)
        {
            if (snap == null) return false;
            foreach (var ms in _scopes)
            {
                if (!string.Equals(ms.Module, snap.Module, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (var p in ms.Procs)
                    if (p.StartLine == snap.Line) return true;
            }
            return false;
        }

        /// <summary>光标所在的过程名（ScopeKey）；不在任何过程里返回 null。</summary>
        private string ProcOf(Snapshot snap)
        {
            if (snap == null) return null;
            foreach (var ms in _scopes)
            {
                if (!string.Equals(ms.Module, snap.Module, StringComparison.OrdinalIgnoreCase)) continue;
                var p = Parser.ProcOfLine(ms.Procs, snap.Line);
                return p == null ? null : p.ScopeKey;
            }
            return null;
        }

        /// <summary>这个模块的 VBE 组件类型（0 = 不知道）。见 Rules.KindOfComponent。</summary>
        private int ComponentTypeOf(string module)
        {
            foreach (var ms in _scopes)
                if (string.Equals(ms.Module, module ?? "", StringComparison.OrdinalIgnoreCase))
                    return ms.ComponentType;
            return 0;
        }

        /// <summary>
        /// 光标是不是停在 `Type` / `Enum` 块的**成员名**那一格。块体内的成员名是造新名字，
        /// 但 `clRed = v|` 的等号右边是常量表达式（可以引用别的常量），不是同一格。
        /// </summary>
        private bool InMemberNameSlot(Snapshot snap, string line, int caret)
        {
            if (snap == null) return false;
            foreach (var ms in _scopes)
            {
                if (!string.Equals(ms.Module, snap.Module ?? "", StringComparison.OrdinalIgnoreCase)) continue;
                if (ms.MemberBlocks.Count == 0) return false;
                return ms.InMemberBlock(snap.Line) && !Rules.HasTopLevelEquals(line, caret);
            }
            return false;
        }

        /// <summary>
        /// `root.` 的成员名单；**类型不确定时返回 null**（调用方据此整个让给 VBE）。
        /// 类型来源只有 `Dim c As Cls` / `Set c = New Cls` 两条，刻意不做推断 ——
        /// 猜错就会弹出"这个对象根本没有的成员"，比不弹更糟。
        /// </summary>
        private List<string> MemberPool(string root, Snapshot snap)
        {
            if (string.IsNullOrEmpty(root) || snap == null) return null;
            string curModule = snap.Module ?? "";
            string typeName;
            // `Me.` / `this.` 是"本模块自己"，成员含 Private；
            //   别的 root 是"别人的类型"，只能看 Public。
            bool self = string.Equals(root, "Me", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(root, "this", StringComparison.OrdinalIgnoreCase);

            if (self)
            {
                typeName = curModule;
            }
            else
            {
                string proc = ProcOf(snap);
                typeName = null;
                foreach (var ms in _scopes)
                {
                    if (!string.Equals(ms.Module, curModule, StringComparison.OrdinalIgnoreCase)) continue;
                    typeName = ms.TypeOf(root, proc);
                    break;
                }
            }
            if (string.IsNullOrEmpty(typeName)) return null;

            var outp = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1) 同名模块（类模块 / 窗体 / 标准模块）的成员：
            //    Me -> 含 Private；别的模块 -> 只取 Public。
            foreach (var ms in _scopes)
            {
                if (!string.Equals(ms.Module, typeName, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (var kv in (self ? ms.Members() : ms.Exported()))
                    if (seen.Add(kv.Key)) outp.Add(kv.Key);
                return outp.Count > 0 ? outp : null;
            }

            // 2) `Type Point2` 里的成员（挂的是 "type:Point2" 伪过程键）
            foreach (var ms in _scopes)
                foreach (var d in ms.Decls)
                {
                    if (d.Proc == null || !d.Proc.StartsWith("type:", StringComparison.Ordinal)) continue;
                    if (!string.Equals(d.Proc.Substring(5), typeName, StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (seen.Add(d.Name)) outp.Add(d.Name);
                }

            return outp.Count > 0 ? outp : null;
        }

        /// <summary>"这个词是不是我们刚按 Tab 写进去的"。对不上就当场作废。</summary>
        private bool QuietFromAccepted(string word, Snapshot snap)
        {
            if (_acceptedWord == null) return false;
            if (Environment.TickCount64 - _acceptedTicks > AcceptQuietMs)
            {
                _acceptedWord = null;
                return false;
            }
            bool same = string.Equals(word, _acceptedWord, StringComparison.OrdinalIgnoreCase)
                        && snap.Line == _acceptedLine
                        && string.Equals(snap.Module ?? "", _acceptedModule ?? "",
                                         StringComparison.OrdinalIgnoreCase);
            if (same) return true;
            // 用户动过手（换行 / 换模块 / 改词）=> 记忆作废，下次照常提示
            _acceptedWord = null;
            return false;
        }

        // ---- 权重照抄 VSCode fuzzyScore 的原值（src/vs/base/common/filters.ts）----
        private const int SC_MATCH = 16;         // 每个命中字符
        private const int SC_CONSECUTIVE = 29;   // 每多一个连续命中
        private const int SC_WORD_START = 23;    // 命中落在词首（驼峰 / 下划线后 / 首字母）
        private const int SC_CASE = 23;          // 命中大小写与输入完全一致
        private const int SC_GAP_LEADING = 5;    // 首字符之前的空位，每个字符
        private const int SC_GAP_INNER = 1;      // 命中之间的空位，每个字符

        /// <summary>
        /// 匹配质量分（越大越好），对应 VSCode 的 fuzzyScore —— **只看"打得像不像"**，
        /// 完全不含作用域 / 最近使用 / 名字长度。各项含义与 VSCode 一致：
        ///   命中 +16、连续 +29、落词首 +23、大小写一致 +23，扣前置空位(-5/字)与中间空隙(-1/字)。
        /// ★例：打 `msg` → `MsgBox` 得 175，`IsMissing`（松散子序列）只有 101。
        /// </summary>
        public static int FuzzyScore(Candidate c)
        {
            if (c == null) return 0;
            int q = c.Hits != null ? c.Hits.Length : 0;
            if (q == 0) return 0;   // 空输入（Ctrl+Space 全列）：不比匹配质量
            return q * SC_MATCH
                 + Math.Max(0, c.Run - 1) * SC_CONSECUTIVE
                 + c.WordStarts * SC_WORD_START
                 + c.CaseHits * SC_CASE
                 - c.Pos * SC_GAP_LEADING
                 - Math.Max(0, c.Span - q) * SC_GAP_INNER;
        }

        /// <summary>
        /// IDEA 的 locality：离光标越近的名字越该冒头（本过程局部 4 > 本模块 3 >
        /// 别的模块 Public 2 > 词库内建 0）。
        /// ★内建词不属于任何作用域，恒为 0 —— 但 `Dim Left As Long` 之后的 `Left`
        ///   虽然同名于内建，却是你自己的变量（IsOwn），要按它所在的档位算。
        /// </summary>
        private static int Locality(Candidate c)
        {
            if (c.IsBuiltin && !c.IsOwn) return 0;
            return c.ScopeKind <= 0 ? 2 : Math.Min(c.ScopeKind, 4);
        }

        /// <summary>
        /// 排序：照 IntelliJ 的 CompletionSorterImpl（relevance → prefix degree →
        /// locality → name）分级比较，**不是加权求和** —— 求和会把"匹配质量"的差距
        /// 抹成小数，让作用域偷偷顶掉更像的候选。分级比较的意思很直白：
        ///   ① 命中档次（完全相等 > 前缀 > 词首缩略 > 连续块 > 松散子序列）
        ///   ② 同档次内看 VSCode 的逐字符分（连续 / 词首 / 大小写 / 位置 / 空隙）
        ///   ③ 还平手才看作用域就近（IDEA locality）—— "你自己的名字优先"落在这一层
        ///   ④ 最近使用
        ///   ⑤ 名字短的在前
        ///   ⑥ 字母序（保证结果稳定、可复现）
        /// ★打 `msg` 时 `MsgBox` 是前缀
        ///   命中，`IsMissing` 只是松散命中，档次一档就把它压下去了。
        /// </summary>
        public static int Cmp(Candidate a, Candidate b)
        {
            int c = b.HitKind.CompareTo(a.HitKind); if (c != 0) return c;
            c = b.Score.CompareTo(a.Score); if (c != 0) return c;
            c = Locality(b).CompareTo(Locality(a)); if (c != 0) return c;
            c = b.RecentRank.CompareTo(a.RecentRank); if (c != 0) return c;
            c = a.Name.Length.CompareTo(b.Name.Length); if (c != 0) return c;
            c = string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            if (c != 0) return c;
            // ★最后一级必须能区分 `Left` 与 `left`：IgnoreCase 比较返回 0，
            //   `List.Sort` 又**不是稳定排序** ⇒ 同分候选的先后每次都可能不同
            //   （用户看到列表顺序莫名其妙地跳）。Ordinal 兜底
            //   让比较器成为全序，输出可复现。
            return string.CompareOrdinal(a.Name, b.Name);
        }

        /// <summary>
        /// 图标档位。判据只有这一处：工程过程 > 工程类型 > 词库函数 > 词库类型 >
        /// 词库关键字 > 其余。拿不到档位就返回 null（不画图标），绝不默认画成"变量"。
        /// </summary>
        public string Classify(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            string kind;
            if (_procKinds.TryGetValue(name, out kind))
                return kind == "sub" ? "func" : (kind == "property" ? "prop" : "func");
            if (_typeNames.Contains(name)) return "type";

            string bk = VbaBuiltins.KindOf(name);
            if (bk != null) return bk;

            return "var";
        }

        /// <summary>
        /// 按 Tab 确认之后，后面该跟什么：(补括号, 补空格)。
        /// 用户口径：Sub 补空格 / Function 补括号 / Property 都不补；
        /// 例外：在 Function 体内给自己赋值返回值时不补括号。
        /// </summary>
        public void Followup(string name, string enclosingProc, out bool wantParens, out bool wantSpace)
        {
            wantParens = false;
            wantSpace = false;
            if (string.IsNullOrEmpty(name)) return;
            string low = name.ToLowerInvariant();

            string kind;
            if (_procKinds.TryGetValue(name, out kind))
            {
                if (kind == "sub") { wantSpace = true; return; }
                if (kind == "function")
                {
                    if (IsOwnProcName(low, enclosingProc)) return;   // 给返回值赋值，不补
                    wantParens = true;
                    return;
                }
                return;                                              // property：都不补
            }

            if (VbaBuiltins.IsCallableBuiltin(name)) { wantParens = true; return; }

            // 关键字要不要空格、以及用户自己在词库里标了 wants_space 的那些
            wantSpace = VbaBuiltins.KeywordWantsSpace(name);
        }

        public static bool IsOwnProcName(string name, string enclosingProc)
        {
            if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(enclosingProc)) return false;
            string b = enclosingProc.ToLowerInvariant();
            int hash = b.IndexOf('#');
            if (hash >= 0) b = b.Substring(0, hash);
            return name.ToLowerInvariant() == b;
        }

        // ------------------------------------------------------------------
        // 选择
        // ------------------------------------------------------------------

        public void Move(int delta)
        {
            if (!Visible || _items.Count == 0) return;
            _sel = (_sel + delta) % _items.Count;
            if (_sel < 0) _sel += _items.Count;
            ScrollToSelected();
            OnMove?.Invoke();
        }

        public void SetSelected(int index)
        {
            if (_items.Count == 0) return;
            _sel = Math.Max(0, Math.Min(_items.Count - 1, index));
            ScrollToSelected();
            OnMove?.Invoke();
        }

        public int PageSize => Math.Max(1, ViewRows - 1);

        public void ScrollToSelected()
        {
            if (_sel < _top) _top = _sel;
            else if (_sel >= _top + ViewRows) _top = _sel - ViewRows + 1;
            int maxTop = Math.Max(0, _items.Count - ViewRows);
            if (_top > maxTop) _top = maxTop;
            if (_top < 0) _top = 0;
        }

        public void ScrollBy(int lines)
        {
            if (!Visible) return;
            int maxTop = Math.Max(0, _items.Count - ViewRows);
            _top = Math.Max(0, Math.Min(maxTop, _top + lines));
            OnMove?.Invoke();
        }

        /// <summary>滚轮 / 拖滚动条：直接指定顶行。</summary>
        public void SetTop(int top)
        {
            if (!Visible) return;
            int maxTop = Math.Max(0, _items.Count - ViewRows);
            _top = Math.Max(0, Math.Min(maxTop, top));
            if (_sel < _top) _sel = _top;
            else if (_sel >= _top + ViewRows) _sel = _top + ViewRows - 1;
            OnMove?.Invoke();
        }

        public void Hide()
        {
            if (!Visible) return;
            Visible = false;
            _items = new List<Candidate>();
            _sel = 0; _top = 0;
            _wordComplete = false;
            OnHide?.Invoke();
        }

        /// <summary>
        /// 这一屏候选还是不是"光标前这个词"的答案 —— 给轮询复核用。
        /// ★背景：快照不是原子的（VBE 先落文本、后挪光标）。上一轮可能读到"新文本 + 旧光标"，
        ///   候选就是拿短一格的词（甚至空词）算出来的；而文本从此不再变化，触发条件
        ///   （changed）再也走不到 ⇒ 窗口一直挂着那一屏错候选：打全了还在提示，
        ///   该弹的却什么都没弹。轮询每跳复核一次，对不上就让 Trigger 重算。
        /// </summary>
        public bool ListMatches(Snapshot snap)
        {
            if (!Visible || snap == null) return false;
            if (!string.Equals(snap.Module ?? "", _ctxModule ?? "", StringComparison.OrdinalIgnoreCase))
                return false;
            if (snap.Line != _ctxLine) return false;
            string line = snap.Text ?? "";
            int caret = CaretMapper.For(line).CharColFromDisp(snap.CaretCol);
            string word = Rules.WordBefore(line, caret, out int wordStart);
            if (wordStart != _ctxWordStart) return false;
            return string.Equals(word, _ctxWord, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>接受选中的候选：写回 VBE，然后收起窗口。</summary>
        public bool Accept()
        {
            if (!Visible || _items.Count == 0) return false;
            var cand = _items[_sel];
            return AcceptName(cand.Name);
        }

        public bool AcceptName(string name)
        {
            if (string.IsNullOrEmpty(name) || Backend == null) { Hide(); return false; }

            // ★写完之前重新取一次快照：候选项算出来之后用户可能又敲了字，
            //   拿旧的 word_start_col 去替换会把行改坏。
            var snap = Backend.Snapshot();
            if (snap == null) { Hide(); return false; }

            int wordStart;
            string acceptLine = snap.Text ?? "";
            int acceptCaret = CaretMapper.For(acceptLine).CharColFromDisp(snap.CaretCol);
            Rules.WordBefore(acceptLine, acceptCaret, out wordStart);
            int endCol = acceptCaret;
            if (wordStart > endCol) wordStart = endCol;
            // （对标 IDEA）：补全替换的是**整个标识符**，不是"光标左边那一截"。
            //   光标停在 `MsgB|ox` 中间按 Tab 时，旧实现只换 [wordStart, caret)，
            //   结果是 `MsgBoxox`。IDEA 在这里也是整词替换 —— 右侧连续的标识符字符
            //   一并吃掉（遇到 `(` `.` `,` 等就停）。
            while (endCol <= acceptLine.Length && Rules.IsIdentChar(acceptLine[endCol - 1]))
                endCol++;

            // 复核"现在还是当初算候选的那个位置吗"。候选窗开着时按 Home/End 或点到
            //   同一行别处，行文本没变、轮询不重触发；此时按 Tab 会拿新的 wordStart 去替换
            //   （插到行首 / 把词截成两半）。只比行号/取词起点/模块，不比词本身（多打一个
            //   字母是正常的，那时 wordStart 不变、必须放行）。
            if (_ctxModule != null &&
                (snap.Line != _ctxLine ||
                 wordStart != _ctxWordStart ||
                 !string.Equals(snap.Module ?? "", _ctxModule, StringComparison.OrdinalIgnoreCase)))
            {
                Hide();
                return false;
            }

            string enclosing = null;
            foreach (var ms in _scopes)
            {
                if (!string.Equals(ms.Module, snap.Module, StringComparison.OrdinalIgnoreCase)) continue;
                var p = Parser.ProcOfLine(ms.Procs, snap.Line);
                enclosing = p == null ? null : p.Name;
                break;
            }
            if (enclosing == null) enclosing = Backend.EnclosingProcName();

            Followup(name, enclosing, out bool wantParens, out bool wantSpace);
            bool ok = Backend.ApplyCompletion(snap.Line, wordStart, endCol, name,
                wantParens, wantSpace, enclosing);
            Hide();
            if (ok)
            {
                // 记一笔"刚写进去的是这个词" —— 轮询下一拍发现文档变了会再触发一次，
                // 那时光标处正是这个词，不挡住的话用户会看到自己刚确认的名字又被提示。
                _acceptedWord = name;
                _acceptedModule = snap.Module ?? "";
                _acceptedLine = snap.Line;
                _acceptedTicks = Environment.TickCount64;
                // 这里只记一笔，**不**立刻写盘 —— 见 App.PollOnce 里的合并 Flush。
                //   不在每次接受候选时 WriteAllText + File.Move，家目录在
                //   OneDrive / 网络盘时确认完会明显卡一下，而且记录只增不减。
                Recent?.Note(name);
                InvalidatePool();
            }
            return ok;
        }

    }
}
