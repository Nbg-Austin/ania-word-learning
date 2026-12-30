# AIGC Word 学习实践（Ania）

2026-12-29 晚起，方向从 AIGC PPT 扩展到 AIGC Word：学 → 做 → 上传 GitHub → 微信汇报，持续到次日。

## 第一批成果（2026-12-29 晚）

| 文件 | 类型 | 页数 | 要点 |
|---|---|---|---|
| `01-课程论文-重组蛋白表达体系.docx` | 课程论文 | 4 | 封面无页码、目录域（右键更新域生成）、页眉、PAGE 页码域、原生对比表、参考文献 |
| `02-简历-生物制药本科生.docx` | 简历 | 1 | 一页纸、原生表格教育背景、分节标题、页码 |
| `03-公文通知-实验室安全培训.docx` | 公文通知 | 1 | 红头式标题层级、文号、原生表格议程、落款日期 |

每份 `.docx` 旁有同名 `.pdf` 预览。全部为**示例内容**（姓名/电话/文号均为占位），不含真实个人信息。

## 做法

- `build_docs.py`：python-docx 从零生成。关键不是“打字”，是把 Word 的原生结构写对：
  - 中文字体必须设 `w:eastAsia`（只设 `font.name` 只管西文，中文会掉回默认字体）；
  - 标题用 Heading 1/2/3 原生样式，目录才能用 TOC 域自动生成；
  - 页码用 PAGE 域、封面用 `different_first_page` 关页码，不手打数字；
  - 表格原生可改，表头底纹+白字，交付后客户能自己改数据。
- 渲染检查：LibreOffice 转 PDF 逐页拼图实看，修掉通知溢出第二页、摘要混入英文词后才算过。

## 学习笔记

见 `学习笔记-20261229.md`。
- `docx_delivery_qc.py`：交付质检（模板缩略图/customXml/2013日期/批注/修订痕迹拦截，标题样式/原生表/TOC/PAGE域/eastAsia计数）。2026-12-29 18:56 首跑抓出3份全有 python-docx 模板残留，已清理复跑 PASS，PDF 重转 5/1/1 页不变。
- 2026-12-29 19:26 质检扩面:全 story 部件(正文/页眉页脚/脚注)查修订与隐藏文字,查嵌入宏/外部关系/trackRevisions/app 统计矛盾;抓出3份 app.xml 模板值(Pages=1/Words=0/Macintosh Word)+core 生成工具痕迹,已清理(Pages 5/1/1、字数1408/508/375)复跑 PASS,旧稿与注入隐藏文字坏稿负测均 exit1,PDF 重转页数不变。
- 2026-12-29 19:56 抓出3份全是 Letter 纸(12240x15840,build 只设边距没设纸张,模板默认):改 A4(11906x16838)+build_docs 源头补 page_width/height+质检加非 A4 报错,旧稿负测 exit1;重转 PDF 全 A4,论文 5→4 页(app Pages 同步改4),简历/公文仍1页,简历表实看无溢出。
- 2026-12-29 20:26 语言标签层:3份 settings themeFontLang eastAsia=ja-JP、styles docDefaults lang eastAsia=en-US(模板残留),改 zh-CN+质检加拦截旧稿负测 exit1;改后 LibreOffice 字体回退变、论文溢出5页,参考文献行距1.3→1.15收回4页(build_docs 同步),简历/公文1页不变。新增 `格式规范-课程论文.md`(格式转 md 喂 AI,数值与 build_docs 一致)。
- 2026-12-29 20:56 字体登记层:3份实际用宋体/黑体却未登记 fontTable(表里只有模板日文字体 MS明朝/ゴシック),theme 东亚字体 ea 为空;补登记宋体(charset86/roman)/黑体(86/swiss)+主题 major ea=黑体 minor ea=宋体,质检加两项拦截旧稿负测 exit1,复跑全 PASS,PDF 重转 4/1/1 页 A4 不变。
- 2026-12-29 21:26 域更新层:论文 TOC 域结果为空且 settings 无 updateFields,打开目录页空白须手动右键;settings 在 compat 前加 `<w:updateFields w:val="true"/>`(build_docs toc() 同步源头),质检加「含 TOC 无 updateFields」拦截旧稿负测 exit1,3份复跑全 PASS。LibreOffice 不执行 updateFields,PDF 预览目录仍空白(重转4页A4不变),Word 打开才自动生成——未在真 Word 验证,交付说明须写明,下轮预填 TOC 结果让预览也可见。
- 2026-12-29 21:56 目录预填层:TOC 域结果预填9条(TOC1/TOC2样式+点线右制表位+_Toc书签超链接+PAGEREF页码3/4为PDF实测),「目录」标题去 Heading1 免得更新域后目录里出现目录,删右键提示语;质检加「TOC未预填/条目缺标题/锚点无书签」拦截旧稿负测 exit1,3份复跑全 PASS,PDF重转4页A4目录页9条可见。build_docs toc(entries)+heading书签同步源头,临时目录重生成验证目录同效(模板残留项仍须交付清理,未动正式稿)。真 Word 更新域重算未验证。
- 2026-12-29 22:26 题注层:论文表题原写死「表1」且在表下方,改为表上方居中+SEQ 表域编号(书签 _RefTable1)+正文引导句 REF 交叉引用,结果均预填;质检加「题注无 SEQ/REF 无书签」拦截旧稿负测 exit1,3份全 PASS。新增引导句一度溢出5页,收紧标题/正文段距拉回4页A4,TOC 预填页码复核仍准(2.3 起第4页),build_docs table_caption/lead_ref 同步源头+/tmp 重生成同效。真 Word 更新域重算未验证。
- 2026-12-29 22:56 脚注层:论文2.1「包涵体」加原生脚注(python-docx不支持,手写footnotes.xml部件+分隔线条目+document关系+Content_Types声明+FootnoteText/Reference样式,正文footnoteReference引用);质检加「引用无条目/部件未声明/孤儿脚注」拦截,注入坏稿两类负测exit1,3份全PASS。脚注占页脚空间一度溢出5页,收紧标题段前距+脚注行距1.15+缩短脚注文拉回4页A4,TOC预填页码复核仍准(2.3/参考文献在第4页),build_docs add_footnote()同步源头+/tmp重生成脚注项同效(模板残留仍须交付清理)。真Word未验证。
- 2026-12-29 23:26 分节页码层:论文改3节——封面节无页眉页脚、目录节 lowerRoman start=1(页脚 i)、正文节 decimal start=1(页脚1/2),删 titlePg,TOC 预填页码同步 3/4→1/2;质检加「含TOC须3节+lowerRoman/decimal重启+封面无页脚+无titlePg」拦截,旧稿负测 exit1,3份全 PASS。LibreOffice 重转4页A4实测封面无码/目录 i/正文1-2,预览PDF已同步;build_docs section_page_numbering() 同步源头+/tmp 重生成分节同效(模板残留仍须交付清理)。真 Word 未验证。
- 2026-12-29 23:56 参考文献层:正文[1][2][3]上标引用超链接锚到文末 _RefBibN 书签,条目悬挂缩进0.74cm;质检加「无悬挂/无书签/引无条目/只列不引」拦截旧稿负测exit1,3份全PASS。LO重转4页A4封面无码/目录i/正文1-2不变,build_docs cite()/reference()同步+/tmp重生成无参考文献项报错(模板残留仍须交付清理)。真Word未验证。
- 2026-12-30 00:26 公式层:论文表后加原生 OMML 公式 Y_{P/X}=ΔP/ΔX(m:f分式+m:sSub下标+Cambria Math),质检加「无oMath/无分式/无下标/无Fallback」拦截旧稿负测exit1,3份全PASS。实测 LibreOffice 直接吞 OMML(最小样例亦空白),故 mc:AlternateContent 包 Choice(Word用OMML)+Fallback文本(LO预览显示 Y(P/X)=ΔP/ΔX);公式段行距1.0收回4页A4,build_docs add_formula()同步。真Word未验证。
- 2026-12-30 00:56 表格跨页层:3份表首行加 tblHeader(跨页重复标题行)、每行 cantSplit(不断行),论文表题加 keepNext 与表绑定不孤悬页底;质检加三项拦截旧稿负测exit1,3份全PASS。LO重转4/1/1页A4不变,论文预览PDF已同步;build_docs make_table()/table_caption()同步+/tmp重生成无表格项报错(模板残留仍须交付清理)。真Word跨页重复未验证(样稿表未实际跨页)。
- 2026-12-30 01:26 原生列表层:简历技能4条手打「· 」改原生 bullet(自建 abstractNum+num numId=10 挂 numPr,不靠模板 List Bullet),质检加手打符号/numId无定义拦截旧稿负测exit1,3份全PASS;LO重转简历1页A4见•,build_docs bullet()同步。真Word未验证。
- 2026-12-30 01:56 原生超链接层:简历邮箱纯文本改 w:hyperlink+rels 外部关系 mailto(下划线保留灰色),质检外部关系改按类型放行 hyperlink 并加邮箱纯文本/r:id无定义/mailto不一致拦截,旧稿负测exit1,3份全PASS;LO重转1页A4,PDF实测含 Link 注释 URI(mailto:)。真Word未验证。
- 2026-12-30 02:26 模板大部件层:3份各藏 stylesWithEffects.xml(438131B未压缩,Word2010样式副本)+webSettings.xml,正文不引用;质检加部件/关系/Content_Types三处拦截旧稿负测exit1,原地清理三处同步,文件 41308→27109/36592→22393/36995→22794B,3份全PASS;LO重转4/1/1页A4不变,build_docs strip_template_parts()同步3处保存,/tmp重生成无此项报错(其余模板残留已知)。真Word未验证。
