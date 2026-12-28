const pptxgen = require("pptxgenjs")
const {applyTheme} = require("../.agents/skills/pptx/scripts/apply_theme.js")
const path = require('node:path')
const pres = new pptxgen()
pres.layout = "LAYOUT_WIDE"
const THEME = {name:"炽橙玻璃",headFontFace:"Microsoft YaHei",bodyFontFace:"Microsoft YaHei",colors:{
  dk1:"000000",lt1:"FFFFFF",dk2:"191919",lt2:"D5D5D8",
  accent1:"FF681D",accent2:"FFA55C",accent3:"A6A5AA",accent4:"FFB475",accent5:"E64913",accent6:"FFDCAB",hlink:"FF9152",folHlink:"DB7046"}}
pres.theme = {headFontFace:THEME.headFontFace,bodyFontFace:THEME.bodyFontFace}
pres.title="第 7 期  让 Agent 自动化操作浏览器"
pres.author="Codex"
pres.subject="用 Playwright MCP 连接 Agent 和浏览器"
const C=pres.SchemeColor
const W=40/3
function box(name,x,y,w,h,fontSize,color,bold=true,align="left",type="body",charSpacing=0){
  return {placeholder:{options:{name,type,x,y,w,h,fontSize,color,bold,align,charSpacing,margin:0,paraSpaceAfter:0,paraSpaceBefore:0,valign:'middle',wrap:false}}}
}
function frame(title,objects) {
  pres.defineSlideMaster({title,background:{color:C.text1},objects})
}
frame("封面",[
  box("issue",.81,1.43,4,.42,15,C.accent1,true,"left","body",2),
  box("lead",.75,2.07,5.7,1.29,74,C.background1,true,"left","title"),
  box("action",.76,3.44,6.1,1.04,48,C.background1),
  box("detail",.81,4.83,6.1,.48,19,C.background2,false)
])
frame("浏览器搜索",[
  box("tool",.6,.83,W-1.2,.44,16,C.accent1,true,"center","body",1.6),
  box("title",.5,1.52,W-1,.93,40,C.background1,true,"center","title"),
  box("request",.7,2.83,W-1.4,.58,21,C.background2,false,"center"),
  box("query",3.19,4.37,6.3,.84,34,C.background1,false)
])
let sectionTitle = "浏览器自动化"
pres.addSection({title:sectionTitle})
function scene(masterName,image,altText){
  const s=pres.addSlide({masterName,sectionTitle})
  s.addImage({path:path.join(__dirname,image),x:0,y:0,w:W,h:7.5,objectName:'scene',altText})
  return s
}
function write(s,placeholder,t) {s.addText(t,{placeholder,objectName:placeholder,lang:'zh-CN'})}
const accent=text=>({text,options:{color:C.accent1}})
const a=scene("封面","cover.png","橙色玻璃光标点在层叠的浏览器窗口上。")
write(a,"issue","第 07 期")
write(a,"lead",[{text:"让 "},accent("Agent")])
write(a,"action","自动化操作浏览器")
write(a,"detail","打开网页、填写表单、上传图片")
a.addNotes(`想象一下，你要把三个搜索结果的标题和链接发给同事。平时你会打开浏览器，敲关键词，再把标题和网址一条条复制出来。要是每天都要做一遍，哪些动作可以交给 Agent？

今天就从这个小任务开始。我们把要找的内容、需要几条结果、最后要交付什么说清楚，看看 Agent 怎样在网页上完成这些操作。同样的方法也可以用来点击按钮、填写表单和上传图片。

有些网页需要先登录。本期用 Playwright 的官方浏览器扩展连接已经登录的 Chrome 或 Edge。你可以先自己扫码登录，授权连接后，Agent 就能沿用这次登录状态。`)
const b=scene("浏览器搜索","search.png","橙色光标落在玻璃搜索框右侧的提交键上。")
write(b,"tool","Playwright MCP")
write(b,"title",[accent("Agent"),{text:" 规划步骤，"},accent("Playwright"),{text:" 操作网页"}])
write(b,"request","“帮我搜一下 AI Agent，整理前 3 条结果的标题和链接。”")
write(b,"query","AI Agent")
b.addNotes(`请看搜索框。假设我对 Agent 说：“打开百度，搜索 AI Agent，把前 3 条结果的标题和链接整理出来。”我给出了目标和交付要求，具体该点哪里、先做什么，由 Agent 根据页面内容来判断。

Agent 先让 Playwright 打开百度，找到输入框，再让它填入关键词并提交搜索。等结果页出现，Agent 根据返回的页面内容识别前三条结果，把每个标题和对应的网址放在一起。可以现场打开其中一条链接，核对它和标题是否匹配。

这两者通过 MCP（Model Context Protocol，模型上下文协议）连接。可以把 MCP 想成一个通用的 USB 接口。Playwright MCP 通过这个接口向 Agent 提供浏览器操作工具，并把操作结果传回来，供 Agent 决定下一步。`)

function section(title) {
  sectionTitle = title
  pres.addSection({title})
}
function sideLayout(name,x){
  frame(name,[
    box("label",x+.04,1.38,5.95,.44,16,C.accent1,true,"left","body",1.1),
    box("first",x,2.12,6.3,.91,43,C.background1,true,"left","title"),
    box("second",x,3.13,6.3,1.02,48,C.accent1),
    box("caption",x+.04,4.75,6.12,.55,19,C.background2,false)
  ])
}
sideLayout("左图右文",6.62)
sideLayout("左文右图",.79)
frame("任务范围",[
  box("label",.85,1.06,6,.42,16,C.accent1,true,"left","body",1.05),
  box("first",.81,1.80,6.7,.88,40,C.background1,true,"left","title"),
  box("second",.76,2.94,6.7,1.41,69,C.accent1),
  box("caption",.85,4.99,6.28,.59,19,C.background2,false)
])
// PowerPoint crops one quadrant of the artwork for each new slide.
function topic(frameName, index, altText, label, first, second, caption, script) {
  const s=pres.addSlide({masterName:frameName,sectionTitle})
  const left=frameName==="左图右文"
  const size=frameName==="任务范围" || index===7 ? 5.95 : 6.28
  s.addImage({path:path.join(__dirname,index<4?'setup.png':'cases.png'),
    x:left ? (6.66-size)/2 : W-size-.15, y:(7.5-size)/2, w:size,h:size,objectName:'scene',altText})
  write(s,'label',label)
  write(s,'first',first)
  write(s,'second',second)
  write(s,'caption',caption)
  s.addNotes(script)
}
const white=text=>({text,options:{color:C.background1}})
section("连接浏览器")
topic("左图右文",0,"钥匙和浏览器中的用户头像。","登录状态",
  "让 Agent 接着用","已登录的浏览器","你先扫码登录，再授权连接当前窗口。",
  `每次演示都要重新扫码，会把一个简单的任务打断。比如要整理自己的 B 站关注列表，第一步是确认浏览器里已经登录了正确的账号。

这次用 Playwright 的官方扩展连接日常使用的 Chrome 或 Edge。登录由你自己完成。授权连接后，只要网站的登录状态仍然有效，Agent 就能在这个浏览器里继续操作。

如果网页又回到了登录页，先检查连接的是哪个浏览器、哪个账号。需要重新验证时，自己完成验证后再继续。

Playwright MCP 项目
https://github.com/microsoft/playwright-mcp`)
topic("左文右图",1,"橙色扩展拼图块与浏览器窗口。","第 1 步    安装扩展",
  "在浏览器中安装",[{text:"Playwright",options:{fontSize:39}},white(" "),{text:"Extension",options:{fontSize:39}}],"选用你平时登录的 Chrome 或 Edge。",
  `先在平时使用的浏览器里打开扩展商店链接，找到 Playwright Extension，按页面提示安装。演示时可以打开扩展管理页面，让大家看到它已经启用。

如果电脑上有多个浏览器，或者同一个浏览器有多个用户配置，请先切到准备演示的那个。后面配置 OpenCode 时，也要说明自己使用的是 Chrome 还是 Edge。

扩展商店
https://chromewebstore.google.com/detail/playwright-extension/mmlmfjhmonkocbjadbfplnigmagldckm

官方扩展说明
https://github.com/microsoft/playwright/tree/main/packages/extension`)
topic("左图右文",2,"终端窗口前的橙色设置齿轮。","第 2 步    配置 OpenCode",
  "在 OpenCode 中",[{text:"添加 Playwright MCP",options:{fontSize:37}}],"让 Agent 保留原有配置，只添加新连接。",
  `这一步可以直接请 Agent 修改 OpenCode 的全局配置。下面以 Edge 为例，使用 Chrome 时替换浏览器名称。

可以直接对 Agent 说

“请在 OpenCode 的全局配置中添加 Playwright MCP，使用官方浏览器扩展连接我正在用的 Edge。保留已有配置，只增加这项连接。修改后告诉我改了哪个文件，以及新增了哪些设置。”

如果使用扩展令牌，请在本机为 PLAYWRIGHT_MCP_EXTENSION_TOKEN 设置自己的值。演示时隐藏具体内容，避免把令牌放进幻灯片、聊天记录或录屏。

最后检查一次改动，确认原先的设置还在，然后重启 OpenCode。`)
topic("任务范围",3,"放大镜下的三张搜索结果页。","第 3 步    重启 OpenCode",
  "用一次搜索测试连接",[accent("3"),{text:" 条结果",options:{fontSize:43,color:C.background1}}],"在百度搜 AI Agent，核对前三条的标题和链接。",
  `重启 OpenCode 后，回到开场的例子。让 Agent 做一个容易核对、不会修改账号内容的任务。

可以直接对 Agent 说

“使用 Playwright MCP 打开百度，搜索‘AI Agent’。按页面顺序整理前 3 条搜索结果的标题和链接。”

观察浏览器有没有实际打开页面、输入关键词并提交搜索。等 Agent 交回清单，逐条对照页面，再点开一个链接确认标题对应。搜索结果会变化，现场以浏览器里看到的内容为准。

如果没有反应，先检查 OpenCode 是否已重启，扩展是否启用，以及浏览器里是否有等待确认的连接请求。`)
section("浏览器实操")
topic("左文右图",4,"三个立体代码符号键帽。","实操 01    LeetCode",
  "让 Agent 试做",[accent("Hot 100"),{text:" 第 2 题",options:{fontSize:40,color:C.background1}}],"运行测试，根据失败用例修改代码。",
  `从一道练习题开始，看看 Agent 能不能根据页面返回的测试结果修改代码。这里的“第 2 题”指 Hot 100 列表中排在第二位的题目。先看清题名，避免把列表顺序和题库编号弄混。

可以直接对 Agent 说

“用 Playwright MCP 打开 LeetCode 的 Hot 100 列表，进入第 2 题。读题后说明思路，在网页编辑器中写出解法并运行测试。如果失败，找出失败用例、解释原因并修改，最后告诉我测试结果。”

请观众看网页上的实际反馈。如果样例通过了，再讨论是否提交评测。样例运行成功和平台判题通过是两件事。`)
topic("左图右文",5,"橙色透明玻璃游戏手柄。","实操 02    I'm Not a Robot",
  "图片关卡要用","能看图的模型","让 Agent 在游戏页面里尝试通关。",
  `这里演示的是网页小游戏 I’m Not a Robot。打开游戏后，先问大家，这一关需要读文字还是看图？遇到图片关卡，需要选用能看图的模型，让它根据实际画面判断下一步。

可以直接对 Agent 说

“使用 Playwright MCP 打开 https://neal.fun/not-a-robot/ ，尝试玩这个小游戏。只通过页面上的正常操作完成挑战，不修改游戏代码或通关状态。失败后可以重试，卡住时告诉我关卡、画面内容和遇到的问题。”

讲解时可以停在一次失败上，看看模型是没有看清画面，还是理解了要求却点错了位置。这个示例仅用于该游戏。`)
topic("任务范围",6,"三枚代表关注账号的玻璃头像。","实操 03    B 站关注列表",
  "先列名单，确认后取关",[{text:"只查前 ",options:{fontSize:40,color:C.background1}},accent("20"),{text:" 个",options:{fontSize:42,color:C.background1}}],"筛出近一年没有公开更新的账号。",
  `几年前关注的账号，现在可能已经很久没更新了。先让 Agent 准备一份候选名单，决定权留给自己。

可以直接对 Agent 说

“请用 Playwright MCP 检查我的 B 站关注列表，只看前 20 个账号。逐个查看主页，列出一年内没有公开更新的账号。每条记录包含昵称、主页链接和最后公开更新时间。无法核实更新时间的账号单独列出。先把名单交给我，等我明确确认具体账号后再取关。”

展示名单时，随机打开一个主页，核对日期。页面没有显示日期，也可能是内容不可见，不能据此判断对方停更。即使随后要批量操作，也先从少量已确认的账号开始。`)
topic("左图右文",7,"三本叠放的橙色玻璃书。","实操 04    Books to Scrape",
  "从首页开始采集",[accent("2 页"),white("，共 "),accent("40 本书")],"逐本打开详情页，获取完整书名。",
  `这次用专门提供采集练习的 Books to Scrape。网站里的价格是演示数据。先让大家比较两种说法：“帮我抓些书籍信息”和“从首页开始，只采集前两页”。第二种说法给了 Agent 明确的起点和停止位置。

演示时打开 https://books.toscrape.com/ ，先看列表页，再点进第一本书的详情页。请大家留意，列表页中的长书名可能显示不全，需要到详情页核对完整书名和库存数量。

这次的目标是前两页共 40 本。采集结束后核对记录数和详情链接。数量对不上时，先找出漏项或重复项，别用猜测补齐。`)
const save=scene("浏览器搜索","download.png","文件下载栏显示预期的 Markdown 书单文件名。")
write(save,"tool","Books to Scrape")
write(save,"title",[white("每本书记录 "),accent("4 项信息")])
write(save,"request","完整书名、英镑价格、库存数量、详情页链接")
write(save,"query","书籍汇总.md")
save.addNotes(`把网址、采集范围、要收集的字段和输出文件放在同一条指令里。画面上的文件名是本次任务要求的交付格式。

可以直接对 Agent 说

“请用 Playwright MCP 打开 https://books.toscrape.com/ 。从首页开始采集前 2 页，共 40 本书。进入每本书的详情页，读取完整书名、价格（英镑）、库存数量和详情链接。每本书占一行，整理成 Markdown 表格，保存到当前目录下的‘书籍汇总.md’。遇到无法读取的字段请注明原因。”

拿到文件后，先数一数有多少条记录，再从表里挑两本书，打开详情链接，核对完整书名、价格和库存。价格使用英镑，库存需要具体数量，仅写“有货”还不够。`)
section("实操建议")
const close=scene("左文右图","done.png","叠放的浏览器窗口显示发光的橙色对勾。")
write(close,"label","浏览器自动化")
write(close,"first","先小范围测试")
write(close,"second","再批量执行")
write(close,"caption","你想把哪项重复操作交给 Agent？")
close.addNotes(`回顾刚才的几个任务。测试连接时，我们只要三条搜索结果。清理关注列表时，先检查二十个账号，还要等本人确认。采集书籍时，也先限定两页，再核对书名和库存。

下一次交给 Agent 一个任务，可以先想清楚三个问题。它从哪个页面开始？这次处理多少条？拿到什么样的结果，自己才有办法核对？

请大家找一个平时反复做的网页操作，只让 Agent 先完成其中一小部分。检查结果符合预期，再把同样的做法用到更多页面。涉及账号变更的操作，继续保留人工确认。`)
async function build(){
  const fileName=path.join(__dirname,"raw.pptx")
  await pres.writeFile({fileName})
  await applyTheme(fileName,THEME)
}
build()

