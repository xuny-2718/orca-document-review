export const markup = `<header>
  <span id="filename">打开文档</span>
  <button id="choose" title="选择工作区文档" hidden><i data-i="down"></i></button>
  <div class="tools">
    <button id="renderer" title="切换预览模式" aria-haspopup="dialog" hidden></button>
    <button id="dock" hidden title="在右侧栏打开" aria-label="在右侧栏打开"><i data-i="dock"></i></button>
    <button id="find" title="查找正文 (Ctrl / ⌘ + F)" aria-label="查找正文"><i data-i="search"></i></button>
    <button id="reload" title="重新加载"><i data-i="refresh"></i></button>
    <button id="history" title="版本历史与备份" aria-label="版本历史与备份" aria-haspopup="dialog"><i data-i="clock"></i></button>
    <button id="toggle" title="批注列表"><i data-i="note"></i><b id="count">0</b></button>
  </div>
</header>
<div id="notice" hidden role="status"></div>
<section id="library" hidden>
  <div class="shelf">
    <div class="library-head"><div class="stack" aria-hidden="true"><i data-i="paper"></i></div>
      <div><h1>文档审阅</h1><p>选择工作区中的 Word 或 PowerPoint 文件</p></div>
      <button id="rescan" title="刷新文件列表"><i data-i="refresh"></i></button>
    </div>
    <div class="search"><i data-i="search"></i><input type="search" id="filter" placeholder="搜索文件名或文件夹" aria-label="搜索文档"></div>
    <div id="files"></div>
  </div>
</section>
<div id="reviewBar" hidden>
  <div id="compare" hidden>
    <button id="before">修改前</button><button id="after">修改后</button>
    <button id="backNote" title="上一处修改">‹</button>
    <button id="reviewIndex" title="定位并查看修改要求"></button>
    <button id="nextNote" title="下一处修改">›</button>
  </div>
  <span id="reviewStatus" role="status"></span>
  <button id="discard" title="仅清理未改动的预备副本">清理副本</button>
  <button id="recover" title="取回批注到待发送列表，不会自动重发">取回批注</button>
  <button id="finish">完成</button>
</div>
<div id="findBar" hidden>
  <input id="findText" type="search" placeholder="查找正文" aria-label="查找正文">
  <small id="findCount"></small><button id="findPrev" title="上一处">↑</button><button id="findNext" title="下一处">↓</button>
  <input id="goto" type="number" min="1" title="输入页码后按 Enter" aria-label="跳到第几页">
  <button id="findClose" title="关闭搜索">×</button>
</div>
<main>
  <nav id="slides" aria-label="幻灯片缩略图" hidden></nav>
  <div id="viewport" tabindex="0"><div id="pages"></div></div>
  <aside hidden>
    <h2>批注 <span id="listCount"></span><button id="close" title="收起批注">×</button></h2>
    <div id="list"></div>
  </aside>
  <div id="undoBar" hidden><span role="status" id="removed"></span>
    <button id="undo" title="撤销删除 (Ctrl / ⌘ + Z)" aria-keyshortcuts="Control+Z">撤销</button>
  </div>
  <section id="delivery" hidden aria-label="批注操作">
    <button id="reviewNotes" title="查看批注"><i data-i="note"></i><span id="total"></span></button>
    <div class="actions">
      <button id="current" title="保留原件，发送到当前聊天并生成修订版">发送批注<i data-i="insert"></i></button>
      <button id="direct" aria-expanded="false" aria-controls="destination" aria-label="直接发送选项" title="选择其他会话或仅填入输入框"><i data-i="chevron"></i></button>
    </div>
    <div id="destination" hidden>
      <div class="row"><select id="chats" aria-label="选择目标聊天"><option value="">正在读取会话…</option></select>
      <button id="discover" title="刷新会话"><i data-i="refresh"></i></button></div>
      <button id="send" class="primary" disabled>发送批注</button>
      <button id="insert" title="在当前输入框中补充要求后手动发送">仅加入聊天草稿</button>
    </div>
  </section>
</main>
<button id="ask" aria-keyshortcuts="Control+Shift+X" hidden><i data-i="area"></i>提出修改要求 <kbd>Ctrl Shift X</kbd></button>
<form id="editor" hidden>
  <label id="target" class="sr" for="comment"></label>
  <blockquote hidden id="quote"></blockquote>
  <textarea id="comment" rows="1" maxlength="1800" placeholder="描述你希望进行的修改" required></textarea>
  <div class="row">
    <button type="button" id="deleteNote" title="删除批注" aria-label="删除批注" hidden><i data-i="trash"></i></button>
    <button type="button" id="cancel" title="取消 (Esc)" aria-label="取消">×</button>
    <button id="save" aria-label="添加批注" title="添加批注 (Enter)"><i data-i="check"></i></button>
  </div>
</form>
<footer>
  <div class="group">
    <button id="text" aria-pressed="true" title="划选文字或点击图形，Shift 选整体，Alt 单击切换重叠对象，双击选词、三击选段"><i data-i="type"></i>自动</button>
    <button id="area" aria-pressed="false" title="框选任意区域"><i data-i="area"></i>框选</button>
  </div>
  <div class="group" id="pager">
    <button id="prev" title="上一张" aria-label="上一张" hidden><i data-i="prev"></i></button>
    <button id="position" title="跳转到指定页"></button>
    <button id="next" title="下一张" aria-label="下一张" hidden><i data-i="next"></i></button>
  </div>
  <div class="zoom">
    <button id="minus" title="缩小" aria-label="缩小"><i data-i="minus"></i></button><button id="fit" title="恢复默认缩放 (Ctrl + 滚轮可局部缩放)">适宽</button><button id="plus" title="放大" aria-label="放大"><i data-i="plus"></i></button>
  </div>
</footer>
<dialog id="dialog"><h2><span id="title"></span><button id="dismiss">×</button></h2><div id="options"></div></dialog>`
