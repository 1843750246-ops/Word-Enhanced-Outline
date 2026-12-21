using System;
using System.Collections.Generic;
using System.Linq;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Text.RegularExpressions;
using System.Reflection;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office=Microsoft.Office.Core;
using Word=Microsoft.Office.Interop.Word;
using Extensibility;
[assembly: AssemblyVersion("1.5.0.0")]
[assembly: ComVisible(false)]
namespace LocalWordNavigator15 {
 [ComVisible(true),Guid("C64B32D1-246D-4490-B617-191FA9D6241B"),ProgId("LocalWordNavigator15.Connect"),ClassInterface(ClassInterfaceType.AutoDispatch)]
 public sealed class Connect : _IDTExtensibility2,Office.ICustomTaskPaneConsumer,Office.IRibbonExtensibility {
   Word.Application app; Office.ICTPFactory factory;
   readonly Dictionary<int,Host> windows=new Dictionary<int,Host>();
   sealed class Host { public Office.CustomTaskPane dock; public OutlinePane ui; }
   string message=""; bool stopping;
   public string GetCustomUI(string id){
    return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui""><ribbon><tabs><tab idMso=""TabView""><group id=""LocalDocTree15Group"" label=""章节导航""><button id=""LocalDocTree15Open"" label=""增强大纲"" size=""large"" imageMso=""ViewOutlineView"" screentip=""打开或关闭增强大纲"" supertip=""在左侧按层级导航，包括表格内的标题。"" onAction=""OpenOutline""/></group></tab></tabs></ribbon></customUI>";
   }
   public void CTPFactoryAvailable(Office.ICTPFactory value){factory=value;}
   public void OnConnection(object application, ext_ConnectMode mode,object instance,ref Array args){
    try {
     app=(Word.Application)application;
     app.WindowActivate+=Activate;
     app.WindowSelectionChange+=SelectChanged;
     app.DocumentBeforeSave+=BeforeSave;
     app.DocumentChange+=DocChanged;
     ((Office.COMAddIn)instance).Object=this;
    }catch(Exception e){message=e.Message;}
   }
   public void OnStartupComplete(ref Array args){}
   public void OnAddInsUpdate(ref Array args){}
   void UpdateCurrent(bool force){
    if(stopping||windows.Count==0)return;
    try{
     Word.Window win=app.ActiveWindow;
     Host h;
     if(win!=null&&windows.TryGetValue(win.Hwnd,out h)&&!h.ui.IsDisposed&&h.dock.Visible)h.ui.Schedule(force);
    }catch{}
   }
   void Activate(Word.Document doc,Word.Window win){UpdateCurrent(false);}
   void SelectChanged(Word.Selection sel){
    if(stopping||windows.Count==0)return;
    try{
     Word.Window win=app.ActiveWindow;
     Host h;
     if(win!=null&&windows.TryGetValue(win.Hwnd,out h)&&!h.ui.IsDisposed&&h.dock.Visible)
       h.ui.SelectionMoved(sel);
    }catch{}
   }
   void BeforeSave(Word.Document doc,ref bool saveAs,ref bool cancel){UpdateCurrent(false);}
   void DocChanged(){
    if(stopping||windows.Count==0)return;
    try{
     var open=new HashSet<int>();
     foreach(Word.Window win in app.Windows)open.Add(win.Hwnd);
     foreach(int k in windows.Keys.ToList())if(!open.Contains(k))Remove(k);
     UpdateCurrent(false);
    }catch{}
   }
   void Remove(int k){
    Host h=windows[k];windows.Remove(k);
    try{h.ui.Detach();}catch{}
    try{h.dock.Delete();}catch{}
   }
   void Stop(){
    if(stopping)return;stopping=true;
    try{app.WindowActivate-=Activate;app.WindowSelectionChange-=SelectChanged;app.DocumentBeforeSave-=BeforeSave;app.DocumentChange-=DocChanged;}catch{}
    foreach(int k in windows.Keys.ToList())Remove(k);
    factory=null;app=null;
   }
   public void OnBeginShutdown(ref Array args){Stop();}
   public void OnDisconnection(ext_DisconnectMode mode,ref Array args){Stop();}
   public void OpenOutline(Office.IRibbonControl control){
    if(!Switch())MessageBox.Show("无法打开大纲。请确认已有可编辑的 Word 文档。\n"+message,"增强大纲",MessageBoxButtons.OK,MessageBoxIcon.Information);
   }
   public bool Switch(){
    try{
     if(factory==null){message="Word 尚未提供任务窗格接口。";return false;}
     Word.Window window=app.ActiveWindow;
     int id=window.Hwnd;Host h;
     if(windows.TryGetValue(id,out h)&&h.ui.IsDisposed)Remove(id);
     if(!windows.TryGetValue(id,out h)){
      Office.CustomTaskPane pane=factory.CreateCTP("LocalWordNavigator15.OutlinePane","增强大纲",window);
      try{
       pane.DockPosition=Office.MsoCTPDockPosition.msoCTPDockPositionLeft;
       pane.Width=315;
       var ui=(OutlinePane)pane.ContentControl;
       ui.Bind(window);
       h=new Host{dock=pane,ui=ui};windows.Add(id,h);
      }catch{try{pane.Delete();}catch{}throw;}
     }
     h.dock.Visible=!h.dock.Visible;
     if(h.dock.Visible)h.ui.Schedule(false);
     return true;
    }catch(Exception e){message=e.GetType().Name+" "+e.Message+" "+e.HResult.ToString("X");return false;}
   }
   public string ListStats(){
    Host h;return windows.TryGetValue(app.ActiveWindow.Hwnd,out h)?h.ui.Stats():"";
   }
   public string BuildVersion(){return "1.5";}
   public void RefreshAllHeadings(){
    Host h;if(windows.TryGetValue(app.ActiveWindow.Hwnd,out h)&&h.dock.Visible)h.ui.Schedule(true);
   }
   public string State(){
    try{Host h;if(windows.TryGetValue(app.ActiveWindow.Hwnd,out h))return h.dock.Visible+"|"+h.dock.DockPosition+"|"+h.ui.Report();}
    catch{}
    return (factory==null?"no factory":"ready")+"|"+message;
   }
 }
 [ComVisible(true),Guid("BD60D4AB-E9F6-4774-8441-50916FA9AC32"),ProgId("LocalWordNavigator15.OutlinePane"),ClassInterface(ClassInterfaceType.AutoDispatch)]
 public sealed class OutlinePane:UserControl {
  sealed class Item {
   public string title,name;public int level,parent;public int pos;public Word.Range anchor;public bool pin;public bool expanded=true;public int kind;public int scope;public TreeNode node;
  }
  Word.Window owner;
  List<Item> rows=new List<Item>();
  readonly TextBox query=new TextBox();
  readonly NavigationTree tree=new NavigationTree();
  readonly Label status=new Label();
  bool drawing;
  int depth=9;
  int scans=0;long elapsed=0;
  static readonly Color accent=Color.FromArgb(17,96,104);
  public OutlinePane(){
   BackColor=Color.White;Font=new Font("Microsoft YaHei UI",9.5f);

   Padding=new Padding(6,8,6,6);
   var top=new TableLayoutPanel{Dock=DockStyle.Top,Height=75,ColumnCount=1,RowCount=2,Margin=Padding.Empty};
   top.RowStyles.Add(new RowStyle(SizeType.Percent,50));top.RowStyles.Add(new RowStyle(SizeType.Percent,50));
   var search=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=3,RowCount=1,Margin=Padding.Empty};
   search.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,44));search.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));search.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,46));
   search.Controls.Add(new Label{Text="搜索",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,ForeColor=accent},0,0);
   query.Dock=DockStyle.Fill;query.AccessibleName="搜索章节标题";query.Margin=new Padding(1,4,1,2);
   query.TextChanged+=(s,e)=>Render();
   query.KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Escape){query.Clear();e.SuppressKeyPress=true;}else if(e.KeyCode==Keys.Enter&&tree.Nodes.Count>0){Go(tree.Nodes[0]);e.SuppressKeyPress=true;}};
   search.Controls.Add(query,1,0);search.Controls.Add(ButtonFor("清空",()=>{query.Clear();query.Focus();}),2,0);
   top.Controls.Add(search,0,0);
   var tools=new TableLayoutPanel{ColumnCount=4,RowCount=1,Margin=Padding.Empty,Dock=DockStyle.Fill};
   for(int j=0;j<4;j++)tools.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,j==3?34:22));
   tools.Controls.Add(ButtonFor("展开",()=>SetDepth(9)),0,0);
   tools.Controls.Add(ButtonFor("一级",()=>SetDepth(1)),1,0);
   tools.Controls.Add(ButtonFor("二级",()=>SetDepth(2)),2,0);
   tools.Controls.Add(ButtonFor("强制刷新",()=>Schedule(true)),3,0);
   top.Controls.Add(tools,0,1);
   status.Dock=DockStyle.Bottom;status.Height=31;status.BackColor=Color.FromArgb(238,246,247);status.ForeColor=Color.FromArgb(38,89,95);status.TextAlign=ContentAlignment.MiddleLeft;status.Padding=new Padding(5,0,0,0);status.Text="正在读取标题…";
   tree.Dock=DockStyle.Fill;tree.FullRowSelect=true;tree.ShowLines=false;tree.HideSelection=false;tree.BorderStyle=BorderStyle.None;tree.ShowNodeToolTips=true;tree.Indent=15;tree.ItemHeight=Math.Max(27,Font.Height+9);tree.ForeColor=Color.FromArgb(36,53,73);tree.AccessibleName="文档大纲";
   tree.AfterExpand+=(s,e)=>{if(!drawing)((Item)e.Node.Tag).expanded=true;};
   tree.AfterCollapse+=(s,e)=>{if(!drawing)((Item)e.Node.Tag).expanded=false;};
   SetupEdit();
   tree.MouseEnter+=(s,e)=>Schedule(false);
   tree.Enter+=(s,e)=>Schedule(false);
   query.Enter+=(s,e)=>Schedule(false);
   Controls.Add(tree);Controls.Add(status);Controls.Add(top);
  }
  Button ButtonFor(string name,Action action){
   var b=new Button{Text=name,Dock=DockStyle.Fill,FlatStyle=FlatStyle.Flat,Margin=new Padding(1),ForeColor=accent,BackColor=Color.FromArgb(239,247,247),Cursor=Cursors.Hand};
   b.FlatAppearance.BorderSize=0;b.Click+=(s,e)=>action();return b;
  }
  // Only attach to this document's own Word editing view. Never inspect input payloads.
  sealed class ViewEvents:NativeWindow {
   readonly OutlinePane ui;
   internal bool composing;
   internal ViewEvents(OutlinePane target,IntPtr view){ui=target;AssignHandle(view);}
   protected override void WndProc(ref Message m){
    int kind=m.Msg;
    if(kind==0x10D)composing=true;
    base.WndProc(ref m);
    if(ui.stopped||Handle==IntPtr.Zero)return;
    try{
     if(kind==0x10E||kind==0x08){
      bool pending=composing;composing=false;
      if(pending){ui.RequestLine(true);ui.Schedule(false);}
     }
     if(composing)return;
     switch(kind){
      case 0x10E: // IME composition finished
      case 0x102: // text input notification
      case 0x101: // also handles forward delete and undo
      case 0x300: case 0x302: case 0x303: case 0x304: // cut, paste, clear, undo
      case 0x202: // mouse selection completed
       ui.RequestLine(kind==0x202);break;
      case 0x0F: // Word redraws the text after a document command
       ui.RequestLine(false);break;
     }
    }catch{}
   }
  }
  delegate bool ChildVisitor(IntPtr handle,IntPtr arg);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr root,ChildVisitor visitor,IntPtr arg);
  [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,System.Text.StringBuilder sb,int length);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out uint pid);
  [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
  readonly List<ViewEvents> views=new List<ViewEvents>();
  bool Composing { get {return views.Any(v=>v.Handle!=IntPtr.Zero&&v.composing);} }
  // Word can update its formatting controls without repainting the edit view.
  // Subscribe only to value notifications on this document's own Word UI thread.
  delegate void ValueCallback(IntPtr hook,uint kind,IntPtr window,int obj,int child,uint thread,uint time);
  [DllImport("user32.dll")] static extern IntPtr SetWinEventHook(uint first,uint last,IntPtr module,ValueCallback handler,uint pid,uint thread,uint flags);
  [DllImport("user32.dll")] static extern bool UnhookWinEvent(IntPtr hook);
  [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h,uint flags);
  [DllImport("user32.dll")] static extern bool IsChild(IntPtr root,IntPtr h);
  IntPtr valueHook,wordRoot;
  ValueCallback onValue;
  bool valuePosted;
  int values;
  void WatchStyle(IntPtr root,uint pid,uint tid){
   if(valueHook!=IntPtr.Zero||pid==0||tid==0)return;
   wordRoot=root;
   onValue=OnValueChanged;
   valueHook=SetWinEventHook(0x800E,0x800E,IntPtr.Zero,onValue,pid,tid,0);
  }
  void OnValueChanged(IntPtr hook,uint kind,IntPtr window,int obj,int child,uint thread,uint time){
   try{
    if(stopped||valuePosted||hook!=valueHook||!initialized||!IsHandleCreated||!Visible||building||editRow!=null||window==IntPtr.Zero)return;
    if(window!=wordRoot&&GetAncestor(window,2)!=wordRoot)return;
    if(window==Handle||IsChild(Handle,window))return;
    valuePosted=true;values++;
    Post(()=>{
     valuePosted=false;
     if(stopped||building||!Visible||editRow!=null||Composing||valueHook==IntPtr.Zero)return;
     RequestLine(true);
    },24);
   }catch{}
  }
  void UnwatchStyle(){
   var h=valueHook;valueHook=IntPtr.Zero;
   if(h!=IntPtr.Zero)UnhookWinEvent(h);
  }

  void FindEditor(){
   if(owner==null||stopped)return;
   try{
    views.RemoveAll(v=>v.Handle==IntPtr.Zero);
    var root=new IntPtr(owner.Hwnd);uint thread=GetCurrentThreadId();
    uint pid; if(GetWindowThreadProcessId(root,out pid)!=thread)return;
    WatchStyle(root,pid,thread);
    EnumChildWindows(root,(h,arg)=>{
     try{
      uint process;
      if(GetWindowThreadProcessId(h,out process)!=thread||pid!=process||views.Any(v=>v.Handle==h))return true;
      var name=new System.Text.StringBuilder(32);GetClassName(h,name,name.Capacity);
      if(name.ToString()=="_WwG"){views.Add(new ViewEvents(this,h));}
     }catch{}
     return true;
    },IntPtr.Zero);
   }catch{}
  }
  void DisconnectEditor(){
   UnwatchStyle();
   if(editRow!=null)CloseEdit(false);
   foreach(var v in views)try{if(v.Handle!=IntPtr.Zero)v.ReleaseHandle();}catch{}
   views.Clear();editing=null;
  }
  internal void Bind(Word.Window window){
   owner=window;var handle=Handle;
   VisibleChanged+=(s,e)=>{if(Visible){FindEditor();RequestLine(true);}else DisconnectEditor();};
   FindEditor();
  }
  Item editing;
  bool posting,positionChanged,inLine,structureChange;
  int signals,live;long lineMs;
  string Display(Item entry){return entry.title.Length==0?entry.name+"（空标题）":entry.name;}
  void UpdateLabel(Item entry){
   string shown=Display(entry);
   string q=query.Text.Trim();
   if(q.Length>0&&(entry.node!=null)!=(entry.name.IndexOf(q,StringComparison.CurrentCultureIgnoreCase)>=0)){Render();return;}
   if(entry.node==null)return;
   entry.node.Text=shown;
   entry.node.ToolTipText=shown;
   patches++;
  }
  void RequestLine(bool moved){
   if(stopped||!initialized||owner==null||!Visible||inLine)return;
   if(!moved&&editing==null){ProbeBody();return;}
   positionChanged|=moved;
   if(posting)return;
   posting=true;
   Post(()=>{
    posting=false;
    if(!Visible||!initialized||inLine||Composing)return;
    inLine=true;
    try{
     bool select=positionChanged;positionChanged=false;
     if(select){if(views.Count==0||views.Any(v=>v.Handle==IntPtr.Zero))FindEditor();TrackTitle();}
     else if(editing!=null)PatchText(editing);
    }catch{editing=null;}finally{inLine=false;}
   });
  }
  bool stylePending,checkingStyle;
  int styleChanges;
  // One check per group of notifications. A body edit never reads the whole document.
  void ProbeBody(){
   if(stylePending||checkingStyle||editing!=null||building||stopped||!initialized)return;
   stylePending=true;
   Post(()=>{
    stylePending=false;
    if(!Visible||Composing||building||editing!=null||editRow!=null)return;
    var p=Current();
    if(p!=null&&IsHeading((int)p.OutlineLevel))CheckStyle();
   },85);
  }
  void CheckStyle(){
   if(checkingStyle||stopped)return;
   if(building){dirty=true;return;}
   checkingStyle=true;
   Post(()=>{
    try{
     if(Composing||!Visible||editRow!=null)return;
     if(building){dirty=true;return;}
     var p=Current();if(p==null)return;
     Word.Range r=p.Range;
     int pos=r.Start, level=(int)p.OutlineLevel;
     var old=At(pos);
     bool heading=IsHeading(level);
     if(old==null&&!heading){Schedule(false);return;}
     if(old!=null&&old.kind==0&&!old.pin&&old.level==level)return;
     string title=Clean(r.Text);
     if(heading&&title.Length==0)return;
     if(owner.Selection.End>r.End || (old!=null&&(old.kind!=0||old.pin||old.anchor.End>r.End)) ||
        IsSection(title)||WithinSection(Math.Max(0,pos-1))||r.Bookmarks.Count>0&&old!=null&&!heading){
      StartBuild(false);return;
     }
     var next=heading?ReadHeading(p,level):null;
     if(old!=null)rows.Remove(old);
     if(next!=null)rows.Insert(BeforeOrAt(pos)+1,next);
     // Only cached items participate in reparenting. No additional Word queries.
     var stack=new Stack<int>();
     for(int i=0;i<rows.Count;i++){
      var row=rows[i];
      while(stack.Count>0&&rows[stack.Peek()].level>=row.level)stack.Pop();
      row.parent=stack.Count==0?-1:stack.Peek();
      stack.Push(i);
     }
     editing=next;styleChanges++;edits++;Remember(p);Render();Follow();
    }catch{Schedule(false);}finally{checkingStyle=false;}
   });
  }

  void TrackTitle(){
   var p=Current();Item next=null;
   if(p!=null){
    var range=p.Range;int start=range.Start;
    next=At(start);
    if(next==null){
     int i=BeforeOrAt(start)+1;
     if(i<rows.Count&&rows[i].anchor.Start<range.End)next=rows[i];
    }
   }
   var previous=editing;
   if(previous!=null&&previous!=next){
    PatchText(previous);
    if(previous.title.Length==0){structureChange=true;Schedule(false);}
   }
   editing=next;
   if(next!=null)PatchText(next);else ProbeBody();
  }
  void PatchText(Item entry){
   if(entry==null||entry.anchor==null)return;
   signals++;
   var watch=Stopwatch.StartNew();
   // Keep the paragraph mark in the range so edits at either end still belong to this line.
   var paragraph=entry.anchor.Paragraphs.First;
   Word.Range r=paragraph.Range;
   if(r.Start!=entry.anchor.Start&&entry.anchor.End<=entry.anchor.Start){Schedule(false);return;}
   string text=Clean(r.Text);

   if(entry.anchor.End>r.End||entry.anchor.End<=entry.anchor.Start){Schedule(false);return;}
   int level=(int)paragraph.OutlineLevel;
   if((entry.kind==0&&!entry.pin)?level!=entry.level:IsHeading(level)){CheckStyle();return;}
   if(text==entry.title)return;
   if(entry.kind==0&&!entry.pin&&IsSection(entry.title)!=IsSection(text))structureChange=true;
   if(entry.kind!=0&&NumberLabel.IsMatch(entry.title)&&KindOf(entry.title)!=KindOf(text))structureChange=true;
   var prefix=entry.name.Substring(0,entry.name.Length-entry.title.Length);
   entry.anchor=r;entry.title=text;entry.name=prefix+text;
   live++;edits++;renames++;UpdateLabel(entry);
   lineMs=watch.ElapsedMilliseconds;
   if(structureChange)Schedule(false);
  }

  internal string Report(){return rows.Count+"|"+scans+"|"+elapsed+"|"+status.Text+"|indexes="+indexes+"|edits="+edits+"|probes="+probes+"|renames="+renames+"|digits="+rows.Count(x=>x.kind==1)+"|letters="+rows.Count(x=>x.kind==2)+"|localMs="+lastLocal+"|patches="+patches+"|jobs="+jobs+"|building="+building+"|sliceMax="+maxSlice+"|sources="+views.Count+"|live="+live+"|lineMs="+lineMs+"|signals="+signals+"|style="+styleChanges+"|gap="+gap+"|values="+values;}
  internal void Detach(){StopPending();owner=null;lastSpot=null;lastItem=null;rows.Clear();tree.Nodes.Clear();}
  protected override void Dispose(bool disposing){if(disposing){StopPending();owner=null;lastSpot=null;lastItem=null;rows.Clear();}base.Dispose(disposing);}
  int notifiedStart=-1,notifiedEnd=-1,notifiedStory=-1;
  int ticket,life,patches,jobs;
  bool building,dirty,manualNext,stopped,urgent;
  int priorPos=-1,queuedPos=-1;
  long lastLocal,maxSlice;
  DateTime quietUntil=DateTime.MinValue;
  // Delay is one-shot and issued only in response to an actual Word event.
  void Post(Action action,int delay=0){
   if(stopped||!IsHandleCreated||IsDisposed)return;
   if(delay>0){Task.Delay(delay).ContinueWith(_=>Post(action),TaskScheduler.Default);return;}
   try{BeginInvoke(new Action(()=>{
    if(stopped||owner==null||IsDisposed)return;
    try{action();}catch{building=false;status.Text="暂未更新，可点强制刷新";}
   }));}catch(InvalidOperationException){}
  }
  void StopPending(){stopped=true;DisconnectEditor();ticket++;life++;if(activeWork!=null){try{activeWork.Dispose();}catch{}activeWork=null;}}
  internal void SelectionMoved(Word.Selection sel){
   if(stopped)return;
   int first=sel.Start,last=sel.End,story=(int)sel.StoryType;
   if(first==notifiedStart&&last==notifiedEnd&&story==notifiedStory){RequestLine(true);return;}
   if(story==(int)Word.WdStoryType.wdMainTextStory){
    if(last!=first)queuedPos=first;
    if(notifiedStory==story&&(notifiedStart!=notifiedEnd||Math.Abs(first-notifiedStart)>3))priorPos=notifiedStart;
   }
   notifiedStart=first;notifiedEnd=last;notifiedStory=story;
   RequestLine(true);
   quietUntil=DateTime.UtcNow.AddMilliseconds(190);
   Schedule(false);
  }
  internal void Schedule(bool force){
   if(stopped||owner==null||IsDisposed||!IsHandleCreated)return;
   if(building){dirty=true;manualNext|=force;return;}
   urgent|=force;
   int current=++ticket;
   Post(()=>{
    if(current!=ticket||(!Visible&&initialized)||Composing)return;
    bool full=urgent;urgent=false;
    if(!initialized||full)StartBuild(full);else LocalChange();
   },urgent||!initialized?0:210);
  }
  internal string Stats(){
   return String.Join(";",rows.Where(r=>r.kind>0).GroupBy(r=>r.parent).Select(g=>g.Key+":"+g.Count()+"/"+g.First().level));
  }
  static string Clean(string raw){return(raw??"").Replace("\r"," ").Replace("\a","").Replace("\v"," ").Replace("\t"," ").Trim();}
  static void Drop(object value){if(value!=null&&Marshal.IsComObject(value))Marshal.ReleaseComObject(value);}
  // Extra pins use 大纲_1_名称 … 大纲_9_名称. Keep earlier report labels as well.
  static IEnumerable<int> IncludePins(Word.Document doc,List<Item> list){
   Word.Bookmarks marks=doc.Bookmarks;
   foreach(Word.Bookmark pin in marks){
    yield return 0;
    try{
     string name=pin.Name;if(!name.StartsWith("大纲",StringComparison.Ordinal))continue;
     var parts=name.Split('_');if(parts.Length<3)continue;
     int level=0;
     if(parts[0]=="大纲"){if(!int.TryParse(parts[1],out level)||level<1||level>9)continue;}
     else if(parts[1]=="计划表")level=2;
     else if(parts[1]=="成果")level=3;
     else if(parts[1]=="文末")level=1;
     else continue;
     Word.Range pos=pin.Range;
     if(pos.Start==pos.End)continue;
     Word.Range r=pos.Paragraphs.First.Range;
     int at=r.Start;
     if(list.Any(x=>x.pos==at))continue;
     string title=Clean(r.Text);if(title=="")continue;
     list.Add(new Item{pin=true,anchor=r,level=level,pos=at,title=title,name=(parts[1]=="文末"?"文末":"")+title});
    }catch{}finally{Drop(pin);}
   }
   list.Sort((a,b)=>a.pos.CompareTo(b.pos));
  }
  Word.Range lastSpot;
  Item lastItem;
  bool initialized=false;
  int indexes=0, edits=0, probes=0, renames=0;
  string note="";
  static bool IsHeading(int level){return level>=1 && level<=9;}
  static Item ReadHeading(Word.Paragraph paragraph,int level){
   if(!IsHeading(level))return null;
   var r=paragraph.Range;
   string title=Clean(r.Text);
   if(title.Length==0)return null;
   string prefix="";
   try{prefix=Clean(r.ListFormat.ListString);}catch{}
   if(prefix!=""&&!prefix.EndsWith("、")&&!prefix.EndsWith("）"))prefix+=" ";
   return new Item{title=title,name=prefix+title,level=level,anchor=r,pos=r.Start};
  }
  static int NativeCount(Word.Document doc){
   object d=doc;
   var refs=d.GetType().InvokeMember("GetCrossReferenceItems",BindingFlags.InvokeMethod,null,d,new object[]{1}) as Array;
   return refs==null?0:refs.Length;
  }
  // All Word objects stay on the Office window thread. The worker gets only scalar snapshots.
  sealed class LabelInfo {
   public int id,pos,level,parent,kind,scope; public string title,name;
  }
  static bool IsSection(string text){
   var s=Regex.Replace(text,@"[\s　]+","").TrimEnd('：',':','。');
   return Regex.IsMatch(s,@"^(?:(?:第?[零一二三四五六七八九十百0-9]+[章节、.．]?|\d+(?:[.．]\d+)+[、.．]?)+)?(?:主要研究内容|研究内容|实施方案|具体实施方案)$");
  }
  static readonly Regex NumberLabel=new Regex(@"^[（(]\s*([0-9０-９]+|[a-zA-Zａ-ｚＡ-Ｚ])\s*[）)]",RegexOptions.CultureInvariant);
  static int KindOf(string label){
   Match m=NumberLabel.Match(label);
   if(!m.Success)return 0;
   return Char.IsDigit(m.Groups[1].Value[0])?1:2;
  }
  // kind -1 denotes a numbered-paragraph candidate. Only the two target sections supply candidates.
  static List<LabelInfo> Analyze(LabelInfo[] data){
   var output=new List<LabelInfo>();
   var ancestors=new Stack<int>();
   int group=-1;
   foreach(var x in data.OrderBy(a=>a.pos).ThenByDescending(a=>a.kind)){
    if(output.Count!=0&&output[output.Count-1].pos==x.pos)continue;
    if(x.kind<0){
     x.kind=KindOf(x.name);if(x.kind==0)continue;
     if(x.kind==1)group=x.scope;
     if(x.kind==2&&group!=x.scope)continue;
     x.level+=x.kind;
    }else group=-1;
    while(ancestors.Count>0&&output[ancestors.Peek()].level>=x.level)ancestors.Pop();
    x.parent=ancestors.Count==0?-1:ancestors.Peek();
    ancestors.Push(output.Count);output.Add(x);
   }
   return output;
  }
  static string NumberedName(Word.Range range,string title){
   if(NumberLabel.IsMatch(title))return title;
   string label=Clean(range.ListFormat.ListString);
   if(!label.StartsWith("（")&&!label.StartsWith("("))return null;
   return label+title;
  }
  IEnumerable<int> Collect(Word.Document doc,bool manual,List<Item> list){
   if(manual){
    scans++;
    foreach(Word.Paragraph p in doc.Content.Paragraphs){
     try{var x=ReadHeading(p,(int)p.OutlineLevel);if(x!=null)list.Add(x);}finally{Drop(p);}
     yield return 0;
    }
   }else{
    indexes++;int total=NativeCount(doc),prev=-1;
    for(int i=1;i<=total;i++){
     var target=doc.GoTo(Word.WdGoToItem.wdGoToHeading,Word.WdGoToDirection.wdGoToAbsolute,i);
     if(target==null||target.Start<=prev){note="部分标题未定位，请强制刷新";break;}
     prev=target.Start;
     var p=target.Paragraphs.First;
     try{var x=ReadHeading(p,(int)p.OutlineLevel);if(x!=null)list.Add(x);}finally{Drop(p);}
     yield return 0;
    }
   }
   foreach(int step in IncludePins(doc,list))yield return step;
   var outline=list.ToArray();
   for(int j=0;j<outline.Length;j++){
    var section=outline[j];
    if(section.pin||!IsSection(section.title))continue;
    int a=section.anchor.End;
    int b=(j+1<outline.Length)?outline[j+1].anchor.Start:doc.Content.End;
    if(b<=a)continue;
    var area=doc.Range(a,b);
    foreach(Word.Paragraph p in area.Paragraphs){
     try{
      var r=p.Range;
      int at=r.Start;
      if(at>=a&&at<b&&!IsHeading((int)p.OutlineLevel)){
       string title=Clean(r.Text);
       if(title.Length>0){
        string name=NumberedName(r,title);
        if(name!=null)list.Add(new Item{anchor=r,level=section.level,pos=at,title=title,name=name,scope=j+1,kind=-1});
       }
      }
     }finally{Drop(p);}
     yield return 0;
    }
   }
  }
  IEnumerator<int> activeWork;
  void StartBuild(bool manual){
   if(building){manualNext|=manual;dirty=true;return;}
   ticket++;building=true;dirty=false;note="";maxSlice=0;
   int generation=++life;
   var watch=Stopwatch.StartNew();
   var list=new List<Item>();
   status.Text=manual?"正在逐段检查…":"正在更新导航…";
   activeWork=Collect(owner.Document,manual,list).GetEnumerator();
   Post(()=>Slice(generation,list,watch));
  }
  void Slice(int version,List<Item> list,Stopwatch watch){
   if(version!=life||!building)return;
   int pause=(int)(quietUntil-DateTime.UtcNow).TotalMilliseconds;
   if(pause>0){Post(()=>Slice(version,list,watch),pause+1);return;}
   var budget=Stopwatch.StartNew();bool more;
   do {more=activeWork.MoveNext();}while(more&&budget.ElapsedMilliseconds<9);
   maxSlice=Math.Max(maxSlice,budget.ElapsedMilliseconds);
   if(more){Post(()=>Slice(version,list,watch),1);return;}
   activeWork.Dispose();activeWork=null;
   var snapshot=list.Select((x,i)=>new LabelInfo{id=i,pos=x.pos,kind=x.kind,scope=x.scope,level=x.level,title=x.title,name=x.name}).ToArray();
   jobs++;
   Task.Run(()=>Analyze(snapshot)).ContinueWith(result=>{
    var error=result.Exception;
    Post(()=>{
     if(version!=life)return;
     if(error!=null){building=false;status.Text="未能生成大纲，请强制刷新";return;}
     Publish(list,result.Result,watch);
    });
   },TaskScheduler.Default);
  }
  void Publish(List<Item> list,List<LabelInfo> data,Stopwatch watch){
   var previous=new Dictionary<string,bool>();
   foreach(var old in rows)previous[old.level+"#"+old.title]=old.expanded;
   var updated=new List<Item>();
   foreach(var info in data){
    Item x=list[info.id];x.parent=info.parent;x.level=info.level;x.kind=info.kind;
    bool state;
    x.expanded=previous.TryGetValue(x.level+"#"+x.title,out state)?state:x.level<depth;
    updated.Add(x);
   }
   editing=null;structureChange=false;rows=updated;initialized=true;building=false;lastItem=null;lastSpot=null;
   Render();Follow();Remember(Current());RequestLine(true);
   elapsed=watch.ElapsedMilliseconds;
   if(note!="")status.Text=note;
   if(dirty||manualNext){bool full=manualNext;manualNext=false;dirty=false;Schedule(full);}
  }
  int BeforeOrAt(int at){
   int lo=0,hi=rows.Count;
   while(lo<hi){int mid=(lo+hi)/2;if(rows[mid].anchor.Start<=at)lo=mid+1;else hi=mid;}
   return lo-1;
  }
  Item At(int pos){
   int i=BeforeOrAt(pos);
   return i>=0&&rows[i].anchor.Start==pos?rows[i]:null;
  }
  Word.Paragraph Current(){
   var sel=owner.Selection;
   if(sel.StoryType!=Word.WdStoryType.wdMainTextStory)return null;
   int at=sel.Start;return owner.Document.Range(at,at).Paragraphs.First;
  }
  void Remember(Word.Paragraph p){
   if(p==null){lastSpot=null;lastItem=null;return;}
   int pos=p.Range.Start;lastSpot=owner.Document.Range(pos,pos);lastItem=At(pos);
  }
  bool WithinSection(int pos){
   int i=BeforeOrAt(pos);
   if(i<0)return false;
   return rows[i].kind>0||(!rows[i].pin&&IsSection(rows[i].title));
  }
  bool CompareLocal(Word.Paragraph p,Item prior){
   if(p==null)return false;
   probes++;
   Word.Range r=p.Range;int pos=r.Start;
   int level=(int)p.OutlineLevel;
   Item old=At(pos);
   if(old==null){
    if(prior!=null&&prior.anchor.Start>=pos&&prior.anchor.Start<r.End)old=prior;
    else{
     int next=BeforeOrAt(pos)+1;
     if(next<rows.Count&&rows[next].anchor.Start<r.End)old=rows[next];
    }
   }
   if(prior!=null&&prior!=old&&!prior.pin)return true;
   bool heading=IsHeading(level);
   if(old==null){
    if(heading)return Clean(r.Text)!="";
    if(!WithinSection(pos))return false;
    string t=Clean(r.Text);
    if(t==""||t.Length>180)return false;
    var candidate=NumberedName(r,t);
    return candidate!=null&&KindOf(candidate)>0;
   }
   if(old.kind==0&&!old.pin&&(!heading||level!=old.level))return true;
   if((old.pin||old.kind>0)&&heading)return true;
   string title=Clean(r.Text);
   if(title==""&&old==editing){return false;}
   if(title=="")return true;
   if(title==old.title){old.anchor=r;return false;}
   if(old.kind==0&&!old.pin&&IsSection(old.title)!=IsSection(title))return true;
   if(old.kind!=0&&NumberLabel.IsMatch(old.title)&&KindOf(title)!=old.kind)return true;
   string prefix=old.name.Substring(0,old.name.Length-old.title.Length);
   old.anchor=r;old.title=title;old.name=prefix+title;
   renames++;edits++;
   UpdateLabel(old);
   return false;
  }
  void LocalChange(){
   var watch=Stopwatch.StartNew();
   int a=queuedPos,b=priorPos;queuedPos=priorPos=-1;
   var now=Current();
   var seen=new HashSet<int>();bool changed=false;
   if(lastSpot!=null){
    var p=lastSpot.Paragraphs.First;seen.Add(p.Range.Start);
    changed=CompareLocal(p,lastItem);
   }
   if(!changed&&now!=null&&seen.Add(now.Range.Start))changed=CompareLocal(now,null);
   if(!changed)foreach(int at in new[]{a,b}){
    if(at<0||seen.Contains(at))continue;
    Word.Paragraph p;
    try{p=owner.Document.Range(at,at).Paragraphs.First;}catch{continue;}
    if(seen.Add(p.Range.Start)&&CompareLocal(p,null)){changed=true;break;}
   }
   if(changed||structureChange){structureChange=false;edits++;StartBuild(false);}
   else{Remember(now);Follow();}
   lastLocal=watch.ElapsedMilliseconds;
  }
  void SetDepth(int value){depth=value;foreach(var r in rows)r.expanded=r.level<value;query.Clear();Render();if(tree.Nodes.Count!=0)tree.TopNode=tree.Nodes[0];}
  void Render(){
   if(editRow!=null)CloseEdit(false);
   string q=query.Text.Trim();
   string first=tree.TopNode==null?"":tree.TopNode.Text;
   tree.BeginUpdate();drawing=true;
   try{
    tree.Nodes.Clear();var nodes=new TreeNode[rows.Count];int shown=0;TreeNode top=null;
    for(int i=0;i<rows.Count;i++){
     var row=rows[i];row.node=null;if(q!=""&&row.name.IndexOf(q,StringComparison.CurrentCultureIgnoreCase)<0)continue;
     string visible=Display(row);var node=new TreeNode(visible){Tag=row,ToolTipText=visible};
     if(row.level==1){node.ForeColor=accent;}
     if(row.name==first)top=node;
     nodes[i]=node;row.node=node;shown++;
     if(q==""&&row.parent>=0)nodes[row.parent].Nodes.Add(node);else tree.Nodes.Add(node);
    }
    if(q=="")for(int i=rows.Count-1;i>=0;i--){if(rows[i].expanded)nodes[i].Expand();}
    if(top!=null&&top.IsVisible)tree.TopNode=top;
    status.Text=rows.Count==0?"请给章节应用标题样式":q==""?shown+" 项   ·   含表格内标题":shown+" 个匹配结果";
   }finally{drawing=false;tree.EndUpdate();}
  }
  void Follow(){
   if(editRow!=null||query.TextLength>0||tree.Focused||owner==null||rows.Count==0)return;
   Word.Selection selection=owner.Selection;if(selection.StoryType!=Word.WdStoryType.wdMainTextStory)return;
   int lo=BeforeOrAt(selection.Start)+1;
   if(lo==0)return;
   int ix=lo-1;
   while(rows[ix].parent>=0){int p=rows[ix].parent;if(!rows[p].expanded)lo=p+1;ix=p;}
   Item sel=rows[lo-1];
   if(tree.SelectedNode!=null&&tree.SelectedNode.Tag==sel)return;
   TreeNode n=sel.node;if(n!=null)tree.SelectedNode=n;
  }
  [StructLayout(LayoutKind.Sequential)]
  struct Box{public int left,top,right,bottom;}
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h,out Box box);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  int gap=-1;
  int Distance(Word.Range part){
   int x,y,w,h;
   owner.GetPoint(out x,out y,out w,out h,part);
   int best=-1;
   foreach(var v in views){
    Box b;
    if(v.Handle!=IntPtr.Zero&&IsWindowVisible(v.Handle)&&GetWindowRect(v.Handle,out b)
      &&x>=b.left-2&&x<b.right&&y>=b.top-2&&y<b.bottom)best=Math.Max(best,b.top);
   }
   return best<0?-1:y-best;
  }
  void AlignToTop(Word.Range line){
   gap=-1;
   var part=line.Duplicate;
   part.End=Math.Min(part.End,part.Start+1);
   owner.ScrollIntoView(part,true);
   try{
    gap=Distance(part);
    if(gap<=24)return;
    owner.SmallScroll(1);
    int now;
    try{now=Distance(part);}catch{owner.SmallScroll(0,1);return;}
    int step=gap-now;
    if(now<3){owner.SmallScroll(0,1);return;}
    gap=now;
    if(step<=0)return;
    int extra=Math.Min(100,(gap-5)/step);
    if(extra<=0)return;
    owner.SmallScroll(extra);
    int after;
    try{after=Distance(part);}catch{after=-1;}
    if(after<2){owner.SmallScroll(0,1);after=Distance(part);}
    gap=after;
   }catch{}
  }
  sealed class NavigationTree:TreeView{
   internal Action Rename,Jump,Scroll;
   internal Action<TreeNode> Navigate;
   TreeNode HitRow(IntPtr coords){
    int pt=unchecked((int)coords.ToInt64());
    var hit=HitTest((short)(pt&65535),(short)(pt>>16));
    return (hit.Location&TreeViewHitTestLocations.PlusMinus)==0?hit.Node:null;
   }
   protected override bool ProcessCmdKey(ref Message msg,Keys key){
    if(Focused){
     if(key==Keys.F2){Rename();return true;}
     if(key==Keys.Enter){Jump();return true;}
     if(key==Keys.Delete||key==Keys.Back||key==(Keys.Control|Keys.V)||key==(Keys.Control|Keys.X))return true;
    }
    return base.ProcessCmdKey(ref msg,key);
   }
   protected override void OnKeyDown(KeyEventArgs e){
    if(e.KeyData==Keys.F2||e.KeyData==Keys.Enter){
     e.SuppressKeyPress=true;
     if(e.KeyData==Keys.F2)Rename();else Jump();
     return;
    }
    base.OnKeyDown(e);
   }
   protected override void WndProc(ref Message m){
    if(m.Msg==0x201){
     var target=HitRow(m.LParam);
     base.WndProc(ref m);
     if(target!=null&&target.TreeView==this&&Navigate!=null)Navigate(target);
     return;
    }
    if((m.Msg==0x115||m.Msg==0x114||m.Msg==0x20A)&&Scroll!=null)Scroll();
    base.WndProc(ref m);
   }
  }
  sealed class TitleBox:TextBox{
   internal Action<bool> Finish;
   internal Action CompositionEnded;
   internal bool composing;
   protected override void WndProc(ref Message m){
    if(m.Msg==0x10D)composing=true;
    base.WndProc(ref m);
    if(m.Msg==0x10E||m.Msg==8){
     bool wasComposing=composing;composing=false;
     if(wasComposing&&CompositionEnded!=null)CompositionEnded();
    }
   }
   protected override bool ProcessCmdKey(ref Message m,Keys key){
    if(!composing&&(key==Keys.Enter||key==Keys.Escape)){
     Finish(key==Keys.Enter);return true;
    }
    return base.ProcessCmdKey(ref m,key);
   }
  }
  TitleBox editor;
  Item editRow;
  string editText,oldStatus;
  Word.Range editRange;
  bool exitPending;
  int editSession;
  void CommitExit(){
   if(editRow==null||!exitPending||editor.composing||editor.Capture)return;
   exitPending=false;
   FinishEdit(true);
  }
  void QueueExit(){
   int session=editSession;
   Post(()=>{if(editSession==session)CommitExit();});
  }
  void SetupEdit(){
   tree.LabelEdit=false;
   tree.Navigate=Go;tree.Rename=BeginEdit;tree.Jump=()=>Go(tree.SelectedNode);
   tree.Scroll=()=>{if(editRow!=null)CloseEdit(false);};
   editor=new TitleBox{Visible=false,Cursor=Cursors.IBeam,BorderStyle=BorderStyle.FixedSingle,
     Font=tree.Font,AccessibleName="编辑标题",ShortcutsEnabled=true};
   Controls.Add(editor);editor.Finish=FinishEdit;
   editor.MouseLeave+=(s,e)=>{
    if(editRow==null||!editor.Visible)return;
    exitPending=true;
    QueueExit();
   };
   editor.MouseCaptureChanged+=(s,e)=>{
    if(editRow==null||editor.Capture||!exitPending)return;
    if(editor.Bounds.Contains(PointToClient(Control.MousePosition)))exitPending=false;
    else QueueExit();
   };
   editor.CompositionEnded=()=>{if(exitPending)QueueExit();};
   editor.LostFocus+=(s,e)=>{
    if(editRow==null)return;
    int session=editSession;
    bool outside=!editor.Bounds.Contains(PointToClient(Control.MousePosition));
    if(outside&&(Control.MouseButtons!=MouseButtons.None))exitPending=true;
    Post(()=>{
     if(editSession!=session||editRow==null||editor.Focused)return;
     if(exitPending)CommitExit();else CloseEdit(false);
    });
   };
   tree.SizeChanged+=(s,e)=>{if(editRow!=null)CloseEdit(false);};
  }
  void BeginEdit(){
   var n=tree.SelectedNode;
   if(editRow!=null||n==null||owner==null||building)return;
   try{
    Word.Document d=owner.Document;
    if(d.ReadOnly||d.ProtectionType!=Word.WdProtectionType.wdNoProtection){
     status.Text="文档只读或受保护，未进入编辑";return;
    }
    var row=(Item)n.Tag;
    var r=row.anchor.Paragraphs.First.Range;
    if(row.anchor.Start!=r.Start||Clean(r.Text)!=row.title||row.anchor.End>r.End){
     status.Text="标题已变化，请先刷新";return;
    }
    string raw=r.Text??"";
    string text=raw.TrimEnd('\r','\a');
    if(text.IndexOfAny(new[]{'\r','\a','\v','\t','\n','\u0001','\u0013','\u0014','\u0015'})>=0
     ||r.Fields.Count>0||r.InlineShapes.Count>0||r.ContentControls.Count>0||r.Revisions.Count>0){
     status.Text="此标题包含特殊内容，请在 Word 中编辑";return;
    }
    r.End=r.Start+text.Length;
    if((r.Text??"")!=text){status.Text="标题范围不明确，请在 Word 中编辑";return;}
    n.EnsureVisible();
    Rectangle b=n.Bounds;
    int left=Math.Max(2,Math.Min(b.X,tree.ClientSize.Width/3));
    editor.SetBounds(tree.Left+left,tree.Top+Math.Max(0,b.Top-2),Math.Max(45,tree.ClientSize.Width-left-4),editor.PreferredHeight);
    editSession++;exitPending=false;editor.composing=false;
    oldStatus=status.Text;editText=text;editRange=r;editRow=row;
    editor.Text=text;editor.BringToFront();editor.Visible=true;editor.Select();editor.Focus();editor.SelectAll();
    status.Text="移出或 Enter 确认    ·    Esc 取消";
   }catch{CloseEdit(false);status.Text="未能打开编辑框，请检查文档";}
  }
  void CloseEdit(bool focus){
   if(editRow==null)return;
   editSession++;exitPending=false;
   editRow=null;editRange=null;editText=null;
   editor.Visible=false;editor.Clear();status.Text=oldStatus;
   if(focus&&Visible)tree.Focus();
  }
  void FinishEdit(bool save){
   if(editRow==null)return;
   bool keepFocus=editor.Focused;
   string val=editor.Text;
   if(!save||val==editText){CloseEdit(keepFocus);return;}
   if(String.IsNullOrWhiteSpace(val)||val.Any(c=>Char.IsControl(c))){
    status.Text="请输入非空单行标题，或按 Esc 取消";return;
   }
   var row=editRow;var r=editRange;string original=editText;
   try{
    var d=owner.Document;
    var p=row.anchor.Paragraphs.First.Range;
    if(d.ReadOnly||d.ProtectionType!=Word.WdProtectionType.wdNoProtection||
      !rows.Contains(row)||p.Start!=r.Start||r.End-r.Start!=original.Length||
      (p.Text??"").TrimEnd('\r','\a')!=original||p.Fields.Count!=0||p.Revisions.Count!=0){
     CloseEdit(keepFocus);status.Text="标题或权限已变化，未写入";return;
    }
    int from=0,tail=0;
    while(from<original.Length&&from<val.Length&&original[from]==val[from])from++;
    if(from>0&&Char.IsHighSurrogate(original[from-1]))from--;
    while(tail<original.Length-from&&tail<val.Length-from&&original[original.Length-tail-1]==val[val.Length-tail-1])tail++;
    if(tail>0&&Char.IsLowSurrogate(original[original.Length-tail]))tail--;
    int a=r.Start, b=r.End;
    var marks=new List<string>();
    foreach(Word.Bookmark m in r.Bookmarks){
     var mr=m.Range;
     if(mr.Start==a&&mr.End==b)marks.Add(m.Name);
     else if(mr.Start<b-tail&&mr.End>a+from){
      status.Text="标题含局部书签，请在 Word 中修改";return;
     }
    }
    var change=d.Range(a+from,b-tail);
    string replacement=val.Substring(from,val.Length-from-tail);
    CloseEdit(keepFocus);
    var undo=owner.Application.UndoRecord;
    undo.StartCustomRecord("大纲编辑标题");
    try{
     change.Text=replacement;
     foreach(string name in marks)d.Bookmarks.Add(name,d.Range(a,a+val.Length));
    }finally{undo.EndCustomRecord();}
    row.anchor=d.Range(a,a).Paragraphs.First.Range;
    PatchText(row);if(keepFocus)tree.Focus();
    status.Text="已同步至 Word    ·    F2 继续编辑";
   }catch{CloseEdit(keepFocus);status.Text="请在 Word 中核对标题，必要时撤销";Schedule(false);}
  }

  void Go(TreeNode node){
   if(node==null||owner==null)return;
   try{
    var row=(Item)node.Tag;var r=row.anchor.Duplicate;
    if(Clean(r.Text)!=row.title){
     var p=r.Paragraphs.First;
     if(CompareLocal(p,row)){StartBuild(false);status.Text="正在定位新标题，请稍后重选";return;}
     r=row.anchor.Duplicate;
    }
    tree.SelectedNode=node;
    tree.Focus();
    AlignToTop(r);
    tree.Focus();
    status.Text="仅导航    ·    F2 编辑标题";

   }catch{status.Text="无法定位，请强制刷新";}
  }
 }
}



