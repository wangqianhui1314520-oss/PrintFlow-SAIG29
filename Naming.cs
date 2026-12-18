using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using J=System.Collections.Generic.Dictionary<string,object>;
using P=System.IO.Path;

public partial class PrintFlow {
 static readonly string[] FieldKeys={"id","name","size","material","bleed","qty","project","date","version"};
 static readonly string[] FieldTitles={"物料编号","物料名称","成品尺寸","材质","出血","印刷数量","项目名称","日期","版本号"};
 static readonly string[] ModeTitles={"专业印刷","仅物料编号","简洁命名","自定义"};
 static readonly string[] Delims={"_","-"," ","·","+"};
 static readonly int[] ModeLengths={5,1,3};
 static readonly Regex Forbidden=new Regex(@"[\\/:*?""<>|\x00-\x1F\x7F-\x9F\u202A-\u202E\u2066-\u2069]+",RegexOptions.Compiled);
 static readonly Regex Reserved=new Regex(@"^(?:CON|AUX|PRN|NUL|COM[0-9¹²³]|LPT[0-9¹²³]|CONIN\$|CONOUT\$|CLOCK\$)\s*(?:\.|$)",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
 class Recipe {
    public int Mode=0,Split=0;
    public bool Sheet=false;
    public string Project="",Version="",Date=DateTime.Today.ToString("yyyyMMdd",CultureInfo.InvariantCulture);
    public List<int> Keys=new List<int>{0,1,2,3,4};
    public Recipe Clone(){var r=(Recipe)MemberwiseClone();r.Keys=new List<int>(Keys);return r;}
    public List<int> Sequence(){return Mode==3?new List<int>(Keys):Enumerable.Range(0,ModeLengths[Mode]).ToList();}
 }
 class Plan {
    public string Project="",Issue="",Notice="";
    public List<string> Names=new List<string>(),Notes=new List<string>();
    public HashSet<int> Bad=new HashSet<int>();
    public int SheetCount;
    public bool Ready{get{return Issue=="";}}
    public bool Confirm{get{return Notice!=""||Notes.Any(x=>x!="");}}
 }
 Recipe recipe=new Recipe();
 Button namingBtn;
 bool acceptedNames;
 string defaultProject="";
 static string ClipText(string s,int n){
    if(n<=0)return "";
    if(s.Length<=n)return s;
    if(Char.IsHighSurrogate(s[n-1]))n--;
    return s.Substring(0,n).TrimEnd(' ','.');
 }
 static string SafePart(string s){
    string v=Forbidden.Replace(s??"","-");
    v=Regex.Replace(v,@"\s+"," ").Trim(' ','.');
    return v.Normalize(NormalizationForm.FormC);
 }
 static string GuardName(string s){return Reserved.IsMatch(s)?"_"+s:s;}
 string GuessProject(){
    var projects=jobs.Select(j=>val(j,"project").Trim()).Where(t=>t!="").Distinct().Take(2).ToList();
    if(projects.Count==1)return projects[0];
    string title=P.GetFileNameWithoutExtension(book);
    title=Regex.Replace(title,@"[\s_\-]*(?:物料)?(?:印刷)?(?:物料)?(?:尺寸表|尺寸清单|物料表|物料清单|规格表|规格清单)$","").Trim();
    if(title==""||Regex.IsMatch(title,@"^\d{1,3}$")){
      title=P.GetFileName(folder.TrimEnd('\\','/'))??"";
      title=Regex.Replace(title,@"^\d{1,3}[_\- ]+","").Trim();
    }
    return title==""?"印刷项目":title;
 }
 static string DecimalPart(J j,string key){return num(j,key).ToString("0.#####",CultureInfo.InvariantCulture);}
 static string NameField(int key,J j,Recipe r,string project){
    switch(key){
     case 0:return val(j,"id");
     case 1:return val(j,"name");
     case 2:return DecimalPart(j,"w")+"x"+DecimalPart(j,"h")+"mm";
     case 3:return val(j,"material");
     case 4:return "出血"+DecimalPart(j,"bleed")+"mm";
     case 5:var q=val(j,"qty");return Regex.IsMatch(q,@"^\d+$")?q+"份":q;
     case 6:return project;
     case 7:return r.Date;
     case 8:return r.Version.Trim()==""?val(j,"version"):r.Version.Trim();
     default:return "";
    }
 }
 static string Filename(Recipe r,J j,string project,int maximum,out string note){
    var flags=new List<string>();
    string stem="",given=val(j,"given").Trim();
    if(r.Sheet&&given!=""){
       string raw=Regex.Replace(given,@"(?i)(?:\.pdf)+$","");
       stem=GuardName(SafePart(raw));
       if(stem!=raw)flags.Add("表内文件名已规范化");
       if(stem.Length>maximum){
          string ident=SafePart(val(j,"id"));
          if(ident!="" && !stem.StartsWith(ident,StringComparison.OrdinalIgnoreCase))stem=ident+"_"+stem;
          stem=ClipText(stem,maximum);flags.Add("已缩短，优先保留编号");
       }
    } else {
       List<int> keys=r.Sequence();
       var pieces=new Dictionary<int,string>();
       foreach(int key in keys){
          string raw=NameField(key,j,r,project);
          string clean=SafePart(raw);
          if(raw!=clean)flags.Add(FieldTitles[key]+"已规范化");
          if(clean!="")pieces[key]=clean;
       }
       Func<string> join=()=>String.Join(Delims[r.Split],keys.Where(k=>pieces.ContainsKey(k)).Select(k=>pieces[k]));
       stem=join();
       if(Reserved.IsMatch(stem))flags.Add("已避开系统保留名");
       if(GuardName(stem).Length>maximum){
          flags.Add("文件名过长，已缩短");
          foreach(int key in new[]{1,3,6,8,5}){
             int diff=GuardName(stem).Length-maximum;
             if(diff<=0)break;
             if(!pieces.ContainsKey(key))continue;
             string cut=ClipText(pieces[key],Math.Max(6,pieces[key].Length-diff));
             if(cut!="")pieces[key]=cut;
             stem=join();
          }
          foreach(int key in new[]{8,5,7,6,3,1,4,2}){
            if(GuardName(stem).Length<=maximum||pieces.Count<=1)break;
            pieces.Remove(key);stem=join();
          }
       }
       stem=GuardName(stem);
    }
    note=String.Join("；",flags.Distinct());
    return stem==""?"":stem+".pdf";
 }
 Plan Evaluate(Recipe r){
    var p=new Plan();
    p.Project=GuardName(ClipText(SafePart(r.Project),40));
    if(p.Project.Length>40)p.Project=ClipText(p.Project,40);
    if(p.Project==""){p.Issue="请填写项目名称，用于新建交付文件夹。";p.Project="印刷项目";}
    else if(r.Project!=p.Project)p.Notice="项目名已规范化为「"+p.Project+"」。";
    if(r.Mode==3&&r.Keys.Count==0)p.Issue="请至少选择一个命名字段。";
    var first=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
    int prefix=destination.TrimEnd('\\','/').Length+1+p.Project.Length+"_印刷交付_20261218_235959_999".Length+1+"01_印刷成品".Length+1;
    int limit=Math.Min(116,259-prefix-4);
    if(limit<24)p.Issue="导出路径太长，请缩短项目名称或重新导入并选择更短的导出目录。";
    for(int i=0;i<jobs.Count;i++){
       var j=jobs[i];string note;
       string name=Filename(r,j,p.Project,Math.Max(24,limit),out note);
       if(r.Sheet && val(j,"given").Trim()!="")p.SheetCount++;
       p.Names.Add(name);p.Notes.Add(note);
       string row=val(j,"row");int other;
       if(name==""||name.Length>limit+4){
          p.Bad.Add(i);
          if(p.Issue=="")p.Issue="第 "+row+" 行"+(name==""?"缺少可用字段，请加入物料编号或调整表格。":"文件名过长，请缩短名称或导出路径。");
       }else if(first.TryGetValue(name,out other)){
          p.Bad.Add(other);p.Bad.Add(i);
          if(p.Issue=="")p.Issue="第 "+val(jobs[other],"row")+"、"+row+" 行重名。请加入物料编号或检查表内文件名。";
       }else first.Add(name,i);
    }
    return p;
 }
 void UsePlan(Plan p){
   for(int i=0;i<jobs.Count;i++){jobs[i]["output"]=p.Names[i];jobs[i]["namingNote"]=p.Bad.Contains(i)?p.Issue:p.Notes[i];}
   namingBtn.ToolTip="文件命名  /  "+ModeTitles[recipe.Mode]+(recipe.Sheet?"  ·  优先表格":"")+"\n"+(p.Issue!=""?p.Issue:p.Project+"  ·  "+p.Names.Count+" 份 PDF");
 }
 void InitFilenames(){
   string oldDefault=defaultProject;defaultProject=GuessProject();
   if(recipe.Project==""||recipe.Project==oldDefault)recipe.Project=defaultProject;
   acceptedNames=false;UsePlan(Evaluate(recipe));
 }
 static string OutputName(J j){return val(j,"output")==""?"等待核对文件名":val(j,"output");}
 UIElement NameCard(J j){
    var grid=columns(-1,0);
    put(grid,T("导出文件名",12,M,true));
    var b=btn("文件命名",Naming,"\uE70F",B,A,null,12,4,26);
    b.IsEnabled=!busy&&valid;put(grid,b,1);
    var name=wrap(OutputName(j),N,13);name.ToolTip=name.Text;
    name.FontWeight=FontWeights.SemiBold;
    var s=stack(grid,gap(name,0,3),gap(T("来源   "+val(j,"file"),12,M),0,6));
    if(val(j,"namingNote")!="")s.Children.Add(gap(wrap(val(j,"namingNote"),O,12),0,5));
    return box(s,B,9,12,9);
 }
 static void Reorder(List<int> keys,int from,int to){
    if(from==to||!keys.Contains(from)||!keys.Contains(to))return;
    int target=keys.IndexOf(to);keys.Remove(from);keys.Insert(target,from);
 }
 void Naming(){
    if(busy||touring||!valid||jobs.Count==0)return;
    Recipe draft=recipe.Clone();
    int supplied=jobs.Count(j=>!String.IsNullOrWhiteSpace(val(j,"given")));
    var main=stack();
    var modes=columns(-1,-1,-1,-1);main.Children.Add(modes);
    var lineFields=columns(-1,167,156);
    var project=field(draft.Project);project.MaxLength=120;
    var version=field(draft.Version);version.MaxLength=60;
    version.ToolTip="可选。留空时读取尺寸表「版本号」列。";
    var sep=new ComboBox{ItemsSource=new[]{"下划线    _","短横线    -","空格","间隔号    ·","加号    +"},SelectedIndex=draft.Split,FontSize=13,Foreground=C(N),Padding=pad(8,5),VerticalContentAlignment=VerticalAlignment.Center,Height=35};
    put(lineFields,fieldLabel("项目名称  /  交付文件夹",project));
    put(lineFields,gap((FrameworkElement)fieldLabel("分隔符",sep),14),1);
    var versionBox=gap((FrameworkElement)fieldLabel("版本号  /  可选",version),14);put(lineFields,versionBox,2);
    main.Children.Add(gap(lineFields,0,16));
    var arrangement=stack();main.Children.Add(arrangement);
    var excel=new CheckBox{Content="优先使用表格「输出文件名」列"+(supplied>0?"（"+supplied+" 件有值，空白行按规则生成）":"（未填写）"),FontSize=12.5,Foreground=C(N),IsChecked=draft.Sheet&&supplied>0,IsEnabled=supplied>0,VerticalContentAlignment=VerticalAlignment.Center,Cursor=Cursors.Hand};
    excel.Visibility=supplied>0?Visibility.Visible:Visibility.Collapsed;
    main.Children.Add(gap(excel,0,2,0,12));
    var summary=columns(-1,0);var heading=put(summary,T("实时预览",14,N,true));
    var badge=put(summary,T("",12,G,true),1);
    main.Children.Add(gap(summary,0,2,0,8));
    var files=stack();
    var pane=scroll(files);pane.VerticalScrollBarVisibility=ScrollBarVisibility.Visible;
    main.Children.Add(box(pane,B,8,8,5,L));
    var folderName=T("",12,M);main.Children.Add(gap(folderName,0,8));
    var message=wrap("",O,12.5);main.Children.Add(gap(message,0,6));
    var controls=columns(0,-1,0,0);
    var apply=btn("应用规则",()=>{
        var p=Evaluate(draft);if(!p.Ready)return;
        recipe=draft.Clone();recipe.Project=p.Project;
        UsePlan(Evaluate(recipe));acceptedNames=true;
        ClosePanel();Preview();Inspect();
        status.Text="●   命名已应用     "+ModeTitles[recipe.Mode]+"   ·   "+p.Names.Count+" 份 PDF"+(p.SheetCount>0?"   ·   "+p.SheetCount+" 件使用表格名称":"");
    },"\uE73E",A,W,null,14,18,39);
    Action draw=null,preview=null;
    bool setting=false;
    preview=()=>{
      if(setting)return;
      draft.Sheet=excel.IsChecked==true;draft.Split=Math.Max(0,sep.SelectedIndex);
      draft.Project=project.Text;draft.Version=version.Text;
      var p=Evaluate(draft);
      apply.IsEnabled=p.Ready;apply.Opacity=p.Ready?1:.45;
      heading.Text="实时预览   /   "+jobs.Count+" 件";
      int cleaned=p.Notes.Count(a=>a!="");
      badge.Text=!p.Ready?"需调整":p.Confirm?"请核对规范化结果":"文件名无冲突";
      badge.Foreground=C(!p.Ready?RED:p.Confirm?O:G);
      message.Text=!p.Ready?p.Issue:p.Notice+(cleaned>0?cleaned+" 件名称已调整，请在预览中核对。":"");
      message.Visibility=message.Text==""?Visibility.Collapsed:Visibility.Visible;
      message.Foreground=C(!p.Ready?RED:O);
      folderName.Text="交付目录    "+p.Project+"_印刷交付_日期_时间   /   01_印刷成品";
      folderName.ToolTip=destination;
      files.Children.Clear();
      for(int i=0;i<jobs.Count;i++){
         var row=columns(68,-1,0);bool bad=p.Bad.Contains(i),changed=p.Notes[i]!="",bySheet=draft.Sheet&&val(jobs[i],"given").Trim()!="";
         put(row,T("第 "+val(jobs[i],"row")+" 行",12,M));
         var f=wrap(p.Names[i]==""?"未生成":p.Names[i],bad?RED:N,13);
         f.ToolTip=val(jobs[i],"file")+"  →  "+p.Names[i];put(row,f,1);
         var tip=put(row,gap(T(bad?"冲突":changed?"已调整":bySheet?"表格":"",12,bad?RED:changed?O:A,true),9),2);
         tip.ToolTip=bad?p.Issue:p.Notes[i];
         files.Children.Add(box(row,bad?"#FFF0EE":B,4,7,7));
         if(i<jobs.Count-1)files.Children.Add(bar());
      }
    };
    draw=()=>{
       modes.Children.Clear();arrangement.Children.Clear();
       for(int k=0;k<ModeTitles.Length;k++){
          int index=k;bool on=k==draft.Mode;
          var tab=btn(ModeTitles[k],()=>{
             if(index==3&&draft.Mode!=3)draft.Keys=draft.Sequence();
             draft.Mode=index;draw();
          },on?"\uE73E":"",on?LIGHT:W,on?A:N,on?A:L,13,5,40);
          tab.Tag="mode"+k;tab.ToolTip=new[]{"编号、名称、成品尺寸、材质和单边出血","仅保留物料编号","编号、名称和成品尺寸","选择字段并拖动排序"}[k];
          put(modes,gap(tab,k==0?0:5,0,k==3?0:5),k);
       }
       bool custom=draft.Mode==3;
       var seq=draft.Sequence();
       versionBox.Visibility=custom?Visibility.Visible:Visibility.Collapsed;
       lineFields.ColumnDefinitions[2].Width=gs(custom?156:0);
       version.IsEnabled=seq.Contains(8);
       sep.IsEnabled=custom||seq.Count>1;
       if(custom){
          var hint=columns(-1,0);
          put(hint,T("命名字段",13,N,true));
          put(hint,T("拖动调整顺序，点击移除或添加。空白项自动跳过。",12,M),1);
          arrangement.Children.Add(gap(hint,0,0,0,6));
          var active=new WrapPanel();var more=new WrapPanel();
          foreach(int k in seq.Concat(Enumerable.Range(0,FieldKeys.Length).Except(seq))){
             int key=k;bool included=seq.Contains(k);
             var choice=btn(FieldTitles[k],()=>{
                if(draft.Keys.Contains(key))draft.Keys.Remove(key);else draft.Keys.Add(key);draw();
             },included?"\uE73E":"\uE710",included?LIGHT:W,included?A:M,included?"#DAD7FF":L,12.5,9,31);
             choice.Tag="field"+key;
             if(included){
               choice.ToolTip="拖动排序  /  点击移除  /  Alt + 方向键移动";
               choice.AllowDrop=true;
               Point? down=null;
               choice.PreviewMouseLeftButtonDown+=(s,e)=>down=e.GetPosition(choice);
               choice.PreviewMouseLeftButtonUp+=(s,e)=>down=null;
               choice.PreviewMouseMove+=(s,e)=>{
                 if(down==null||e.LeftButton!=MouseButtonState.Pressed)return;
                 if((e.GetPosition(choice)-down.Value).Length<6)return;
                 down=null;choice.ReleaseMouseCapture();
                 DragDrop.DoDragDrop(choice,new DataObject("PrintFlow.NameField",key),DragDropEffects.Move);
               };
               choice.DragOver+=(s,e)=>{
                  if(!e.Data.GetDataPresent("PrintFlow.NameField"))return;
                  e.Effects=DragDropEffects.Move;e.Handled=true;choice.BorderBrush=C(A);
               };
               choice.DragLeave+=(s,e)=>choice.BorderBrush=C("#DAD7FF");
               choice.Drop+=(s,e)=>{
                  choice.BorderBrush=C("#DAD7FF");
                  if(!e.Data.GetDataPresent("PrintFlow.NameField"))return;
                  object dragged=e.Data.GetData("PrintFlow.NameField");if(!(dragged is int))return;
                  e.Handled=true;Reorder(draft.Keys,(int)dragged,key);draw();
               };
               choice.PreviewKeyDown+=(s,e)=>{
                  if((Keyboard.Modifiers&ModifierKeys.Alt)==0)return;
                  Key arrow=e.Key==Key.System?e.SystemKey:e.Key;
                  if(arrow!=Key.Left&&arrow!=Key.Right)return;
                  int ix=draft.Keys.IndexOf(key)+(arrow==Key.Left?-1:1);
                  if(ix<0||ix>=draft.Keys.Count)return;
                  e.Handled=true;Reorder(draft.Keys,key,draft.Keys[ix]);draw();
               };
             }else choice.ToolTip="添加此字段";
             (included?active:more).Children.Add(gap(choice,0,0,7,6));
          }
          if(active.Children.Count==0)active.Children.Add(gap(T("选择下方字段开始组合",12,O),0,5,0,10));
          arrangement.Children.Add(active);arrangement.Children.Add(gap(more,0,0,0,4));
       }else{
          var desc=String.Join("   +   ",seq.Select(k=>FieldTitles[k]));
          arrangement.Children.Add(gap(T(desc+"      .pdf",13,A,true),0,0,0,14));
       }
       pane.Height=Math.Max(64,Math.Min(207,root.ActualHeight-(custom?540:462)-(supplied>0?30:0)));
       preview();
    };
    put(controls,btn("恢复默认",()=>{
       setting=true;draft=new Recipe{Project=defaultProject};project.Text=defaultProject;version.Text="";sep.SelectedIndex=0;excel.IsChecked=false;setting=false;draw();
    },"\uE72C",W,M,null,13,4));
    put(controls,btn("取消",ClosePanel,"",W,M,L,13,16,39),2);put(controls,gap(apply,10),3);
    main.Children.Add(gap(controls,0,14));
    project.TextChanged+=(s,e)=>preview();version.TextChanged+=(s,e)=>preview();sep.SelectionChanged+=(s,e)=>preview();excel.Click+=(s,e)=>preview();
    draw();PanelDialog("文件命名",main,788);
 }
}
