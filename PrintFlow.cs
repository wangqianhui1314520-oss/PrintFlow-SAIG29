using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Media.Effects;
using System.Windows.Input;
using System.Windows.Threading;
using System.Windows.Markup;
using System.Web.Script.Serialization;
using System.Threading.Tasks;
using System.Text;
using System.Globalization;
using System.Windows.Shapes;
using Microsoft.Win32;
using P=System.IO.Path;
using F=System.Windows.Forms;
using J=System.Collections.Generic.Dictionary<string,object>;

public partial class PrintFlow : Window {
 const string N="#18233B", G="#078569", M="#65738A", L="#E0E5EE", A="#5145E5", LIGHT="#F1F1FF", W="#FFFFFF", RED="#C83E34", O="#AC5900", B="#F5F7FB";
 string home=AppDomain.CurrentDomain.BaseDirectory,cache,book="",folder="",destination="",last="",tmp="";
 bool busy,guide=false,showBad=false,valid=false;
 int selected,total,view,failed,warn;
 double zoom=1;
 List<J> jobs=new List<J>();
 Dictionary<string,Dictionary<string,string>> changes=new Dictionary<string,Dictionary<string,string>>();
 Grid root,top,center,pageHost,footer,body;
 Border popup,paper; StackPanel queue,detail;ScrollViewer queueScroll,sv,inspectScroll;
 TextBlock counter,status,stage,sub,zoomtext,loaded;
 Button export,filterBtn,importBtn,overview,helpBtn,layerBtn,refresh,editBtn;
 Button[] viewButtons=new Button[3];ProgressBar progress;
 JavaScriptSerializer serializer=new JavaScriptSerializer(){MaxJsonLength=8000000};
 Grid landing;
 Button clearTask,monitorBtn;
 string OutputRoot{get{return P.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),"PrintFlow输出");}}
 static bool IsSheet(string path){
  var ext=P.GetExtension(path).ToLowerInvariant();
  return !P.GetFileName(path).StartsWith("~$")&&(ext==".xlsx"||ext==".csv");
 }
 static bool LocalPath(string name){return !String.IsNullOrWhiteSpace(name)&&!name.StartsWith(@"\\")&&!name.StartsWith("//")&&P.IsPathRooted(name);}
 void Receive(string path){
  if(busy||touring)return;
  try{
   if(!LocalPath(path)){Problem("请使用本机上的尺寸表或文件夹。");return;}
   if(File.Exists(path)&&IsSheet(path)){Import(path);return;}
   if(Directory.Exists(path)){
    string[] sheets=Directory.EnumerateFiles(path).Where(IsSheet).Take(2).ToArray();
    if(sheets.Length==1){Import(sheets[0]);return;}
    var selectedSheet=PickSheet(path);
    if(selectedSheet!=null)Import(selectedSheet,path);
    return;
   }
  }catch(Exception){Problem("无法读取该位置，请确认本机文件夹的访问权限。");return;}
  Problem("请拖入 XLSX、CSV 尺寸表，或放有尺寸表的文件夹。");
 }
 string PickSheet(string start=null){
  var dlg=new OpenFileDialog{Title="选择尺寸表",Filter="尺寸表 (*.xlsx;*.csv)|*.xlsx;*.csv",CheckFileExists=true,Multiselect=false};
  if(!String.IsNullOrWhiteSpace(start)&&Directory.Exists(start))dlg.InitialDirectory=start;
  return dlg.ShowDialog(this)==true?dlg.FileName:null;
 }
 void LaunchSheet(){if(busy)return;var name=PickSheet(home);if(!String.IsNullOrEmpty(name))Receive(name);}
 void LaunchFolder(){
  if(busy)return;
  using(var dialog=new F.FolderBrowserDialog{Description="选择包含尺寸表和设计稿的文件夹",SelectedPath=home,ShowNewFolderButton=false}){
   if(dialog.ShowDialog()==F.DialogResult.OK)Receive(dialog.SelectedPath);
  }
 }
 void BuildLanding(){
  landing=put(root,new Grid{Background=C("#F6F8FC")},0,1);
  var area=stack();area.HorizontalAlignment=HorizontalAlignment.Center;area.VerticalAlignment=VerticalAlignment.Center;
  var icon=new Grid{Width=98,Height=76,HorizontalAlignment=HorizontalAlignment.Center};
  put(icon,new System.Windows.Shapes.Path{Fill=C("#C9C8FF"),Data=Geometry.Parse("M 8,17 Q 8,11 14,11 L 37,11 L 47,19 L 85,19 Q 91,19 91,25 L 91,62 L 8,62 Z")});
  put(icon,new System.Windows.Shapes.Path{Fill=C(W),Stroke=C("#8781EA"),StrokeThickness=1.5,Data=Geometry.Parse("M 25,5 L 60,5 L 74,19 L 74,53 L 25,53 Z M 60,6 L 60,19 L 73,19 M 35,21 L 51,21 M 35,29 L 63,29")});
  put(icon,new System.Windows.Shapes.Path{Fill=C(A),Data=Geometry.Parse("M 6,33 Q 6,30 10,30 L 90,30 Q 94,30 93,35 L 89,63 Q 88,68 82,68 L 16,68 Q 11,68 10,63 Z")});
  put(icon,new System.Windows.Shapes.Path{Stroke=C(W),StrokeThickness=3,Data=Geometry.Parse("M 50,58 L 50,40 M 42,48 L 50,40 L 58,48")});
  area.Children.Add(icon);
  var title=T("导入印刷任务",26,N,true);title.TextAlignment=TextAlignment.Center;
  area.Children.Add(gap(title,0,15,0,8));
  var instruction=T("将素材文件夹或尺寸表拖到这里",15,M);instruction.TextAlignment=TextAlignment.Center;
  area.Children.Add(instruction);
  var buttons=line(btn("选择尺寸表",LaunchSheet,"\uE8A5",A,W,null,14,21,43),gap(btn("选择文件夹",LaunchFolder,"\uE8B7",W,N,L,14,21,43),12));
  buttons.HorizontalAlignment=HorizontalAlignment.Center;area.Children.Add(gap(buttons,0,25,0,22));
  var formats=T("尺寸表  XLSX / CSV       ·       设计稿  PDF / PNG / JPG",12,M);
  formats.TextAlignment=TextAlignment.Center;area.Children.Add(formats);
  var panel=box(area,W,18,46,37,L);panel.Width=610;panel.HorizontalAlignment=HorizontalAlignment.Center;
  panel.Effect=shadow(.055,18);
  var tpl=btn("另存空白尺寸表",SaveTemplate,"\uE896","#F6F8FC",A,null,13,14,33);
  tpl.HorizontalAlignment=HorizontalAlignment.Center;
  var group=stack(panel,gap(tpl,0,15));
  group.VerticalAlignment=VerticalAlignment.Center;put(landing,group);
 }
 void Workspace(bool active){
  landing.Visibility=active?Visibility.Collapsed:Visibility.Visible;
  body.Visibility=active?Visibility.Visible:Visibility.Collapsed;
  foreach(Button b in new[]{monitorBtn,tourBtn,export,namingBtn})b.Visibility=active?Visibility.Visible:Visibility.Collapsed;
 }
 void Fresh(){
  if(busy||touring)return;
  if(changes.Count>0&&MessageBox.Show(this,"清空本次任务将舍弃临时参数调整。不会删除原稿、尺寸表或已导出的文件。继续吗？","清空任务",MessageBoxButton.YesNo,MessageBoxImage.Question,MessageBoxResult.No)!=MessageBoxResult.Yes)return;
  ClosePanel();StopNetwork();Keyboard.ClearFocus();
  book=folder=last=tmp="";destination=OutputRoot;recipe=new Recipe();defaultProject="";acceptedNames=false;
  selected=total=failed=warn=view=0;zoom=1;busy=guide=showBad=valid=coachOpen=false;
  jobs.Clear();changes.Clear();queue.Children.Clear();detail.Children.Clear();pageHost.Children.Clear();
  conversationItem=null;paper=null;asked="";question.Clear();counter.Text="0";
  stage.Text="";stage.ToolTip=null;progress.Value=0;progress.Visibility=Visibility.Collapsed;
  status.Text="●   等待导入     /     0 件物料";loaded.Text="印前处理与导出均在本机完成";loaded.Cursor=Cursors.Arrow;
  changeBusy(false);Workspace(false);CoachWidth();
 }

 static SolidColorBrush C(string color){var c=(SolidColorBrush)new BrushConverter().ConvertFromString(color);c.Freeze();return c;}
 static Thickness pad(double x,double y){return new Thickness(x,y,x,y);}
 static TextBlock T(string s,double size=13,string color=N,bool bold=false){
  var t=new TextBlock{Text=s,Foreground=C(color),FontSize=size,VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis,FontWeight=bold?FontWeights.Bold:FontWeights.Normal};
  return t;
 }
 static T1 gap<T1>(T1 el,double a,double b=0,double d=0,double e=0)where T1:FrameworkElement{el.Margin=new Thickness(a,b,d,e);return el;}
 static T1 put<T1>(Grid g,T1 el,int col=0,int row=0)where T1:UIElement{Grid.SetColumn(el,col);Grid.SetRow(el,row);g.Children.Add(el);return el;}
 static GridLength gs(double n){return n<0?new GridLength(-n,GridUnitType.Star):n==0?GridLength.Auto:new GridLength(n);}
 static Grid columns(params double[] args){var g=new Grid();foreach(var n in args)g.ColumnDefinitions.Add(new ColumnDefinition(){Width=gs(n)});return g;}
 static Grid rows(params double[] args){var g=new Grid();foreach(var n in args)g.RowDefinitions.Add(new RowDefinition(){Height=gs(n)});return g;}
 static StackPanel stack(params UIElement[] items){var s=new StackPanel();foreach(var i in items)s.Children.Add(i);return s;}
 static StackPanel line(params UIElement[] items){var s=stack(items);s.Orientation=Orientation.Horizontal;s.VerticalAlignment=VerticalAlignment.Center;return s;}
 static Border box(UIElement el,string bg=W,double radius=0,double x=0,double y=0,string border=null){return new Border{Child=el,Background=C(bg),CornerRadius=new CornerRadius(radius),Padding=pad(x,y),BorderThickness=new Thickness(border==null?0:1),BorderBrush=C(border??bg)};}
 static Border bar(){return new Border{Height=1,Background=C(L)};}
 static TextBlock glyph(string icon,string color=N,double size=15){var t=T(icon,size,color);t.FontFamily=new FontFamily("Segoe MDL2 Assets");t.FontWeight=FontWeights.Normal;return t;}
 static ControlTemplate cmdTemplate=(ControlTemplate)XamlReader.Parse(@"<ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='Button'><Border Name='b' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' Background='{TemplateBinding Background}' CornerRadius='7' Padding='{TemplateBinding Padding}'><ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/></Border><ControlTemplate.Triggers><Trigger Property='IsMouseOver' Value='True'><Setter TargetName='b' Property='Opacity' Value='0.80'/><Setter TargetName='b' Property='BorderBrush' Value='#9891F8'/></Trigger><Trigger Property='IsPressed' Value='True'><Setter TargetName='b' Property='Opacity' Value='0.60'/></Trigger><Trigger Property='IsEnabled' Value='False'><Setter TargetName='b' Property='Opacity' Value='0.4'/></Trigger></ControlTemplate.Triggers></ControlTemplate>");
 static Button btn(string s,Action action,string icon="",string bg=W,string fg=N,string bd=L,double size=13,double px=13,double height=36){
  var b=new Button{Template=cmdTemplate,Height=height,Cursor=Cursors.Hand,Background=C(bg),Foreground=C(fg),BorderBrush=C(bd??bg),BorderThickness=new Thickness(1),Padding=pad(px,0),FontSize=size,FontWeight=FontWeights.SemiBold};
  content(b,s,icon);b.Click+=(o,e)=>action();return b;
 }
 static void content(Button b,string s,string icon=""){
  if(icon==""){b.Content=s;return;}
  b.Content=line(gap(glyph(icon,b.Foreground.ToString(),b.FontSize+2),0,0,s.Length>0?7:0),T(s,b.FontSize,b.Foreground.ToString(),b.Background.ToString()==C(A).ToString()));
 }
 static Button ib(string icon,string tip,Action click,double width=31){
  var b=btn("",click,icon,W,M,null,13,0,30);b.Width=width;b.ToolTip=tip;return b;
 }
 static Border pill(string text,string color=G,string bg="#E7F8F1"){var p=box(T(text,12,color,true),bg,6,9,4);p.VerticalAlignment=VerticalAlignment.Center;return p;}
 static TextBlock wrap(string text,string color=M,double size=13){var t=T(text,size,color);t.TextWrapping=TextWrapping.Wrap;t.TextTrimming=TextTrimming.None;t.LineHeight=size*1.58;return t;}
 static string val(J j,string k){return j!=null&&j.ContainsKey(k)?Convert.ToString(j[k],CultureInfo.InvariantCulture):"";}
 static double num(J j,string k){double t;double.TryParse(val(j,k),NumberStyles.Float,CultureInfo.InvariantCulture,out t);return t;}
 static string[] strs(J j,string k){return ((System.Collections.IEnumerable)j[k]).Cast<object>().Select(o=>Convert.ToString(o,CultureInfo.InvariantCulture)).ToArray();}
 static string fmt(double n){return n.ToString("0.##",CultureInfo.InvariantCulture);}
 static string dim(J j){return fmt(num(j,"w"))+" × "+fmt(num(j,"h"))+" mm";}
 static string ppi(J j){return val(j,"ppi")==""?"纯矢量":fmt(num(j,"ppi"))+" PPI";}
 static bool err(J j){return strs(j,"errors").Length>0;}
 static bool warning(J j){return strs(j,"warnings").Length>0;}
 static string flag(J j){return err(j)?"需处理":warning(j)?"请核对":"已通过";}
 static string clr(J j){return err(j)?RED:warning(j)?O:G;}
 static string tint(J j){return err(j)?"#FFF1F0":warning(j)?"#FFF5E1":"#E3F7EF";}
 static BitmapImage png(string p,int max=0){
  BitmapImage bi=new BitmapImage();bi.BeginInit();bi.CacheOption=BitmapCacheOption.OnLoad;
  bi.CreateOptions=BitmapCreateOptions.None;
  if(max>0)bi.DecodePixelHeight=max;
  using(var f=File.OpenRead(p)){bi.StreamSource=f;bi.EndInit();}bi.Freeze();return bi;
 }
 static Image thumb(J item,int w=36,int h=42){
  var image=new Image{Width=w,Height=h,Stretch=Stretch.Uniform};
  if(File.Exists(val(item,"thumb")))image.Source=png(val(item,"thumb"),120);
  RenderOptions.SetBitmapScalingMode(image,BitmapScalingMode.HighQuality);return image;
 }
 static UIElement logo(){
  var panel=new Canvas{Height=36,Width=36};
  string[] paths={"M 4 22 L 18 29 32 22 32 26 18 33 4 26 Z","M 4 15 L 18 22 32 15 32 19 18 26 4 19 Z","M 3 11 L 18 3 33 11 18 19 Z"};
  for(int i=0;i<3;i++)panel.Children.Add(new System.Windows.Shapes.Path{Data=Geometry.Parse(paths[i]),Fill=C(new[]{"#A9A3FF","#8173FA",A}[i])});
  return panel;
 }
 static ScrollViewer scroll(UIElement el){return new ScrollViewer{Content=el,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,PanningMode=PanningMode.VerticalOnly};}
 static DropShadowEffect shadow(double opacity=.13,double blur=18){return new DropShadowEffect{Color=Color.FromRgb(38,45,81),Opacity=opacity,ShadowDepth=3,BlurRadius=blur,Direction=270};}
 void build(){
  root=rows(68,-1,34);
  root.Background=C(W);Content=root;
  top=put(root,columns(0,-1,0));
  top.Margin=pad(19,0);
  var brand=T("PrintFlow",22,N,true);brand.FontFamily=new FontFamily("Segoe UI");
  var hr=new Border{Height=20,Width=1,Background=C(L)};
  flashKey=FlashStore.Load(secretFile);remembered=flashEnabled;
  flashMode=btn("",Settings,"","#E7F8F1",G,null,12,9,32);RefreshMode();
  put(top,line(logo(),gap(brand,8,0,10),gap(T("印前助手",15,N,true),0,2,13),hr,gap(flashMode,12)));
  stage=put(top,gap(T("",12,M),16),1);
  importBtn=btn("导入任务",()=>Import(),"\uED25",W,N,L,13,15,38);
  tourBtn=btn("新手引导",StartTour,"\uE8F2",LIGHT,A,null,13,10,34);
  tourBtn.IsEnabled=false;
  helpBtn=btn("使用指南",()=>Help(),"\uE897",W,M,null,13,10);
  export=btn("开始预检",()=>Export(),"\uE896",A,W,null,14,18,40);
  namingBtn=btn("文件命名",Naming,"\uE70F",W,A,L,13,11,38);
  put(top,line(monitorBtn=btn("处理后台",Monitor,"\uE9D9",W,M,null,13,8),helpBtn,gap(tourBtn,5),gap(importBtn,8,0,8),gap(namingBtn,0,0,8),export),2);
  body=put(root,columns(255,-1,287),0,1);
  body.Background=C(L);
  var left=rows(67,-1,62);listPane=left;left.Background=C(W);put(body,gap(left,0,1,1));
  var head=columns(-1,0,0);
  counter=T("0",12,A,true);
  put(head,line(T("物料清单",16,N,true),gap(box(counter,LIGHT,6,7,2),9)));
  refresh=ib("\uE72C","重新读取尺寸表和设计稿，恢复表格参数",()=>{if(!busy){changes.Clear();Scan();}});put(head,refresh,1);
  filterBtn=put(head,ib("\uE71C","仅看错误或提示 / 显示全部",()=>{showBad=!showBad;Queue();}),2);
  put(left,gap(head,18,0,11));
  queue=new StackPanel();
  queueScroll=put(left,gap(scroll(queue),9,0,6),0,1);
  clearTask=btn("清空当前任务",Fresh,"\uE894",W,M,L,13,8,35);
  clearTask.ToolTip="仅清空工作台，不删除文件";put(left,gap(clearTask,15,0,15),0,2);
  center=put(body,gap(rows(57,-1,50),0,1,0),1);
  center.Background=C("#E9EEF5");
  var tools=columns(-1,0);
  tools.Background=C("#FAFBFD");
  var modes=line();string[] captions={"印刷稿","裁后效果","原稿"};
  for(int a=0;a<3;a++){
   int n=a;var bt=btn(captions[a],()=>{view=n;zoom=1;Preview();},"","#E9EDF4",M,null,13,13,31);
   viewButtons[n]=bt;modes.Children.Add(bt);
  }
  var modePanel=box(modes,"#E9EDF4",9,3,3);
  modePanel.VerticalAlignment=VerticalAlignment.Center;modePanel.HorizontalAlignment=HorizontalAlignment.Left;
  put(tools,gap(modePanel,16));
  layerBtn=put(tools,gap(btn("显示框线",()=>{guide=!guide;view=0;Preview();},"\uE7B3","#FAFBFD",M,null,12,10,32),0,0,12),1);
  put(center,tools);
  pageHost=new Grid{Background=Brushes.Transparent};
  pageHost.SizeChanged+=(s,e)=>ResizePage();
  sv=new ScrollViewer{Content=pageHost,HorizontalContentAlignment=HorizontalAlignment.Stretch,VerticalContentAlignment=VerticalAlignment.Stretch,HorizontalScrollBarVisibility=ScrollBarVisibility.Hidden,VerticalScrollBarVisibility=ScrollBarVisibility.Hidden,Cursor=Cursors.Hand,Focusable=false};
  var dots=new GeometryDrawing(C("#CED6E3"),null,new EllipseGeometry(new Point(2,2),.8,.8));
  sv.Background=new DrawingBrush(dots){TileMode=TileMode.Tile,Stretch=Stretch.None,ViewboxUnits=BrushMappingMode.Absolute,Viewbox=new Rect(0,0,18,18),ViewportUnits=BrushMappingMode.Absolute,Viewport=new Rect(0,0,18,18)};
  sv.SizeChanged+=(o,e)=>ResizePage();
  sv.PreviewMouseWheel+=(o,e)=>{e.Handled=true;Zoom(e.Delta>0?1.25:.8);};
  Point? start=null;double ox=0,oy=0;
  sv.PreviewMouseLeftButtonDown+=(o,e)=>{if(e.ClickCount==2){Zoom(0);return;}start=e.GetPosition(sv);ox=sv.HorizontalOffset;oy=sv.VerticalOffset;sv.CaptureMouse();};
  sv.MouseMove+=(o,e)=>{if(start.HasValue&&sv.IsMouseCaptured){var p=e.GetPosition(sv);sv.ScrollToHorizontalOffset(ox+start.Value.X-p.X);sv.ScrollToVerticalOffset(oy+start.Value.Y-p.Y);}};
  sv.MouseLeftButtonUp+=(o,e)=>{sv.ReleaseMouseCapture();start=null;};
  put(center,sv,0,1);
  var bottom=columns(-1,0);
  bottom.Background=C("#FAFBFD");
  sub=put(bottom,gap(T("",12,M),17,0,5));
  zoomtext=T("100%",12,N,true);zoomtext.TextAlignment=TextAlignment.Center;zoomtext.Width=52;
  put(bottom,gap(line(ib("\uE738","缩小",()=>Zoom(.8)),zoomtext,ib("\uE710","放大",()=>Zoom(1.25)),gap(ib("\uE9A6","适应窗口 · 双击画布",()=>Zoom(0)),5)),0,0,14),1);
  put(center,bottom,0,2);
  var right=rows(-1,0,58);inspector=right;QuestionDock(right);right.Background=C(W);put(body,gap(right,1,1),2);
  detail=new StackPanel();
  inspectScroll=put(right,scroll(gap(detail,19,0,19,10)));
  overview=btn("查看整批预检",()=>Review(false),"\uE9D5",LIGHT,A,null,13,10,38);
  put(right,gap(overview,16,0,16),0,2);
  footer=put(root,columns(-1,0,0),0,2);
  footer.Background=C("#1C2940");
  status=put(footer,gap(T("正在准备本地预览…",12,W),19,0,14));
  progress=put(footer,gap(new ProgressBar{Width=125,Height=4,Foreground=C("#8BE5CB"),Background=C("#394961"),BorderThickness=new Thickness(0)},0,0,18),1);
  loaded=put(footer,gap(T("PrintFlow    /    1.4",12,"#CDD6E7"),0,0,18),2);
  BuildLanding();
  popup=box(null,"#670C1830");popup.Visibility=Visibility.Collapsed;
  put(root,popup);Grid.SetRowSpan(popup,3);
  walkthrough=new Canvas{Background=Brushes.Transparent,Visibility=Visibility.Collapsed,ClipToBounds=true};
  KeyboardNavigation.SetTabNavigation(walkthrough,KeyboardNavigationMode.Cycle);
  put(root,walkthrough);Grid.SetRowSpan(walkthrough,3);
  popup.MouseLeftButtonDown+=(o,e)=>{if(e.OriginalSource==popup&&!busy)ClosePanel();};
 }
 double pw,ph;
 void ResizePage(){
  if(paper==null||pw<=0||ph<=0)return;
  double aw=Math.Max(60,sv.ActualWidth-56),ah=Math.Max(60,sv.ActualHeight-48);
  double s=Math.Min(aw/pw,ah/ph)*zoom;
  paper.Width=pw*s;paper.Height=ph*s;
  pageHost.Width=Math.Max(sv.ActualWidth,paper.Width+46);
  pageHost.Height=Math.Max(sv.ActualHeight,paper.Height+44);
 }
 void Zoom(double delta){
  var old=zoom;zoom=delta==0?1:Math.Max(.5,Math.Min(6,zoom*delta));
  zoomtext.Text=Math.Round(zoom*100)+"%";
  ResizePage();
  sv.UpdateLayout();
  sv.ScrollToHorizontalOffset(delta==0?0:((sv.HorizontalOffset+sv.ActualWidth/2)*zoom/old-sv.ActualWidth/2));
  sv.ScrollToVerticalOffset(delta==0?0:((sv.VerticalOffset+sv.ActualHeight/2)*zoom/old-sv.ActualHeight/2));
 }
 J cur{get{return selected<0||selected>=jobs.Count?null:jobs[selected];}}
 void Preview(){
  for(int n=0;n<3;n++){var b=viewButtons[n];b.Background=C(view==n?W:"#E9EDF4");b.BorderBrush=b.Background;b.Foreground=C(view==n?A:M);b.Effect=view==n?shadow(.10,4):null;}
  bool guides=guide&&view==0;
  layerBtn.Foreground=C(guides?A:M);content(layerBtn,guides?"隐藏框线":"显示框线","\uE7B3");
  zoomtext.Text=Math.Round(zoom*100)+"%";
  pageHost.Children.Clear();paper=null;
  var j=cur;
  if(j==null||val(j,"proof")==""){
   sub.Text=j==null?"载入文件后可预览":val(j,"file");
   var wait=stack(T(j==null?"正在准备物料…":"当前物料需要处理",17,N,true),gap(T(j==null?"在本机完成排版与预检":"请查看右侧的处理建议",13,M),0,9));
   wait.HorizontalAlignment=HorizontalAlignment.Center;wait.VerticalAlignment=VerticalAlignment.Center;put(pageHost,wait);return;
  }
  string path=val(j,view==2?"orig":"proof");
  BitmapSource bmp=png(path);
  double w=num(j,"w"),h=num(j,"h"),bl=num(j,"bleed"),d=bl+10,mw=w+2*d,mh=h+2*d;
  if(view==1){
   int x=(int)Math.Round(d/mw*bmp.PixelWidth),y=(int)Math.Round(d/mh*bmp.PixelHeight);
   bmp=new CroppedBitmap(bmp,new Int32Rect(x,y,bmp.PixelWidth-2*x,bmp.PixelHeight-2*y));
  }
  pw=bmp.PixelWidth;ph=bmp.PixelHeight;
  var im=new Image{Source=bmp,Stretch=Stretch.Fill};
  RenderOptions.SetBitmapScalingMode(im,BitmapScalingMode.HighQuality);
  var g=new Grid();put(g,im);
  if(guides){
   foreach(var off in new[]{10d,d}){
    bool trim=off==d;
    var mark=new Rectangle{Stroke=C(trim?"#11C1EC":"#FF4276"),StrokeThickness=1.5,StrokeDashArray=trim?new DoubleCollection{5,3}:null,IsHitTestVisible=false};
    g.SizeChanged+=(o,e)=>mark.Margin=pad(g.ActualWidth*off/mw,g.ActualHeight*off/mh);
    put(g,mark);
   }
  }
  paper=box(g);paper.Effect=shadow(.24,17);
  paper.VerticalAlignment=VerticalAlignment.Center;paper.HorizontalAlignment=HorizontalAlignment.Center;
  put(pageHost,paper);ResizePage();
  sv.ScrollToHorizontalOffset(0);sv.ScrollToVerticalOffset(0);
  sub.Text=guides?"粉色实线  出血框     /     蓝色虚线  成品框":(view==0?OutputName(j):view==1?"裁后   "+dim(j):"源文件    "+val(j,"file"));sub.ToolTip=sub.Text;
 }

 void Queue(){
  queue.Children.Clear();
  filterBtn.Background=C(showBad?LIGHT:W);
  counter.Text=jobs.Count.ToString();
  for(int i=0;i<jobs.Count;i++){
   int k=i;J j=jobs[i];if(showBad&&!err(j)&&!warning(j))continue;
   bool sel=k==selected;
   var g=columns(43,-1,20);put(g,thumb(j,33,39));
   var t=stack(T(val(j,"name"),13.5,sel?A:N,true),gap(T(val(j,"id")+(ActualWidth<1230?"":"   ·   "+fmt(num(j,"w"))+" × "+fmt(num(j,"h"))),11.5,M),0,3));
   t.VerticalAlignment=VerticalAlignment.Center;
   put(g,gap(t,6,0,3),1);
   var dot=box(glyph(err(j)?"\uE711":warning(j)?"\uE946":"\uE73E",W,10.5),clr(j),12);
   dot.Width=dot.Height=16;dot.Child.SetValue(FrameworkElement.HorizontalAlignmentProperty,HorizontalAlignment.Center);
   dot.ToolTip=flag(j);put(g,dot,2);
   var card=box(g,sel?LIGHT:W,8,6,0,sel?"#C6C1FC":W);
   card.Height=Math.Max(51,Math.Min(65,Math.Floor((body.ActualHeight-128)/Math.Max(1,Math.Min(10,jobs.Count)))-3));
   card.Cursor=Cursors.Hand;card.Margin=new Thickness(0,0,3,3);card.ToolTip=val(j,"file")+"    "+flag(j);
   card.MouseEnter+=(s,e)=>{if(!sel)card.Background=C(B);};
   card.MouseLeave+=(s,e)=>{if(!sel)card.Background=C(W);};
   card.MouseLeftButtonDown+=(s,e)=>Select(k);
   queue.Children.Add(card);
  }
  if(showBad&&queue.Children.Count==0)queue.Children.Add(gap(wrap("没有需要处理的物料。\n再次点筛选图标可显示全部。",G),12,17));
 }
 void Select(int index){
  if(index<0||index>=jobs.Count)return;
  selected=index;zoom=1;Queue();Preview();Inspect();inspectScroll.ScrollToHome();
 }
 Grid KV(string label,string value,string color=N){
  var g=columns(87,-1);g.MinHeight=29;
  put(g,T(label,12.5,M));var t=put(g,T(value,13,color,true),1);
  t.TextAlignment=TextAlignment.Right;t.ToolTip=value;return g;
 }
 // The assistant reads the same measured results as the inspector, never the artwork.
 bool coachOpen;
 Button coachLink,tourBtn;
 Grid promptDock;
 TextBox question;
 TextBlock answerText,liveEstimate;
 J conversationItem;
 string asked="";
 void CoachWidth(){
  body.ColumnDefinitions[2].Width=gs(coachOpen?(ActualWidth<1210?296:ActualWidth>1380?360:324):(ActualWidth<1210?255:ActualWidth>1380?304:280));
 }
 void ToggleCoach(bool open){
  if(!open&&pending!=null)StopNetwork();
  coachOpen=open;CoachWidth();Inspect();inspectScroll.ScrollToHome();
  if(!open)Keyboard.ClearFocus();
 }
 void QuestionDock(Grid right){
  promptDock=put(right,gap(rows(0,0),16,4,16),0,1);
  promptDock.Visibility=Visibility.Collapsed;
  put(promptDock,gap(T("问印前问题   ·   回车发送",12,M),0,2,0,6));
  var row=put(promptDock,columns(-1,0),0,1);
  question=put(row,field(""));
  question.MaxLength=160;question.Height=36;question.ToolTip="试试：需要多少像素？或者：为什么导出不了？";
  System.Windows.Automation.AutomationProperties.SetName(question,"向本机印前助手提问");
  var hint=put(row,gap(T("例如：要多少像素？",12,M),10,0,4));
  hint.IsHitTestVisible=false;
  question.TextChanged+=(s,e)=>hint.Visibility=question.Text.Length>0?Visibility.Collapsed:Visibility.Visible;
  question.KeyDown+=(s,e)=>{if(e.Key==Key.Enter){e.Handled=true;Ask(question.Text);}};
  put(row,gap(btn("提问",()=>Ask(question.Text),"",A,W,null,13,12),7),1);
 }
 Button flashMode;
 string flashKey="", lookupInfo="", suggested="", related="";
 bool remembered;
 string secretFile{get{return P.Combine(UserData,"assistant-v2.bin");}}
 bool flashEnabled{get{return FlashGateway.ValidKey(flashKey);}}
 System.Threading.CancellationTokenSource pending,testing;
 void StopNetwork(bool clear=true){
  var p=pending;pending=null;if(p!=null)p.Cancel();
  if(clear){lookupInfo="";suggested="";related="";}
 }
 void CancelSettings(){
  var t=testing;testing=null;if(t!=null)t.Cancel();
 }
 void RefreshMode(){
  if(flashMode==null)return;
  content(flashMode,flashEnabled?"DeepSeek  ·  已启用":"DeepSeek 设置","\uE713");
  flashMode.ToolTip=flashEnabled?"V4.1 Flash 辅助检索 · 点此管理密钥或切回离线":"当前为本地模式 · 点此连接 DeepSeek V4.1 Flash";
 }
 void Settings(){
  if(touring)return;
  CancelSettings();
  var entry=new PasswordBox{MaxLength=164,Height=40,Padding=pad(11,7),BorderBrush=C("#CBD4E2"),BorderThickness=new Thickness(1),VerticalContentAlignment=VerticalAlignment.Center,FontSize=14};
  System.Windows.Automation.AutomationProperties.SetName(entry,"DeepSeek API 密钥");
  var opt=new CheckBox{IsChecked=remembered,Content="用 Windows 加密保存在本机，供当前用户下次使用",Foreground=C(N),FontSize=12.5};
  var notice=wrap(flashEnabled?"已启用。留空可测试当前密钥，也可以输入新密钥替换它。":"当前使用本地知识库。请输入新密钥，再测试连接。",M,12.5);
  var info=columns(-1,0);put(info,T("DeepSeek V4.1 Flash",16,N,true));put(info,pill(flashEnabled?"已启用":"当前离线",flashEnabled?G:M,flashEnabled?"#E7F8F1":B),1);
  var boxInfo=box(stack(info,gap(T("api.deepseek.com    /    deepseek-flash",12,A),0,5),
    gap(wrap("联网仅用于提问时筛选知识主题。只发送固定标签，如 ppi、size；设计稿、尺寸表、实测值及提问原文不发送。",N,13),0,10)),LIGHT,10,14,13);
  var subHead=columns(-1,0);
  put(subHead,T("API 密钥",13,N,true));
  put(subHead,T(remembered?"仅当前 Windows 用户":"默认仅本次使用",12,M),1);
  var row=columns(0,-1,0);
  var disable=put(row,btn("清除并离线",()=>{
    CancelSettings();StopNetwork();flashKey="";remembered=false;RefreshMode();Inspect();
    if(FlashStore.Save(secretFile,""))ClosePanel();
    else Problem("已停止本次联网。未能清除本地密钥文件，请检查当前用户目录的写入权限。");
  },"",W,M,L,13,12,38));
  disable.IsEnabled= (flashEnabled||File.Exists(secretFile));
  var testButton=put(row,btn("测试并启用",()=>{},"",A,W,null,13,18,38),2);
  testButton.Click+=async (s,e)=>{
    if(testing!=null)return;
    string key=entry.Password.Trim();entry.Clear();
    if(key==""&&flashEnabled)key=flashKey;
    if(!FlashGateway.ValidKey(key)){
     notice.Foreground=C(RED);notice.Text="请核对密钥格式，不要包含空格、引号或末尾的反斜杠。";return;
    }
    bool save=opt.IsChecked==true;
    var request=new System.Threading.CancellationTokenSource();testing=request;
    entry.IsEnabled=opt.IsEnabled=testButton.IsEnabled=false;
    notice.Foreground=C(A);notice.Text="正在用固定测试主题核对模型和响应格式…";
    try{
     var result=await FlashGateway.AskAsync("需要多少像素？",key,request.Token);
     if(testing!=request||request.IsCancellationRequested)return;
     if(!String.IsNullOrEmpty(result.Error)||result.Topic!="ppi"){
      notice.Foreground=C(RED);notice.Text=(result.Error==""?"回复未通过测试":result.Error)+"。原有设置未改变。";return;
     }
     if(!FlashStore.Save(secretFile,save?key:"")){
      notice.Foreground=C(RED);notice.Text="连接正常，但本地保存或清除密钥失败。请核对当前用户的目录权限。";return;
     }
     StopNetwork();flashKey=key;remembered=save;RefreshMode();testing=null;
     ClosePanel();if(cur!=null&&valid)ToggleCoach(true);
     status.Text="●   已验证 DeepSeek V4.1 Flash    ·    提问时只发送固定主题标签";
    }finally{
     if(testing==request)testing=null;request.Dispose();
     entry.IsEnabled=opt.IsEnabled=testButton.IsEnabled=true;
    }
  };
  var pane=stack(boxInfo,gap(subHead,0,19,0,7),entry,gap(opt,0,12),gap(notice,0,10),
   gap(bar(),0,16,0,11),wrap("测试和联网提问会调用你的 API，按服务商标准计费。自动预检和 PDF 导出保持本地运行。连接失败时使用本机知识库。",M,12.5),
   gap(row,0,16));
  PanelDialog("AI 助手设置",pane,515);
 }
 void Knowledge(){
  if(busy||!valid||!coachOpen)return;
  string[] headings={"入门与尺寸表","尺寸、出血和裁切","清晰度、预览与交付","色彩与印刷工艺","整批检查与输出"};
  string[] sections={"guide import header units source name edit multipage","size bleed crop mirror native white mark material","ppi vector fonts preview qr transparency printscale pdfx","color proof spot diecut overprint fold duplex","audit batch fix export privacy"};
  var list=stack(gap(wrap("选一个问题，按当前物料的预检结果回答。此目录直接读取本机知识库，不发起网络请求。"),0,0,0,9));
  for(int i=0;i<sections.Length;i++){
   list.Children.Add(gap(T(headings[i],14,A,true),0,12,0,7));
   string[] topics=sections[i].Split(' ');
   for(int k=0;k<topics.Length;k+=2){
    var g=columns(-1,9,-1);
    for(int col=0;col<2&&k+col<topics.Length;col++){
     string topic=topics[k+col], example=PressCoach.ExampleFor(topic);
     put(g,btn(example,()=>{ClosePanel();AskLocal(example,topic);},"",B,N,L,12.5,4,33),col*2);
    }
    list.Children.Add(gap(g,0,0,0,7));
   }
  }
  PanelDialog("印前知识库   /   "+PressCoach.TopicNames().Length+" 个主题",list,634);
 }
 void AskLocal(string text,string topic){
  if(!coachOpen||cur==null||!valid||busy)return;
  StopNetwork();asked=text.Trim();suggested=topic;lookupInfo="本地知识库   ·   未联网";
  question.Clear();Inspect();inspectScroll.ScrollToHome();
 }
 async void Ask(string text){
  if(!coachOpen||cur==null||!valid||busy)return;
  if(System.Text.RegularExpressions.Regex.IsMatch(text,@"sk-[a-zA-Z0-9_-]{16,}")){
   question.Clear();Problem("密钥请填在顶部「DeepSeek 设置」内，不要放进问题。");return;
  }
  StopNetwork();asked=text.Trim();question.Clear();
  bool online=flashEnabled && asked.Length>0;
  if(online)lookupInfo="已显示本机答复，DeepSeek 正在检索…";
  else if(asked!="")lookupInfo="本地知识库   ·   未联网";
  Inspect();inspectScroll.ScrollToHome();
  if(!online)return;
  J job=cur;string q=asked;
  var request=new System.Threading.CancellationTokenSource();pending=request;
  try{
   var plan=await FlashGateway.AskAsync(q,flashKey,request.Token);
   if(request!=pending||request.IsCancellationRequested||!flashEnabled||cur!=job||asked!=q||!valid||!coachOpen)return;
   if(plan.Error!="")lookupInfo=plan.Error+"，已用本机知识库";
   else{
    suggested=plan.Topic;related=plan.Next;
    lookupInfo="DeepSeek 选题   ·   本机知识库与实测";
   }
   Inspect();
  }finally{if(pending==request)pending=null;request.Dispose();}
 }

 Button CoachBanner(J j){
  var head=columns(-1,0);
  put(head,T("AI 助手   ·   实时建议",12.5,A,true));
  put(head,T("提问  ›",12,A,true),1);
  var banner=btn("",()=>ToggleCoach(true),"",LIGHT,A,"#E1DFFF",13,11,Double.NaN);
  banner.HorizontalContentAlignment=HorizontalAlignment.Stretch;
  banner.Content=gap(stack(head,gap(wrap(PressCoach.Headline(j),N,12.5),0,4)),0,9,0,9);
  banner.ToolTip="查看本机诊断，或对当前物料提问";
  System.Windows.Automation.AutomationProperties.SetName(banner,"打开 AI 助手");
  return banner;
 }
 void ShowCoach(J j){
  var d=detail.Children;var head=columns(-1,0);
  put(head,line(T("AI 助手",16,N,true),gap(btn(flashEnabled?"V4.1 Flash":"离线 · 设置",Settings,"",LIGHT,A,null,12,7,26),7)));
  put(head,btn("返回检查",()=>ToggleCoach(false),"",W,A,null,12,5,30),1);
  d.Add(gap(head,0,11,0,8));
  var file=columns(-1,0);
  put(file,T(val(j,"id")+"   "+val(j,"name"),13,N,true));
  put(file,pill(flag(j),clr(j),tint(j)),1);
  d.Add(file);
  if(val(j,"proof")!=""){
   bool low=val(j,"ppi")!=""&&num(j,"ppi")+.001<num(j,"minppi");
   string info=dim(j)+"    /    "+(val(j,"ppi")==""?"未检出位图":ppi(j));
   d.Add(gap(T(info,12,low?RED:M,true),0,5));
  }
  d.Add(gap(bar(),0,12,0,13));
  if(!valid){d.Add(wrap("正在逐件检查，完成后将按最新结果更新建议。"));return;}
  d.Add(T("实时建议",12,A,true));
  d.Add(gap(wrap(PressCoach.Headline(j),N,14),0,5,0,10));
  if(asked!="")d.Add(gap(box(wrap(asked,A),LIGHT,9,12,9),0,0,0,8));
  if(lookupInfo!="")d.Add(gap(wrap(lookupInfo,suggested!=""?G:M,12),0,0,0,6));
  answerText=wrap(PressCoach.GuidedAnswer(j,jobs,asked,suggested),N,13.5);
  d.Add(box(answerText,B,9,12,11));
  if(related!=""){
   string topic=related,extra=PressCoach.ExampleFor(topic);
   if(extra!="")d.Add(gap(btn("再看  ›  "+extra,()=>AskLocal(extra,topic),"",W,A,L,12,4,32),0,7));
  }
  var actions=columns(-1,8,-1);
  bool has=val(j,"proof")!="";
  if(has)
   put(actions,btn("查看框线",()=>{view=0;guide=true;zoom=1;Preview();},"",LIGHT,A,null,12.5,4,33));
  else put(actions,btn("导入任务",()=>Import(),"",LIGHT,A,null,12.5,4,33));
  put(actions,btn("调整参数",()=>Edit(),"",W,N,L,12.5,4,33),2);
  d.Add(gap(actions,0,10));
  var hd=columns(-1,0);put(hd,btn("全部 "+PressCoach.TopicNames().Length+" 个主题  ›",Knowledge,"",W,A,null,13,3,28));
  if(asked!="")put(hd,btn("回到诊断",()=>Ask(""),"",W,A,null,12,3,27),1);
  d.Add(gap(hd,0,16,0,6));
  string[] texts={"需要多少像素？","会裁掉文字吗？","这批能导出吗？","出血怎么设置？","为什么有 RGB？","如何导入尺寸表？"};
  for(int i=0;i<texts.Length;i+=2){
   var qs=columns(-1,6,-1);string q1=texts[i],q2=texts[i+1];
   put(qs,btn(q1,()=>Ask(q1),"",W,N,L,12,2,32));
   put(qs,btn(q2,()=>Ask(q2),"",W,N,L,12,2,32),2);
   d.Add(gap(qs,0,0,0,6));
  }
  d.Add(gap(wrap(flashEnabled?"提问时仅发送主题标签。设计稿、表格、实测值和提问原文都留在本机。":"当前离线。顶部「DeepSeek 设置」可启用 V4.1 Flash 辅助检索。预检与出片始终在本机。",M,12),0,6));
 }
 static string Target(string w,string h,string b,string p){
  double[] mm=new double[4];string[] input={w,h,b,p};
  for(int i=0;i<4;i++)if(!Double.TryParse(input[i],NumberStyles.Float,CultureInfo.InvariantCulture,out mm[i])||Double.IsNaN(mm[i])||Double.IsInfinity(mm[i]))return "请填入有效数字。尺寸和出血单位为毫米。";
  if(mm[0]<15||mm[0]>5000||mm[1]<15||mm[1]>5000)return "成品宽、高应在 15–5000 mm 之间。";
  if(mm[2]<0||mm[2]>50)return "单边出血应在 0–50 mm 之间。";
  if(mm[3]<30||mm[3]>2400)return "位图最低 PPI 应在 30–2400 之间。";
  double x=mm[0]+2*mm[2],y=mm[1]+2*mm[2];
  if(Math.Max(x,y)+20>5080)return "含标记的长边超过 5080 mm，请确认单位或分版。";
  double px=Math.Ceiling(x*mm[3]/25.4-1e-8),py=Math.Ceiling(y*mm[3]/25.4-1e-8);
  return "含出血 "+fmt(x)+" × "+fmt(y)+" mm。按此比例铺满的整版位图至少需 "+px+" × "+py+" px。"+(px*py>120000000?"超过位图上限，优先使用矢量 PDF。":"实际清晰度以复检为准。");
 }
 // The optional tour never opens files or changes the active batch.
 Canvas walkthrough;Grid listPane,inspector;
 bool touring,oldCoach,oldGuide;
 int tourStep,oldView;
 double oldZoom,oldScroll;
 void StartTour(){
  if(busy||touring||!valid||cur==null)return;
  ClosePanel();Keyboard.ClearFocus();
  oldGuide=guide;oldCoach=coachOpen;oldView=view;oldZoom=zoom;oldScroll=inspectScroll.VerticalOffset;
  touring=true;top.IsHitTestVisible=false;body.IsHitTestVisible=false;
  walkthrough.Visibility=Visibility.Visible;ShowStep(0);
 }
 void EndTour(){
  if(!touring)return;
  touring=false;walkthrough.Visibility=Visibility.Collapsed;walkthrough.Children.Clear();
  top.IsHitTestVisible=true;body.IsHitTestVisible=true;
  guide=oldGuide;view=oldView;zoom=oldZoom;
  ToggleCoach(oldCoach);Preview();inspectScroll.ScrollToVerticalOffset(oldScroll);
 }
 void ShowStep(int stepIndex){
  if(!touring)return;
  if(stepIndex>=5){EndTour();return;}
  tourStep=Math.Max(0,stepIndex);
  walkthrough.Children.Clear();
  string[] titles={"从左侧选一件物料","换成自己的稿件","看懂出血和裁切","问问这件稿该怎么改","确认整批，再导出"};
  string[] tips={
   "每一行对应一份 PDF。点选物料，中间看预览，右侧看检查结果。绿色对勾代表通过，红色叉号表示需要处理。",
   "点「导入任务」，选择 Excel 或 CSV 和设计稿文件夹。可先另存模板；每行写唯一编号、源文件、尺寸、出血和材质。",
   "在「印刷稿」点「显示框线」。背景铺到粉色出血线，文字留在蓝色成品线内。切到「裁后效果」再看一遍。",
   "点右侧「AI 助手」，试问“需要多少像素？”。助手根据当前物料的预检结果回答。切换物料或复检，建议随之更新。",
   "点「文件命名」查看整批文件名，默认用专业印刷规则。核对整批预检后点右上角导出，自动新建批次。"
  };
  bool show=val(cur,"proof")!="";
  if(!show)tips[2]="这件物料还没有可用预览。先按检查结果修复，复检后点「显示框线」：粉色是出血，蓝色是成品。";
  guide=tourStep>=2&&show;view=0;zoom=1;ToggleCoach(tourStep==3);Preview();root.UpdateLayout();
  FrameworkElement target=new FrameworkElement[]{listPane,importBtn,center,inspector,export}[tourStep];
  var at=target.TranslatePoint(new Point(0,0),root);double ww=root.ActualWidth,hh=root.ActualHeight;
  double x=Math.Max(4,at.X-5),y=Math.Max(4,at.Y-5);
  var r=new Rect(x,y,Math.Min(ww-4,at.X+target.ActualWidth+5)-x,Math.Min(hh-4,at.Y+target.ActualHeight+5)-y);
  var hole=new RectangleGeometry(r,10,10);
  var mask=new System.Windows.Shapes.Path{Data=new CombinedGeometry(GeometryCombineMode.Exclude,new RectangleGeometry(new Rect(0,0,ww,hh)),hole),Fill=C("#89121C34")};
  walkthrough.Children.Add(mask);
  walkthrough.Children.Add(new System.Windows.Shapes.Path{Data=hole,Stroke=C("#A6ABFF"),StrokeThickness=3});
  var hd=columns(-1,0);
  put(hd,T("新手引导    "+(tourStep+1)+" / 5",13,A,true));
  put(hd,btn("跳过引导",EndTour,"",W,M,null,12,3,28),1);
  var progressLine=columns(-1,-1,-1,-1,-1);
  for(int i=0;i<5;i++)put(progressLine,gap(new Border{Height=4,CornerRadius=new CornerRadius(2),Background=C(i<=tourStep?A:L)},0,0,4));
  for(int i=0;i<5;i++)Grid.SetColumn(progressLine.Children[i],i);
  var controls=columns(0,-1,0);
  if(tourStep>0)put(controls,btn("上一步",()=>ShowStep(tourStep-1),"",W,M,L,13,15,36));
  else put(controls,T("可从顶部重新打开",12,M));
  Button next=put(controls,btn(tourStep==4?"开始使用":"下一步  ›",()=>ShowStep(tourStep+1),"",A,W,null,13,19,36),2);
  var card=box(stack(hd,gap(progressLine,0,7),gap(T(titles[tourStep],20,N,true),0,18,0,9),
                     wrap(tips[tourStep],N,14),gap(controls,0,20)),W,15,22,19);
  card.Width=362;card.Effect=shadow(.24,30);walkthrough.Children.Add(card);
  card.Measure(new Size(362,Double.PositiveInfinity));double ch=card.DesiredSize.Height;
  double cx=tourStep==0?r.Right+20:tourStep==3?r.Left-382:r.Right-362;
  double cy=(tourStep==0||tourStep==3)?(hh-ch)*.42:r.Bottom+16;
  if(tourStep==2){cx=18;cy=hh-ch-62;}
  Canvas.SetLeft(card,Math.Max(18,Math.Min(ww-380,cx)));
  Canvas.SetTop(card,Math.Max(18,Math.Min(hh-ch-18,cy)));
  next.Focus();
 }

 void Inspect(){
  detail.Children.Clear();var d=detail.Children;var j=cur;
  if(!Object.ReferenceEquals(j,conversationItem)){StopNetwork();conversationItem=j;asked="";question.Clear();}
  promptDock.Visibility=coachOpen&&j!=null&&valid?Visibility.Visible:Visibility.Collapsed;
  if(j!=null&&coachOpen){ShowCoach(j);return;}
  if(j==null){d.Add(gap(T("印前检查",16,N,true),0,19));return;}
  var h=columns(-1,0);put(h,T("印前检查",16,N,true));
  put(h,pill(flag(j),clr(j),tint(j)),1);d.Add(gap(h,0,18,0,13));
  d.Add(NameCard(j));
  if(err(j)||warning(j)){
   var errtext=String.Join("\n",strs(j,"errors").Concat(strs(j,"warnings")));
   d.Add(gap(box(wrap("第 "+val(j,"row")+" 行 · "+errtext,clr(j),12.5),tint(j),7,10,8),0,10));
  }
  coachLink=CoachBanner(j);coachLink.IsEnabled=valid;
  d.Add(gap(coachLink,0,10));
  var hed=columns(-1,0);put(hed,T("印刷参数",14,N,true));
  editBtn=put(hed,btn("调整",()=>Edit(),"\uE70F",W,A,null,12,6,28),1);editBtn.IsEnabled=!busy;
  d.Add(gap(hed,0,13,0,3));
  d.Add(KV("成品尺寸",Param(j,"w","宽度")==""||Param(j,"h","高度")==""?"请修正":dim(j)));d.Add(KV("四边出血",Param(j,"bleed","单边出血")==""?"请修正":fmt(num(j,"bleed"))+" mm / 边"));
  d.Add(KV("印刷材质",val(j,"material")));
  if(val(j,"proof")!=""){
   d.Add(KV("出血方式",val(j,"strategy")));
   d.Add(gap(bar(),0,12,0,14));d.Add(gap(T("PDF 实测",14,N,true),0,0,0,6));
   d.Add(KV("含出血尺寸",String.Join(" × ",strs(j,"bleedbox").Select(s=>fmt(double.Parse(s,CultureInfo.InvariantCulture))))+" mm"));
   d.Add(KV("裁切线",val(j,"marks")+" 条  ·  框外"));
   d.Add(KV("材质标注",val(j,"label")=="True"?"已核对":"待确认",val(j,"label")=="True"?G:RED));
   d.Add(KV("字体嵌入",val(j,"embedded")+" / "+val(j,"fonts")));
   d.Add(KV("颜色模式",val(j,"color")));
   bool low=val(j,"ppi")!=""&&num(j,"ppi")+.001<num(j,"minppi");
   var ps=stack(T("有效分辨率",12,M,true),gap(T(ppi(j),21,low?RED:G,true),0,3),gap(wrap(val(j,"ppi")==""?"未检测到位图，无需计算 PPI":"位图门槛 "+fmt(num(j,"minppi"))+" PPI   ·   "+(low?"请更换原图":"符合要求"),low?RED:M,12),0,3));
   d.Add(gap(box(ps,low?"#FFF1F0":"#EFF9F6",9,13,10),0,12));
  }

 }
 void PanelDialog(string title,FrameworkElement element,double maxWidth=520){
  CancelSettings();var h=columns(-1,0);put(h,T(title,19,N,true));put(h,ib("\uE711","关闭",ClosePanel),1);
  var shell=rows(0,-1);put(shell,gap(h,0,0,0,14));var scrollwrap=scroll(element);put(shell,scrollwrap,0,1);
  shell.MaxHeight=Math.Max(300,root.ActualHeight-104);
  var p=box(shell,W,14,24,20);p.MaxWidth=maxWidth;p.Width=Math.Min(maxWidth,Math.Max(300,root.ActualWidth-55));p.VerticalAlignment=VerticalAlignment.Center;
  p.HorizontalAlignment=HorizontalAlignment.Center;p.Effect=shadow(.27,38);
  popup.Child=p;popup.Visibility=Visibility.Visible;Keyboard.ClearFocus();
 }
 void ClosePanel(){CancelSettings();popup.Visibility=Visibility.Collapsed;popup.Child=null;}
 void Problem(string text){
  PanelDialog("需要确认",stack(wrap(text,N,14),gap(btn("知道了",ClosePanel,"",A,W,null),0,20)),430);
 }
 static void Open(string path){
  try{if(!File.Exists(path)&&!Directory.Exists(path))throw new Exception();Process.Start(new ProcessStartInfo(path){UseShellExecute=true});}
  catch{MessageBox.Show("请用文件资源管理器打开：\n"+path,"PrintFlow");}
 }
 string ChooseDir(string desc,string path){
  using(var dlg=new F.FolderBrowserDialog{Description=desc,SelectedPath=Directory.Exists(path)?path:home,ShowNewFolderButton=true}){
    return dlg.ShowDialog()==F.DialogResult.OK?dlg.SelectedPath:path;
  }
 }
 TextBox field(string text){
  return new TextBox{Text=text,FontSize=13,Padding=pad(9,7),Foreground=C(N),BorderBrush=C("#C7CFDE"),BorderThickness=new Thickness(1),VerticalContentAlignment=VerticalAlignment.Center};
 }
 UIElement fieldLabel(string name,FrameworkElement el){
  return gap(stack(gap(T(name,12,M,true),0,0,0,6),el),0,0,0,14);
 }
 UIElement browse(string title,TextBox field,Action fn){
  var g=columns(-1,0);put(g,field);put(g,gap(btn("选择",fn,"",B,N,L,13,13,36),9),1);return fieldLabel(title,g);
 }
 void Import(string sheet=null,string sourceDir=null){
  if(busy||touring)return;
  string proposed=sheet??"";
  var x=field(proposed);var f=field(sourceDir??(sheet==null?"":P.GetDirectoryName(sheet)));var dest=field(destination);
  var error=wrap("",RED);
  var opts=stack(
    gap(wrap("选择尺寸表后，默认在同一文件夹查找设计稿。原稿在别处时，请另选目录。"),0,0,0,17),
    browse("01   尺寸表  ·  XLSX / CSV",x,()=>{
      string picked=PickSheet(home);if(picked!=null){x.Text=picked;f.Text=P.GetDirectoryName(picked);}
    }),
    browse("02   设计稿所在文件夹",f,()=>f.Text=ChooseDir("设计稿目录",f.Text)),
    browse("03   导出到  ·  自动新建批次文件夹",dest,()=>dest.Text=ChooseDir("导出位置",dest.Text)),
    error);
  var actions=columns(0,-1,0);
  put(actions,btn("另存空白尺寸表",SaveTemplate,"\uE896",W,A,null,13,5));
  put(actions,btn("开始预检",()=>{
   var input=x.Text.Trim().Trim('"');var dir=f.Text.Trim().Trim('"');var output=dest.Text.Trim().Trim('"');
   if(!LocalPath(input)||!File.Exists(input)||!IsSheet(input)){error.Text="请选择本机的 XLSX 或 CSV 尺寸表。";return;}
   if(String.IsNullOrEmpty(dir))dir=P.GetDirectoryName(input);
   if(!LocalPath(dir)||!Directory.Exists(dir)){error.Text="请选择设计稿所在的本机文件夹。";return;}
   if(!LocalPath(output)||File.Exists(output)){error.Text="请选择本机的导出目录。";return;}
   if(changes.Count>0&&MessageBox.Show(this,"导入将替换本次任务并舍弃临时调整。已导出文件和原稿不受影响。继续吗？","导入任务",MessageBoxButton.YesNo,MessageBoxImage.Question,MessageBoxResult.No)!=MessageBoxResult.Yes)return;
   StopNetwork();coachOpen=false;CoachWidth();last="";
   book=input;folder=dir;destination=output;recipe=new Recipe();defaultProject="";acceptedNames=false;changes.Clear();selected=0;Scan();
  },"\uE73E",A,W,null,14,20,40),2);
  opts.Children.Add(gap(actions,0,10));PanelDialog("导入印刷任务",opts,585);
 }
 void SaveTemplate(){
  var save=new SaveFileDialog{FileName="物料尺寸表.xlsx",Filter="Excel 工作簿|*.xlsx|CSV 文件|*.csv",AddExtension=true};
  if(save.ShowDialog(this)!=true)return;
  try{
   if(File.Exists(save.FileName)){Problem("请选择一个尚未使用的文件名，以免覆盖已有尺寸表。");return;}
   WriteBlank(save.FileName);
  }catch(Exception){Problem("未能保存空白尺寸表，请换一个可写位置。");}
 }
 static void WriteBlank(string filePath){
   string[] labels={"物料编号","物料名称","源文件","成品宽(mm)","成品高(mm)","单边出血(mm)","材质","最低PPI","印刷数量","项目名称","版本号","输出文件名"};
   using(var stream=new FileStream(filePath,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
    if(P.GetExtension(filePath).ToLowerInvariant()==".csv"){
     using(var writer=new StreamWriter(stream,new UTF8Encoding(true)))writer.WriteLine(String.Join(",",labels));
     return;
    }
    using(var file=new System.IO.Compression.ZipArchive(stream,System.IO.Compression.ZipArchiveMode.Create)){
     Action<string,string> part=(path,xml)=>{using(var writer=new StreamWriter(file.CreateEntry(path).Open(),new UTF8Encoding(false)))writer.Write(xml);};
     string ns="http://schemas.openxmlformats.org/",rel=ns+"officeDocument/2006/relationships", ss=ns+"spreadsheetml/2006/main";
     part("[Content_Types].xml","<Types xmlns='"+ns+"package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/></Types>");
     string header="<Relationships xmlns='"+ns+"package/2006/relationships'><Relationship Id='rId1' Type='"+rel+"/";
     part("_rels/.rels",header+"officeDocument' Target='xl/workbook.xml'/></Relationships>");
     part("xl/workbook.xml","<workbook xmlns='"+ss+"' xmlns:r='"+rel+"'><sheets><sheet name='物料尺寸' sheetId='1' r:id='rId1'/></sheets></workbook>");
     part("xl/_rels/workbook.xml.rels",header+"worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='rId2' Type='"+rel+"/styles' Target='styles.xml'/></Relationships>");
     part("xl/styles.xml","<styleSheet xmlns='"+ss+"'><fonts count='2'><font><sz val='11'/><name val='Microsoft YaHei'/></font><font><b/><sz val='11'/><color rgb='FFFFFFFF'/><name val='Microsoft YaHei'/></font></fonts><fills count='3'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill><fill><patternFill patternType='solid'><fgColor rgb='FF253554'/><bgColor indexed='64'/></patternFill></fill></fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='3'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/><xf numFmtId='49' applyNumberFormat='1' fontId='0' fillId='0' borderId='0' xfId='0'/><xf numFmtId='0' fontId='1' fillId='2' borderId='0' xfId='0' applyFont='1' applyFill='1' applyAlignment='1'><alignment horizontal='center' vertical='center'/></xf></cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>");
     string cells=String.Concat(labels.Select((s,i)=>"<c r='"+(char)('A'+i)+"1' t='inlineStr' s='2'><is><t>"+s+"</t></is></c>"));
     part("xl/worksheets/sheet1.xml","<worksheet xmlns='"+ss+"'><sheetViews><sheetView workbookViewId='0'><pane ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/></sheetView></sheetViews><cols><col min='1' max='1' style='1' width='20' customWidth='1'/><col min='2' max='3' width='26' customWidth='1'/><col min='4' max='6' width='17' customWidth='1'/><col min='7' max='7' width='24' customWidth='1'/><col min='8' max='9' width='15' customWidth='1'/><col min='10' max='11' width='19' customWidth='1'/><col min='12' max='12' style='1' width='55' customWidth='1'/></cols><sheetData><row r='1' ht='24' customHeight='1'>"+cells+"</row></sheetData></worksheet>");
    }
   }
 }

 static string Param(J j,string key,string label){return strs(j,"errors").Any(s=>s.StartsWith(label+"请填"))?"":val(j,key);}
 void Edit(){
  var j=cur;if(j==null||busy)return;
  var width=field(Param(j,"w","宽度"));var height=field(Param(j,"h","高度"));var b=field(Param(j,"bleed","单边出血"));var m=field(val(j,"material"));var pp=field(Param(j,"minppi","最低 PPI"));
  var row=columns(-1,14,-1);put(row,fieldLabel("成品宽度  /  mm",width));put(row,fieldLabel("成品高度  /  mm",height),2);
  var other=columns(-1,14,-1);put(other,fieldLabel("单边出血  /  mm",b));put(other,fieldLabel("位图最低 PPI",pp),2);
  var modes=new[]{"auto","cover","mirror","preserve"};
  var mode=new ComboBox{FontSize=13,Padding=pad(8,6),ItemsSource=new[]{"自动  ·  优先保留原生出血，否则等比铺满","等比铺满  ·  居中，可能裁去边缘","镜像延伸  ·  查看边缘是否重复","保留原有出血  ·  须有足够原稿余量"},SelectedIndex=Math.Max(0,Array.IndexOf(modes,val(j,"mode")))};
  var act=columns(0,-1,0);var error=wrap("",RED);

  liveEstimate=wrap("",N,12.5);var estimate=liveEstimate;
  Action estimateNow=()=>{estimate.Text=Target(width.Text,height.Text,b.Text,pp.Text);estimate.Foreground=C(estimate.Text.StartsWith("含出血")?N:RED);};
  foreach(var input in new[]{width,height,b,pp})input.TextChanged+=(s,e)=>estimateNow();
  estimateNow();
  var live=box(stack(T("实时试算   ·   整版位图",12,A,true),gap(estimate,0,4)),LIGHT,8,11,9);
  put(act,btn("恢复表格值",()=>{changes.Remove(val(j,"row"));Scan();},"",W,A,null));
  put(act,btn("应用并复检",()=>{
   if(!estimate.Text.StartsWith("含出血")){error.Text=estimate.Text;return;}
   double num1;if(new[]{width,height,b,pp}.Any(el=>!double.TryParse(el.Text,NumberStyles.Float,CultureInfo.InvariantCulture,out num1))||String.IsNullOrWhiteSpace(m.Text)){error.Text="请填写有效数字和印刷材质";return;}
   changes[val(j,"row")]=new Dictionary<string,string>{{"w",width.Text},{"h",height.Text},{"bleed",b.Text},{"material",m.Text},{"minppi",pp.Text},{"mode",modes[mode.SelectedIndex]}};
   Scan();
  },"",A,W,null,13,17,38),2);
  PanelDialog("调整参数   /   "+val(j,"id"),stack(gap(wrap("本次调整仅应用到此物料，不写回 Excel 或原稿。"),0,0,0,16),row,other,gap(live,0,0,0,13),fieldLabel("印刷材质",m),fieldLabel("出血方式",mode),error,gap(act,0,9)),485);
 }
 void Help(){
  var all=stack();
  string[] heads={"01    导入尺寸表","02    准备文件","03    看清裁切位置","04    一键导出"};
  string[] tips={"启动时工作台为空。拖入含一张 XLSX 或 CSV 的素材文件夹，或点「选择尺寸表」，核对路径后点「开始预检」。",
   "可另存空白模板。每行一件，编号唯一；源文件名含扩展名。支持单页 PDF、PNG、JPG。模板后四列为可选项，编号建议用文本格式。更换项目可直接重新导入。",
   "切换印刷稿、裁后效果和原稿。显示框线后，粉色为出血、蓝色为成品。滚轮缩放，拖动画面，双击复位。",
   "点「文件命名」预览整批文件，默认按编号、名称、成品尺寸、材质和单边出血命名。自定义模式下拖动排序，点击增减字段。勾选表格优先后，空白行仍沿用所选规则。点击右上角导出，自动新建批次，包含成品、清单、报告和缩略图。"};
  for(int i=0;i<4;i++){all.Children.Add(gap(T(heads[i],14,A,true),0,6,0,5));all.Children.Add(gap(wrap(tips[i]),0,0,0,10));}
  all.Children.Add(gap(T("05    询问 AI 助手",14,A,true),0,6,0,5));
  all.Children.Add(wrap("点紫色建议卡提问，或打开「全部 36 个主题」。可在顶部连接 DeepSeek V4.1 Flash，仅发送主题标签，由本机核对实测及答复。参数试算后请应用并复检。"));
  if(valid&&!busy)all.Children.Add(gap(btn("重新体验新手引导",StartTour,"",LIGHT,A,null),0,10));
  all.Children.Add(gap(btn("返回工作台",ClosePanel,"",A,W,null),0,9));PanelDialog("使用指南",all,505);
 }
 void Monitor(){
  if(!valid||busy){if(!busy)Problem("请先导入一份有效的尺寸表再查看日志。");return;}
  var panel=stack();
  var info=stack(T("生成引擎    →    PDF 回读    →    质量门槛    →    文件校验",15,G,true),
       gap(wrap("独立读取 PDF 实际页面框和位图放置矩阵，出片前再次比对源稿和成品 SHA-256。",N),0,6));
  panel.Children.Add(gap(box(info,"#E7F8F0",8,14,12),0,0,0,14));
  double[] w={98,109,115,112,80,70,-1};
  var header=columns(w);string[] cols={"物料编号","成品框 (mm)","出血框 (mm)","左 / 上 / 右 / 下","嵌入字体","裁切线","PDF 指纹前 12 位"};
  for(int col=0;col<7;col++)put(header,T(cols[col],12,M,true),col);
  panel.Children.Add(box(header,B,5,9,9));
  foreach(J job in jobs){
   var g=columns(w);
   Func<string,string,string> sizes=(key,join)=>String.Join(join,strs(job,key).Select(v=>fmt(double.Parse(v,CultureInfo.InvariantCulture))));
   string hash=val(job,"ohash");
   string[] f={val(job,"id"),sizes("trim"," × "),sizes("bleedbox"," × "),sizes("bleeds"," / "),val(job,"embedded")+" / "+val(job,"fonts"),val(job,"marks")+" / 8",hash.Length<12?"未生成":hash.Substring(0,12).ToUpperInvariant()};
   for(int i=0;i<7;i++){var t=T(f[i],12.3,i==0?clr(job):N,i==0);if(i==6)t.FontFamily=new FontFamily("Consolas");put(g,t,i);}
   panel.Children.Add(box(g,W,0,9,10));panel.Children.Add(bar());
  }
  var footer=columns(-1,0);put(footer,T("本机回读 "+jobs.Count+" 件    ·    "+failed+" 个错误    ·    "+warn+" 件含提示",13,failed>0?RED:G,true));
  put(footer,btn("返回工作台",ClosePanel,"",A,W,null),1);panel.Children.Add(gap(footer,0,14));
  PanelDialog("本地处理后台   /   PDF 实测日志",panel,856);
 }
 void Review(bool completed){
  var all=stack();
  var actions=columns(-1,0,0);
  if(completed){
   var title=T("已导出 "+jobs.Count+" 份 PDF、物料清单、质检报告和缩略图总览",16,G,true);
   var shortname="保存位置    "+new DirectoryInfo(last).Parent.Name+"   /   "+P.GetFileName(last);
   var place=wrap(shortname,N,12.5);place.ToolTip=last;
   all.Children.Add(gap(box(stack(title,gap(place,0,6)),"#E7F8F0",9,14,11),0,0,0,14));
   var items=new System.Windows.Controls.Primitives.UniformGrid{Columns=5};
   foreach(var job in jobs.Take(10)){
    string pdfPath=P.Combine(last,"01_印刷成品",OutputName(job));
    var pic=new Image{Height=110,Width=122,Stretch=Stretch.Uniform,Source=png(val(job,"proof"),255)};
    RenderOptions.SetBitmapScalingMode(pic,BitmapScalingMode.HighQuality);
    var ti=T(val(job,"name"),13,N,true);ti.TextAlignment=TextAlignment.Center;
    var fil=T(OutputName(job),11.5,M);fil.TextAlignment=TextAlignment.Center;fil.ToolTip=OutputName(job);
    var tile=box(stack(pic,gap(ti,0,10,0,3),fil),B,8,7,11,B);tile.Cursor=Cursors.Hand;tile.ToolTip="查看 "+OutputName(job);
    tile.MouseLeftButtonDown+=(s,e)=>Open(pdfPath);
    tile.MouseEnter+=(s,e)=>tile.BorderBrush=C(A);tile.MouseLeave+=(s,e)=>tile.BorderBrush=C(B);
    items.Children.Add(gap(tile,3,3,3,3));
   }
   all.Children.Add(items);
   var links=columns(-1,0,0,0,0);
   put(links,btn("批次目录",()=>Open(last),"\uE8B7",W,A,null,13,4));
   put(links,btn("物料清单",()=>Open(P.Combine(last,"02_印刷物料清单.xlsx")),"\uE9D5"),1);
   put(links,gap(btn("质检报告",()=>Open(P.Combine(last,"03_印前质检报告.pdf")),"\uE8A5"),8),2);
   put(links,gap(btn("缩略图总览",()=>Open(P.Combine(last,"04_成品缩略图总览.pdf")),"\uE91B"),8),3);
   put(links,gap(btn("打开成品目录",()=>Open(P.Combine(last,"01_印刷成品")),"\uED25",A,W,null),8),4);
   all.Children.Add(gap(T(jobs.Count>10?"前 10 件预览   ·   悬停查看文件名，点击打开 PDF":"悬停查看完整文件名，点击图样打开 PDF",12,M),3,9));
   all.Children.Add(gap(links,0,12));PanelDialog("导出完成",all,850);return;
  }
  all.Children.Add(gap(wrap("共 "+jobs.Count+" 件    /    "+failed+" 件需处理    /    "+warn+" 件含提示。点击任一行查看详情。",M),0,0,0,12));
  double[] ws={42,124,116,109,70,103,93,-1};
  var head=columns(ws);string[] headers={"","编号  /  物料","成品尺寸","印刷材质","单边出血","有效分辨率","标记  /  标注","质检"};
  for(int i=0;i<8;i++)put(head,T(headers[i],12,M,true),i);
  all.Children.Add(box(head,B,5,9,8));
  int index=0;
  foreach(var j in jobs){
   int id=index++;var row=columns(ws);put(row,thumb(j,26,29));
   var cell=stack(T(val(j,"name"),12.5,N,true),T(val(j,"id"),11,M));cell.VerticalAlignment=VerticalAlignment.Center;put(row,cell,1);
   put(row,T(dim(j),12.5),2);var mat=put(row,T(val(j,"material"),12.5),3);mat.ToolTip=mat.Text;
   put(row,T(fmt(num(j,"bleed"))+" mm",12.5),4);
   put(row,T(val(j,"proof")==""?"—":ppi(j),12.5),5);
   put(row,T(val(j,"marks")+" 条 / "+(val(j,"label")=="True"?"已标":"—"),12),6);put(row,T(flag(j),12.5,clr(j),true),7);
   var r=box(row,W,4,9,4);r.Cursor=Cursors.Hand;r.ToolTip=OutputName(j);
   r.MouseEnter+=(s,e)=>r.Background=C(LIGHT);r.MouseLeave+=(s,e)=>r.Background=C(W);
   r.MouseLeftButtonDown+=(s,e)=>{ClosePanel();showBad=false;Select(id);queueScroll.ScrollToVerticalOffset(Math.Max(0,id*55-120));};
   all.Children.Add(r);all.Children.Add(bar());
  }
  put(actions,btn("文件命名   /   "+ModeTitles[recipe.Mode],Naming,"\uE70F",W,A,null,13,5));
  put(actions,btn("返回预览",ClosePanel),1);
  if(failed==0)put(actions,gap(btn("一键导出",Export,"\uE896",A,W,null),10),2);
  all.Children.Add(gap(actions,0,15));
  PanelDialog("整批预检",all,852);
 }
 void changeBusy(bool active){
  busy=active;tourBtn.IsEnabled=!active&&valid&&jobs.Count>0;promptDock.IsEnabled=!active;
  if(coachLink!=null)coachLink.IsEnabled=!active;
  foreach(var b in new[]{clearTask,monitorBtn,namingBtn,overview,importBtn,refresh,editBtn,export,filterBtn})
   if(b!=null)b.IsEnabled=!active;
  progress.Visibility=active?Visibility.Visible:Visibility.Collapsed;
  if(!active){
   content(export,failed>0?"检查 "+failed+" 个问题":"导出 "+jobs.Count+" 份 PDF",failed>0?"\uE7BA":"\uE896");
   export.IsEnabled=valid&&jobs.Count>0;namingBtn.IsEnabled=export.IsEnabled;overview.IsEnabled=jobs.Count>0;
  }
 }
 void Scan(){
  if(busy||String.IsNullOrWhiteSpace(book))return;
  Workspace(true);valid=false;ClosePanel();changeBusy(true);
  tmp=P.Combine(cache,Guid.NewGuid().ToString("N"));
  Directory.CreateDirectory(tmp);
  jobs.Clear();showBad=false;failed=warn=total=0;zoom=1;view=0;guide=false;progress.Value=0;
  stage.Text=P.GetFileName(book)+(changes.Count>0?"   ·   已调整":"");
  stage.ToolTip=book;
  status.Text="正在匹配尺寸表与本地设计稿…";
  loaded.Text="原稿保留在本机";content(export,"预检中…","\uE895");
  Queue();Preview();Inspect();
  Run(new J{{"action","scan"},{"tmp",tmp},{"book",book},{"folder",folder},{"overrides",changes}});
 }
 string UserData{get{return P.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"PrintFlow");}}
 void Export(){
  if(busy||!valid)return;
  if(failed>0){ClosePanel();showBad=false;int n=jobs.FindIndex(j=>err(j));Select(n);queueScroll.ScrollToVerticalOffset(Math.Max(0,n*53-100));return;}
  var plan=Evaluate(recipe);
  if(!plan.Ready||(plan.Confirm&&!acceptedNames)){Naming();return;}
  UsePlan(plan);
  if(warn>0&&MessageBox.Show(this,"有 "+warn+" 件含印前提示。请确认裁切效果及提示后再提交。仍要导出吗？","出片确认",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
  ClosePanel();changeBusy(true);progress.Value=0;
  if(destination==OutputRoot){
   try{Directory.CreateDirectory(destination);
    using(var q=new FileStream(P.Combine(destination,Guid.NewGuid().ToString("N")),FileMode.CreateNew,FileAccess.Write,FileShare.None,2048,FileOptions.DeleteOnClose)){}
   }catch{destination=P.Combine(UserData,"新导出");}
  }
  content(export,"生成中…","\uE895");
  status.Text="正在核对原稿及输出文件指纹…";
  Run(new J{{"action","export"},{"tmp",tmp},{"dest",destination},{"project",plan.Project},{"outputs",plan.Names.ToArray()}});
 }
 void Run(J req){
  var request=P.Combine(tmp,"request.json");
  File.WriteAllText(request,serializer.Serialize(req),new UTF8Encoding(false));
  Task.Run(()=>{
   try{
    string comp=PrintRuntime.Ensure();
    var psi=new ProcessStartInfo(P.Combine(comp,"runtime","python.exe"),"-B -X utf8 worker.py \""+request+"\""){UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8,WorkingDirectory=comp};
    psi.EnvironmentVariables.Remove("DEEPSEEK_API_KEY");
    bool done=false;
    using(var proc=new Process(){StartInfo=psi}){
     proc.ErrorDataReceived+=(s,e)=>{};
     proc.Start();proc.BeginErrorReadLine();
     string txt;
     while((txt=proc.StandardOutput.ReadLine())!=null){
      J r=new JavaScriptSerializer().Deserialize<J>(txt);
      string kind=val(r,"event");
      if(kind=="error"||kind=="done"||kind=="exported")done=true;
      Dispatcher.Invoke(new Action(()=>Result(r)));
     }
     proc.WaitForExit();
    }
    if(!done)throw new Exception("预检中断，请检查本机文件格式或本地缓存目录的写入权限。");
   }catch(Exception ex){if(!Dispatcher.HasShutdownStarted)Dispatcher.BeginInvoke(new Action(()=>Fail(ex.Message)));}
  });
 }
 void Fail(string reason){
  changeBusy(false);
  status.Text="任务未完成，请检查输入或输出目录。";
  if(jobs.Count==0)Workspace(false);
  Problem(reason);
 }
 void Result(J r){
  string kind=val(r,"event");
  switch(kind){
   case "count": total=(int)r["total"];break;
   case "item":
    var item=(J)r["item"];jobs.Add(item);if(err(item))failed++;else if(warning(item))warn++;
    progress.Value=jobs.Count*100.0/total;status.Text="预检 "+jobs.Count+" / "+total+"    ·    "+val(item,"name")+"    "+flag(item);
    if(jobs.Count<=12||jobs.Count%15==0)Queue();if(jobs.Count-1==selected){Preview();Inspect();}
    break;
   case "done":
    valid=true;InitFilenames();changeBusy(false);
    if(failed>0)selected=jobs.FindIndex(j=>err(j));
    Select(Math.Min(jobs.Count-1,Math.Max(selected,0)));
    status.Text="●   预检完成       "+(jobs.Count-failed)+" / "+jobs.Count+" 可导出       "+failed+" 需处理       "+warn+" 条提示";
    loaded.Text=changes.Count>0?"参数已调整  ·  原表未改动":"滚轮缩放   /   拖动平移   /   双击复位";
    break;
   case "progress":int done=(int)r["index"];progress.Value=100d*done/jobs.Count;status.Text="已写入并复核 "+done+" / "+jobs.Count+" 份 PDF，正在生成报告…";break;
   case "exported":last=val(r,"path");changeBusy(false);
    status.Text="●   导出完成     "+P.GetFileName(last);loaded.Text="打开批次目录  ↗";loaded.Cursor=Cursors.Hand;
    Review(true);break;
   case "error":Fail(val(r,"message"));break;
  }
 }
 PrintFlow(string[] args){
  cache=P.Combine(UserData,"Cache",Guid.NewGuid().ToString("N"));
  destination=OutputRoot;
  Width=1420;Height=920;MinWidth=1030;MinHeight=635;
  FontFamily=new FontFamily("Microsoft YaHei UI");Title="PrintFlow  ·  印前助手";Background=C(W);
  UseLayoutRounding=true;SnapsToDevicePixels=true;TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
  WindowStartupLocation=WindowStartupLocation.CenterScreen;
  {
   Width=Math.Min(SystemParameters.WorkArea.Width*.95,1510);Height=Math.Min(SystemParameters.WorkArea.Height*.95,975);
   if(SystemParameters.WorkArea.Height<940)WindowState=WindowState.Maximized;
  }
  build();loaded.MouseLeftButtonDown+=(o,e)=>{if(last!=""&&loaded.Text.StartsWith("打开"))Open(last);};
  SizeChanged+=(o,e)=>{
   bool sm=ActualWidth<1210;body.ColumnDefinitions[0].Width=gs(sm?219:ActualWidth>1380?265:242);CoachWidth();
   if(touring)Dispatcher.BeginInvoke(new Action(()=>ShowStep(tourStep)),DispatcherPriority.Background);
   stage.Visibility=ActualWidth<1260?Visibility.Collapsed:Visibility.Visible;
   bool compact=ActualWidth<1170;
   monitorBtn.ToolTip="处理后台";helpBtn.ToolTip="使用指南";
   content(monitorBtn,compact?"":"处理后台","\uE9D9");content(helpBtn,compact?"":"使用指南","\uE897");
   top.Margin=pad(compact?10:19,0);
   if(jobs.Count>0)Dispatcher.BeginInvoke(new Action(Queue),DispatcherPriority.Background);
  };
  AllowDrop=true;
  PreviewDragOver+=(o,e)=>{
   if(!e.Data.GetDataPresent(DataFormats.FileDrop))return;
   e.Effects=!touring&&!busy&&popup.Visibility!=Visibility.Visible?DragDropEffects.Copy:DragDropEffects.None;
   e.Handled=true;
  };
  PreviewDrop+=(o,e)=>{
   if(touring||busy||popup.Visibility==Visibility.Visible||!e.Data.GetDataPresent(DataFormats.FileDrop))return;
   e.Handled=true;var files=(string[])e.Data.GetData(DataFormats.FileDrop);
   if(files.Length==1){Receive(files[0]);return;}
   var sheets=files.Where(IsSheet).ToList();
   if(sheets.Count==1)Receive(sheets[0]);else Problem("请一次拖入一套素材，文件夹中只保留一张尺寸表。");
  };
  PreviewKeyDown+=(o,e)=>{
   if(touring){
    if(e.Key==Key.Escape)EndTour();
    else if(e.Key==Key.Right)ShowStep(tourStep+1);
    else if(e.Key==Key.Left)ShowStep(tourStep-1);
    else if(e.Key==Key.Tab||e.Key==Key.Space||e.Key==Key.Enter)return;
    e.Handled=true;return;
   }
   if(e.Key==Key.Escape&&popup.Visibility==Visibility.Visible){ClosePanel();return;}
   if(busy||popup.Visibility==Visibility.Visible)return;
   if(e.Key==Key.Escape&&coachOpen){ToggleCoach(false);e.Handled=true;return;}
   if(Keyboard.FocusedElement is TextBox)return;
   if(e.Key==Key.F5){changes.Clear();Scan();}
   else if(e.Key==Key.F1)Help();
   else if(e.Key==Key.Up||e.Key==Key.Down){e.Handled=true;int k=selected+(e.Key==Key.Up?-1:1);Select(k);if(!showBad&&k>=0&&k<queue.Children.Count)((FrameworkElement)queue.Children[k]).BringIntoView();}
  };
  Fresh();
  Loaded+=(s,e)=>{if(args.Length==1)Receive(args[0]);};
  Closing+=(s,e)=>{if(busy){e.Cancel=true;status.Text="正在处理，请等待当前步骤结束后退出。";}};
  Closed+=(s,e)=>{CancelSettings();StopNetwork();flashKey="";try{if(Directory.Exists(cache)&&P.GetDirectoryName(cache)==P.Combine(UserData,"Cache"))Directory.Delete(cache,true);}catch{}};
 }
 [STAThread] public static void Main(string[] args){
  CultureInfo.CurrentCulture=CultureInfo.InvariantCulture;
  var app=new Application();
  try{
   var win=new PrintFlow(args);
   app.DispatcherUnhandledException+=(s,e)=>{
    win.changeBusy(false);win.Problem("操作未完成，请刷新任务。\n"+e.Exception.Message);
    e.Handled=true;
   };
   app.Run(win);
  }catch(Exception ex){
   MessageBox.Show(ex.Message,"PrintFlow");
  }
 }
}
