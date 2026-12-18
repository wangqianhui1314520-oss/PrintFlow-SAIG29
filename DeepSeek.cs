using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Security.Cryptography;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using J=System.Collections.Generic.Dictionary<string,object>;

public sealed class FlashPlan {
 public string Topic="", Next="", Error="";
 public static FlashPlan Fail(string message){ return new FlashPlan{Error=message}; }
}

// No paths, item objects, user messages, values or artwork can be serialized by this gateway.
// The only per-request payload is a bounded set of constants from the closed retrieval vocabulary.
public static class FlashGateway {
 public const string Model="deepseek-flash";
 const string Endpoint="https://api.deepseek.com/chat/completions";
 static readonly string[] Lexicon={
   "ppi:分辨率 像素 清晰 高清 模糊 发糊 ppi dpi 位图 锯齿 低清",
   "vector:纯矢量 矢量图 没有位图 没有分辨率",
   "bleed:出血 背景延展 补边", "size:尺寸 成品框 成品宽 成品高 版面大小 trimbox bleedbox mediabox",
   "crop:裁掉 裁去 裁剪 切到文字 贴边 安全距离 安全区 等比铺满 遮挡",
   "mirror:镜像 反射 重影", "native:自带出血 原有出血 原生出血 已经有出血 保留出血",
   "white:白边 留白 白缝 白条", "color:颜色 色彩 色差 转色 偏色 rgb cmyk",
   "fonts:字体 转曲 嵌入 缺字 乱码", "mark:裁切线 裁线 标记线 角线 十字线",
   "material:材质 纸张 铜版纸 印刷材料 克重 哑粉纸", "name:编号 重号 重名 命名 前导零",
   "source:源文件 缺稿 原文件 找不到 文件名 格式 加密 文件夹 锁定",
   "import:导入 尺寸表 表格 模板 xlsx csv excel", "guide:新手 入门 怎么用 第一次 使用指南 操作流程",
   "edit:调整参数 复检 改尺寸 更改尺寸 恢复表格 改原稿",
   "preview:预览 框线 蓝色框 粉色线 裁后效果 原稿对比",
   "batch:整批 这批 哪几件 不能导出 导出不了 无法导出 导出失败 被拦截 是否能印 通过率 全部通过 批量",
   "export:导出 保存位置 生成文件 成品目录 保存在哪 打包", "fix:诊断 修复 怎么处理 建议 报错 怎么解决 提示 风险",
   "privacy:隐私 安全性 保密 上传 联网 离线 云端 数据安全 密钥 模型",
   "pdfx:pdf/x pdfx 交付标准 印刷标准", "proof:打样 校色 icc 色样 色彩配置",
   "spot:专色 烫金 烫银 击凸 局部uv 工艺", "diecut:模切 刀线 刀版 异形 刀模",
   "overprint:叠印 套印 黑版 黑字 富黑 四色黑", "fold:折页 折线 压痕 装订 折痕",
   "duplex:双面 正反面 翻转 长边翻 短边翻", "multipage:多页 单页 拆页 页码 分页",
   "printscale:打印缩放 实际大小 原尺寸 打印机 适合页面 等比打印 原大打印 打印比例",
   "qr:二维码 扫码 扫不出 条码", "transparency:透明 蒙版 透明度 扁平化 阴影",
   "header:表头 字段 列名 列顺序 合并单元格", "units:单位 毫米 厘米 英寸 mm cm",
   "audit:质检报告 实测 指纹 校验 回读 预检报告 复核"
 };
 static readonly HashSet<string> Legal=new HashSet<string>(PressCoach.TopicNames(),StringComparer.Ordinal);
 // A follow-up may link only to a reviewed neighbouring concept.
 static readonly string[] Links={
  "ppi size vector crop preview printscale qr","bleed size crop mirror native white mark preview","fonts vector overprint transparency pdfx",
  "color proof spot overprint pdfx material transparency","spot diecut fold material mark bleed","import units header edit size source name",
  "duplex multipage fold source name printscale","audit export batch fix preview ppi mark","guide privacy import preview audit","qr printscale crop fold proof"
 };
 static readonly string SystemPrompt="你是印前知识库检索器，只接收固定主题信号，不看文件，也不判断质量。"+
  "可用主题： "+String.Join("；",Lexicon.Select(x=>x.Split(':')[0]+"="+x.Split(':')[1].Split(' ')[0]))+"。"+
  "从 candidates 中选择与意图最匹配、最具体的主题 topic；只有一个候选时必须照用。"+
  "从可用主题中挑一个最有帮助的下一步检查 next，必须与 topic 不同。分辨率优先关联尺寸；导出受阻优先整批检查。"+
  "next 须与 topic 在同一关联组，每组以分号分隔："+String.Join("；",Links)+"。"+
  "只输出两个键的 JSON 对象。示例：{\"topic\":\"ppi\",\"next\":\"size\"}。不要返回任何说明、文本、数值或指令。";
 internal static string[] Candidates(string question){
  if(String.IsNullOrWhiteSpace(question)||question.Length>240)return new string[0];
  string q=question.ToLowerInvariant();
  var labels=new List<string>();
  string prior=PressCoach.Topic(q);
  if(Legal.Contains(prior))labels.Add(prior);
  foreach(string row in Lexicon){
   var p=row.Split(':');
   if(Legal.Contains(p[0])&&!labels.Contains(p[0])&&p[1].Split(' ').Any(t=>q.Contains(t)))labels.Add(p[0]);
  }
  return labels.Take(6).ToArray();
 }
 public static bool ValidKey(string key){return key!=null&&Regex.IsMatch(key,@"\Ask-[A-Za-z0-9_-]{16,160}\z",RegexOptions.CultureInvariant);}
 static string Field(J o,string key){
  object v;return o!=null&&o.TryGetValue(key,out v)?v as string:null;
 }
 static FlashPlan Invalid(){return FlashPlan.Fail("模型结果未通过校验");}
 static FlashPlan Decode(string text,string[] options){
  try{
   var js=new JavaScriptSerializer{MaxJsonLength=65536,RecursionLimit=12};
   var data=js.DeserializeObject(text) as J;
   string model=Field(data,"model");
   if(model==null||!Regex.IsMatch(model,@"\A(deepseek-flash|deepseek-v4\.1-flash(-[0-9]{4,8})?)\z",RegexOptions.CultureInvariant|RegexOptions.IgnoreCase))return Invalid();
   var choices=data["choices"] as object[];
   if(choices==null||choices.Length!=1)return Invalid();
   J c=choices[0] as J;
   if(Field(c,"finish_reason")!="stop")return Invalid();
   string raw=Field(c["message"] as J,"content");
   if(String.IsNullOrWhiteSpace(raw)||raw.Length>256)return Invalid();
   // No duplicate fields, markdown, numbers, free text or extra fields.
   if(!Regex.IsMatch(raw,@"\A\s*\{\s*""(topic|next)""\s*:\s*""[a-z]+""\s*,\s*""(topic|next)""\s*:\s*""[a-z]+""\s*\}\s*\z",RegexOptions.CultureInvariant))return Invalid();
   J obj=js.DeserializeObject(raw) as J;
   string topic=Field(obj,"topic"), next=Field(obj,"next");
   if(obj.Count!=2||!options.Contains(topic)||!Legal.Contains(next)||topic==next)return Invalid();
   if(!Links.Any(g=>g.Split(' ').Contains(topic)&&g.Split(' ').Contains(next)))return Invalid();
   return new FlashPlan{Topic=topic,Next=next};
  }catch(Exception){return Invalid();}
 }
 static string ErrorCode(int status){
  switch(status){
   case 400:case 422:return "接口参数未被接受";
   case 401:case 403:return "密钥或账户权限无效";
   case 402:return "账户可用余额不足";
   case 429:return "请求频繁，请稍后再试";
   default:return "接口暂不可用";
  }
 }
 public static async Task<FlashPlan> AskAsync(string question,string key,CancellationToken cancel,HttpMessageHandler mock=null){
  if(!ValidKey(key))return FlashPlan.Fail("请检查密钥格式");
  if(cancel.IsCancellationRequested)return FlashPlan.Fail("已取消");
  string[] options=Candidates(question);
  if(options.Length==0)return FlashPlan.Fail("未识别到印前主题");
  try{
   if(mock==null)System.Net.ServicePointManager.SecurityProtocol=System.Net.SecurityProtocolType.Tls12;
   var request=new {
    model=Model,stream=false,max_tokens=100,temperature=0,
    thinking=new {type="disabled"},response_format=new {type="json_object"},
    messages=new[]{new {role="system",content=SystemPrompt},new {role="user",content="candidates: "+String.Join(",",options)}}
   };
   string body=new JavaScriptSerializer().Serialize(request);
   using(var timeout=CancellationTokenSource.CreateLinkedTokenSource(cancel))
   using(var client=new HttpClient(mock??new HttpClientHandler{AllowAutoRedirect=false,UseCookies=false,UseDefaultCredentials=false},true))
   using(var message=new HttpRequestMessage(HttpMethod.Post,Endpoint)){
    timeout.CancelAfter(12000);client.Timeout=TimeSpan.FromSeconds(13);client.MaxResponseContentBufferSize=65536;
    message.Headers.Authorization=new AuthenticationHeaderValue("Bearer",key);
    message.Content=new StringContent(body,Encoding.UTF8,"application/json");
    using(var reply=await client.SendAsync(message,HttpCompletionOption.ResponseContentRead,timeout.Token).ConfigureAwait(false)){
     if(timeout.IsCancellationRequested)return FlashPlan.Fail("连接超时或已取消");
     if((int)reply.StatusCode!=200)return FlashPlan.Fail(ErrorCode((int)reply.StatusCode));
     if(reply.Content==null)return Invalid();
     byte[] bytes=await reply.Content.ReadAsByteArrayAsync().ConfigureAwait(false);
     if(bytes.Length>65536)return Invalid();
     return Decode(new UTF8Encoding(false,true).GetString(bytes),options);
    }
   }
  }catch(OperationCanceledException){return FlashPlan.Fail(cancel.IsCancellationRequested?"已取消":"连接超时");}
  catch(Exception){return FlashPlan.Fail("连接失败，请检查网络");}
 }
}

// This store is outside the project and is never read by --capture.
internal static class FlashStore {
 internal static string Load(string file){
  try{
   if(!File.Exists(file)||new FileInfo(file).Length>8192)return "";
   byte[] raw=ProtectedData.Unprotect(File.ReadAllBytes(file),null,DataProtectionScope.CurrentUser);
   try{string key=Encoding.UTF8.GetString(raw);return FlashGateway.ValidKey(key)?key:"";}
   finally{Array.Clear(raw,0,raw.Length);}
  }catch(Exception){return "";}
 }
 internal static bool Save(string file,string key){
  try{
   if(String.IsNullOrEmpty(key)){if(File.Exists(file))File.Delete(file);return !File.Exists(file);}
   if(!FlashGateway.ValidKey(key))return false;
   Directory.CreateDirectory(Path.GetDirectoryName(file));
   byte[] raw=Encoding.UTF8.GetBytes(key);
   try{File.WriteAllBytes(file,ProtectedData.Protect(raw,null,DataProtectionScope.CurrentUser));}
   finally{Array.Clear(raw,0,raw.Length);}
   return Load(file)==key;
  }catch(Exception){return false;}
 }
}
