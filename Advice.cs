using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Job = System.Collections.Generic.Dictionary<string,object>;

// Offline intent classifier + measured facts. No model files, network or user training log.
// The classifier selects a topic, never a pass/fail decision or a measurement.
public static class PressCoach
{
    private static class Topics
    {
        // One labeled training utterance per |. Separate short concepts help with terse questions.
        private static readonly string[] Corpus = {
            "ppi:分辨率|图片分辨率太低|像素|多少像素才够印|图片模糊不清晰|有效PPI低于标准|最低PPI|PPI|PPI不足|PPI不达标|DPI|高清原稿|提高印刷清晰度|印刷清晰度|提升清晰度|印出来会糊吗|低清图片怎么办|位图尺寸|图像素够不够|像素够印吗|清晰度够吗|图像素不足|图片需要多大|放大几倍",
            "vector:矢量|矢量图没有PPI|为什么没有分辨率|纯矢量稿|位图数量是零|PPI为空|PPI是空白|PPI是空值|PPI不显示|没有位图|分辨率是空白",
            "bleed:出血|出血是干什么用的|出血量|出血有什么用|出血的作用|单边出血怎么填|加几毫米出血|四边出血|怎么加出血|出血框|出血区画面覆盖|预留出血|出血要留多少|出血预留|留几毫米|出血设置|留多少出血|bleedbox|零出血",
            "size:PDF尺寸|PDF成品大小|成品宽高|规格|尺寸不对|页面更大|成品框|宽度|高度|页面尺寸|成品尺寸|整页大小|纸张尺寸|trimbox|mediabox|尺寸设置|为何大一圈",
            "crop:裁掉|贴边|被切掉|裁去一轴|文字被裁了|裁切风险|等比铺满|安全距离|安全线|安全区|安全边距|预留安全边距|安全边距有多大|安全边距怎么设|裁切安全边|字离边缘多远|安全边距留多少|切到二维码|会不会裁到主体|文字太靠边|画面裁去较多|画面被截断|留白|边缘不完整|裁剪比例|缩放比例",
            "mirror:镜像|镜像出血|镜像延伸效果|文字镜像重复|边缘重复|反射出来的线条|镜像有风险吗",
            "native:原有出血|自带出血|原生出血|保留出血|已经有出血|已含出血|原稿出血不足或成品比例变动|原稿没有明确成品框|原稿缺少足量原生出血|重复加出血",
            "white:白边|出血区疑似白边|印出来有白条|白色缝隙|白底露出来了|有一圈白线",
            "color:色彩|色差怎么处理|色差|颜色|偏色|转色|RGB|CMYK|色彩空间|原稿和成品颜色差异|颜色区别|为什么有两种颜色模式|混合色彩|颜色不准|矢量色彩空间需人工核对|四色印刷|印刷色",
            "fonts:字体|嵌入字体|未嵌入|转曲|文字变形|缺字|换字体|乱码|字体丢失|字体嵌入率|字体缺失|找不到字体|印刷字体需要转曲吗|字体版权|字库|字体不全|缺少字体|未找到可嵌入的中文字体|物料信息包含字体缺失的字符",
            "mark:裁切线|裁线|裁切标记|十字线|角线|对齐裁切线|裁切线在哪里|核查四角|黑短线|裁切线条数",
            "material:材质|材质标注|纸张|用什么纸|物料名称与材质|印刷材料|材料怎么改|标签|标注在哪里|改克重|铜版纸|缺少匹配的物料编号或材质标注",
            "name:编号|物料编号重复|编号重复|命名规则|文件命名|如何命名|重名|编号冲突|编号格式|成品文件名|输出文件名|有效的唯一物料编号",
            "source:未找到文件|源文件|设计稿格式|文件名不匹配|找不到设计稿|核对文件名或设计稿目录|支持哪些图片|设计稿文件夹|PSD|EPS|SVG|CDR|AI格式|PS文件|PSD文件导入|导入自己的PSD原稿|导入PSD|PSD能直接导入吗|设计稿加密|PDF有密码|加密PDF|PDF加密|破损PDF|PDF损坏|设计稿打不开|文件格式要求|支持PSD吗|AI文件|源稿原图限制|原稿太大|源文件格式要求|文件不存在|单页PDF|文件被占用|加密文件|源文件列填写单个文件名",
            "import:尺寸表|Excel|导入|表格要求|导入表格|模板|XLSX|CSV|怎么填表|支持什么表格|尺寸表怎么做|导入任务|字段|列名|尺寸表读取失败|导入自己的设计稿",
            "guide:新手|第一次使用|上手|用法|首次使用|软件功能|有哪些功能|操作流程|使用步骤|从哪里开始|如何开始|怎么用|使用教程|如何操作|引导|教我操作|入门",
            "edit:调整参数|修改参数|调整尺寸|更改尺寸|改尺寸|复检|刷新|重新检查|保存修改|会改原稿吗|写回原表|重读表格|撤销修改",
            "preview:预览|设计效果|效果图|框线|粉色线|蓝色框|裁后效果|模拟裁切|放大查看|预览缩放|双击复位|画面平移|虚线|原稿对比",
            "batch:整批|这批|整批有问题吗|全部通过了吗|整批能导出吗|多少件有问题|一共几件|哪几份有问题|现在可以导出吗|是否可以导出|能出印刷文件了吗|可以交付吗|通过率|能印吗|可以送印了吗|还有几项异常|批次状态|批量导出|所有成品都能提交吗|整批能否提交|全部交付|所有物料都通过了吗|统计|能否导出|为什么导出不了|不能导出|无法导出|导出失败|为什么不能导出|怎么导出不了|导不出来|不允许导出|不让导出|禁止导出|暂时不允许导出|导出按钮是灰色的",
            "export:导出|导出步骤|生成PDF|怎么出印刷文件|输出路径|成品目录|质检报告|保存在哪里|导出到哪里|文件在哪|下载成品|打包交付|怎么导出PDF|生成文件在哪里",
            "fix:修复|诊断|这件有问题吗|有问题|建议|检查一下|风险|哪里有问题|怎么解决|为什么报错|异常|警告|警示|阻断|检查不通过|下一步|怎么办|给点建议|预检结果|怎么处理",
            "privacy:隐私|保密|上传|设计稿上传到服务器了吗|会上传原稿吗|联网|离线|外传|设计稿安全吗|设计稿会外传|原稿会传给云端吗|原稿外传|提问原文会上传吗|Flash|DeepSeek|AI助手|本地隐私|AI隐私|数据安全|本地运行|泄露|会发到云端吗|AI助手原理|大模型|使用什么模型|你是谁|你能做什么",
            "pdfx:PDF/X|PDFX|PDF/X-1a|PDF/X-4|输出意图|印厂要求PDFX|印刷交付标准|交付标准PDF|PDF印刷标准|印前标准认证|PDF/X合规|PDFX校验|X1A|X4标准|符合交付规范吗",
            "proof:ICC|色彩配置文件|打样|印前打样|色彩管理|软打样|数码打样|打样对色|实物校样|校色|色样|看样|印刷打样|样张|显示器校准|屏幕和纸上颜色不一样|ICC配置文件|怎么选ICC|打样时怎么核对颜色",
            "spot:专色|烫金|烫银|烫印|烫金版|工艺版|UV工艺|局部UV|局部上光|局部光油|白墨|白版|专色通道|单独出专色版|Pantone|潘通色|金属墨|特殊工艺|烫金文件如何交付",
            "diecut:刀线|刀模|模切|异形裁切|异形刀版|切割线|折痕线|压痕线|刀模线|刀线稿|模切版|刀线怎么画|刀线和裁切线有什么区别|异形贴纸怎么裁",
            "overprint:叠印|套印|黑版|黑色叠印|白色叠印|小黑字|纯黑|单黑|四色黑|富黑|大面积黑|黑墨|挖空|分色预览|叠印预览|黑色文字|K版|黑字用什么黑|overprint|总墨量",
            "fold:折页|折页注意事项|三折页成品宽高|成品尺寸三折页|三折页|对折页|折痕|折线|折叠|折手|折页展开尺寸|风琴折|包心折|折页顺序|折页尺寸怎么填|折页怎么排版|折页方向|折页展开图",
            "duplex:双面|正反面|反面|正面背面|正面和背面|正面和反面|双面印刷|长边翻转|短边翻转|翻面方向|正反套准|背面倒了|双面怎么交付",
            "multipage:多页|PDF有几页|PDF多页直接导入|好几页|多页PDF|有多页怎么办|多页文件|每页分别导出|拆分页面|拆页|合并多页|只接受单页PDF请先将每页分别导出|多个页面|页码顺序|页数限制|画册|一本书|骑马钉|拼版|单个文件有两页|多页设计稿支持吗",
            "printscale:打印比例|缩放打印|打印缩放|实际大小|实际尺寸打印|适合页面|缩小至可打印区域|适配纸张|打印|打印百分之百吗|打印按原大|打印比例设置|打印出来尺寸小了|打印尺寸不准|打印怎么设置|打印设置|打印缩小|打印出来变小|打印时需不需要缩放|原尺寸打印|打印放大|等比例打印",
            "qr:二维码|扫码|QR码|qrcode|QR|二维码印多大|二维码留白|二维码留安全边距|二维码多大安全边距|二维码安全边距|二维码扫不出来|二维码清晰度|二维码的静区|扫码测试|条形码|手机扫不出来|扫码距离|能扫出来吗",
            "transparency:透明|透明度|透明背景|透明底|透明通道|透明PNG|PNG透明背景|底色|透明叠加|透明拼合|扁平化|半透明|阴影|蒙版|透明效果|透明图层|原图含透明通道请确认出血边缘和底色",
            "header:表头|表头怎么写|表头无法识别|没找到表头|模板表头|表头第几行|表头行|字段别名|找不到表头|工作表|工作簿|合并单元格|表头放在哪一行|物料尺寸工作表|公式不识别|列顺序",
            "units:单位|单位换算|毫米厘米|厘米|毫米|cm|mm|尺寸单位|宽高单位|单位是厘米吗|能用厘米吗|厘米怎么填|英寸|米和毫米|规格怎么写|宽高合并|宽乘高|尺寸表支持厘米吗",
            "audit:质检规则|预检规则|质检标准|预检项目|质检检查哪些内容|检查了哪些项目|质检对照|实测值|逐件实测|误差范围|允许偏差|容差|质检明细|预检依据|回读检查|源文件对照|原稿和成品如何核对|核对原稿和质检报告|质检报告对照|核对成品和源稿是否一致|源文件哈希|SHA256|文件指纹|源文件被改动|原稿已变化|尺寸表已变化|预览文件已变化|原稿指纹|哈希值|指纹校验|预检都检查什么|检查标准|验收标准"
        };
        private sealed class Example
        {
            public string Topic;
            public Dictionary<string,double> Vec;
        }

        private static readonly Dictionary<string,double> Idf = new Dictionary<string,double>();
        private static readonly List<Example> Train = new List<Example>();
        private static readonly Regex PdfX = new Regex(@"pdf[\s/／-]*x(?:\s*[-‐−]?\s*(?:[1-6]|１|４)[ab]?)?",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        private static readonly Regex Tokens = new Regex(@"[a-z]+|[\u3400-\u9fff]+");
        private static readonly Regex Fillers = new Regex("在哪里|在哪儿|请问|干嘛|指导我|麻烦|帮我|一下|为什么|怎么|如何|能不能|可不可以|这一份|这份|这个|这张|当前|我的|需要|多少|应该|哪些|什么|的|呢|吗|啊|了");

        private static Dictionary<string,double> Features(string text)
        {
            var v = new Dictionary<string,double>();
            foreach (Match run in Tokens.Matches(Fillers.Replace(PdfX.Replace(text.ToLowerInvariant(),"pdfx").Replace("怎么用","用法").Replace("如何使用","用法"),"")))
            {
                string s = run.Value;
                if (s[0] < 128) { v[s] = 1.3; continue; }
                for (int n=1;n<=3;n++)
                    for (int i=0;i+n<=s.Length;i++)
                        v[s.Substring(i,n)] = n==1 ? .32 : (n==2 ? 1 : 1.15);
            }
            return v;
        }

        // Train once on first use. Binary TF, smoothed IDF, L2-normalized documents.
        static Topics()
        {
            foreach (string group in Corpus)
            {
                var fields=group.Split(':');
                foreach (string sample in fields[1].Split('|'))
                {
                    var v=Features(sample);
                    if (v.Count==0) continue;
                    Train.Add(new Example{Topic=fields[0],Vec=v});
                    foreach (string key in v.Keys)
                    {
                        double n;
                        Idf.TryGetValue(key,out n);
                        Idf[key]=n+1;
                    }
                }
            }
            foreach (string key in Idf.Keys.ToArray())
                Idf[key] = 1+Math.Log((1.0+Train.Count)/(1+Idf[key]));
            foreach (var ex in Train) Normalize(ex.Vec);
        }

        private static void Normalize(Dictionary<string,double> v)
        {
            double sum=0;
            foreach (var k in v.Keys.ToArray())
            {
                double weight;
                if (!Idf.TryGetValue(k,out weight)) { v.Remove(k); continue; }
                v[k] *= weight;
                sum+=v[k]*v[k];
            }
            if (sum>0)
                foreach (var k in v.Keys.ToArray()) v[k]/=Math.Sqrt(sum);
        }

        private static double Cosine(Dictionary<string,double> q, Example ex)
        {
            double score=0;
            bool phrase=false;
            foreach (var x in ex.Vec)
            {
                double value;
                if (!q.TryGetValue(x.Key,out value)) continue;
                if (x.Key.Length>=2) phrase=true;
                score+=x.Value*value;
            }
            return phrase ? score : 0;
        }

        public static string[] Names()
        {
            // Internal states like "summary" must never be selectable by a caller.
            return Corpus.Select(line=>line.Split(':')[0]).ToArray();
        }

        public static string Predict(string text)
        {
            if (String.IsNullOrWhiteSpace(text)) return "";
            var q=Features(text.Length>240 ? text.Substring(0,240) : text);
            int terms=q.Count(kv=>kv.Key.Length>=2); Normalize(q);
            if (q.Count==0 || (terms>=9 && q.Count(kv=>kv.Key.Length>=2)*9<terms && !q.Keys.Any(key=>key[0]<128))) return "";
            var neighbors=Train.Select(ex=>new {ex.Topic, Score=Cosine(q,ex)})
                .Where(p=>p.Score>.11).OrderByDescending(p=>p.Score).Take(5).ToList();
            if (neighbors.Count==0 || neighbors[0].Score<.23) return "";
            var votes=neighbors.GroupBy(p=>p.Topic)
                .Select(g=>new {Topic=g.Key, Vote=g.Sum(p=>p.Score*p.Score)})
                .OrderByDescending(g=>g.Vote).ToList();
            if (votes.Count>1 && votes[0].Vote<1.18*votes[1].Vote) return "";
            return votes[0].Topic;
        }
    }

    public static string[] TopicNames() { return Topics.Names(); }
    public static string Topic(string question) { return Topics.Predict(question); }

    // Generic, non-user examples. Never return actual artwork, filenames or measured values.
    public static string ExampleFor(string topic)
    {
        switch (topic)
        {
            case "ppi": return "需要多少像素？";
            case "vector": return "为什么矢量图没有 PPI？";
            case "bleed": return "出血怎么设置？";
            case "size": return "怎样看成品尺寸？";
            case "crop": return "会裁掉文字吗？";
            case "mirror": return "镜像延伸有什么风险？";
            case "native": return "如何保留原有出血？";
            case "white": return "出血区疑似白边怎么办？";
            case "color": return "为什么有 RGB？";
            case "fonts": return "有字体未嵌入怎么办？";
            case "mark": return "裁切线在哪里？";
            case "material": return "材质标注在哪里？";
            case "name": return "物料编号怎么填？";
            case "source": return "支持哪些设计稿格式？";
            case "import": return "如何导入尺寸表？";
            case "guide": return "新手如何上手？";
            case "edit": return "怎么调整参数？";
            case "preview": return "如何预览裁后效果？";
            case "batch": return "这批能导出吗？";
            case "export": return "导出到哪里？";
            case "fix": return "怎么修复？";
            case "privacy": return "设计稿会外传吗？";
            case "pdfx": return "印厂要求 PDF/X-4 怎么办？";
            case "proof": return "打样怎么选 ICC 配置文件？";
            case "spot": return "烫金专色版怎么交付？";
            case "diecut": return "刀线和裁切线有什么区别？";
            case "overprint": return "黑色文字要叠印吗？";
            case "fold": return "三折页展开尺寸怎么填？";
            case "duplex": return "双面印刷怎么交付？";
            case "multipage": return "多页 PDF 如何拆页？";
            case "printscale": return "打印时需不需要缩放？";
            case "qr": return "二维码扫不出来怎么办？";
            case "transparency": return "透明背景怎么处理？";
            case "header": return "没找到表头怎么办？";
            case "units": return "尺寸单位能用厘米吗？";
            case "audit": return "预检都检查什么？";
            default: return "";
        }
    }

    private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    private static string Field(Job j,string key)
    {
        object value;
        return j!=null && j.TryGetValue(key,out value) ? Convert.ToString(value,Inv) ?? "" : "";
    }
    private static string Clip(string text, int length)
    {
        text=text.Replace('\r',' ').Replace('\n',' ').Trim();
        return text.Length>length ? text.Substring(0,length-1)+"…" : text;
    }
    private static double Number(Job j,string key)
    {
        double n;
        return double.TryParse(Field(j,key),NumberStyles.Float,Inv,out n) && !double.IsInfinity(n) && !double.IsNaN(n) ? n : 0;
    }
    private static string F(double n) { return n.ToString("0.##",Inv); }
    private static string Pair(double w,double h) { return F(w)+" × "+F(h); }
    private static string First(Job j,string key)
    {
        object value;
        if (j==null || !j.TryGetValue(key,out value) || value==null) return "";
        if (value is string) return ((string)value).Trim();
        var items=value as IEnumerable;
        if (items!=null)
            foreach (object item in items)
            {
                string s=Convert.ToString(item,Inv);
                if (!string.IsNullOrWhiteSpace(s)) return s.Trim();
            }
        return "";
    }
    private static bool Error(Job j) { return First(j,"errors")!=""; }
    private static bool Warn(Job j) { return First(j,"warnings")!=""; }
    private static bool Low(Job j)
    {
        double ppi=Number(j,"ppi");
        return ppi>0 && ppi+.001<Number(j,"minppi");
    }
    private static bool Measured(Job j)
    {
        return Number(j,"ppi")>0 || (Number(j,"marks")==8 && Field(j,"label")=="True");
    }
    private static string Status(Job j)
    {
        if (j==null) return "guide";
        string message=First(j,"errors");
        if (message=="" && Low(j)) return "ppi";
        if (message=="") message=First(j,"warnings");
        if (message!="")
        {
            string topic=Topics.Predict(message);
            switch (topic)
            {
                case "ppi": case "crop": case "white": case "mirror": case "native":
                case "fonts": case "name": case "material": case "color": case "size":
                case "source": case "mark": case "bleed": case "import":
                case "transparency": case "multipage": case "header": case "units": return topic;
                default: return "issue";
            }
        }
        if (!Measured(j)) return "waiting";
        if (Number(j,"fonts")>Number(j,"embedded")) return "fonts";
        if (Number(j,"crop")>=6) return "crop";
        if (Field(j,"strategy")=="镜像延伸") return "mirror";
        if (Field(j,"strategy")=="保留原有出血") return "native";
        if (Field(j,"color").Contains("RGB")) return "color";
        if (Number(j,"images")==0 && Number(j,"ppi")==0) return "vector";
        return "summary";
    }

    public static string Headline(Job j)
    {
        string status=Status(j);
        if (Low(j)) return "清晰度不足，先替换高清原稿";
        if (Error(j)) {
            if (status=="name") return "核对本行物料编号，确保编号唯一";
            if (status=="source") return "先核对源文件名和设计稿目录";
            if (status=="material") return "检查物料名称和材质栏";
            if (status=="multipage") return "先将多页文件拆为单页稿件";
            return "本件有阻断项，请修正后复检";
        }
        switch (status)
        {
            case "guide": return "从导入尺寸表和设计稿开始";
            case "waiting": return "等待本件预检数据，再核对结果";
            case "crop": return "先看裁后效果，确认文字未被切掉";
            case "white": return "放大检查出血区的背景覆盖";
            case "transparency": return "核对透明区域的底色和叠加效果";
            case "mirror": return "镜像延伸后，检查边缘是否重复";
            case "native": return "核对原稿出血与成品边界";
            case "color": return "送印前先确认印厂的色彩要求";
            case "vector": return "未检出位图，重点检查文字和细线";
            case "fonts": return "先核对字体嵌入和缺字风险";
            case "summary": return "本件预检通过，再核对裁后效果";
            default: return "本件有提示，请先人工核对";
        }
    }

    private static string Batch(List<Job> jobs)
    {
        if (jobs==null || jobs.Count==0) return "还没有可统计的预检结果。请先导入尺寸表与设计稿目录，等处理结束后再问「这批能导出吗？」。整批有任意一件阻断，都要先修复再导出。";
        int errors=jobs.Count(x=>Error(x)||Low(x));
        int warnings=jobs.Count(x=>!Error(x) && !Low(x) && Warn(x));
        string prefix="当前列表 "+jobs.Count+" 件，"+errors+" 件阻断，另有 "+warnings+" 件提示。";
        if (errors>0)
        {
            var first=jobs.First(x=>Error(x)||Low(x));
            string reason=First(first,"errors");
            string ids=String.Join("、",jobs.Where(x=>Error(x)||Low(x)).Take(3).Select(x=>Clip(Field(x,"id"),15)+(Field(x,"row")==""?"":"（第"+Field(x,"row")+"行）")));
            return prefix+"请检查 "+ids+(errors>3?" 等":"")+"。首项："+(reason==""?"清晰度不足":Clip(reason,46)).TrimEnd('。')+"。修正后复检，再导出。";
        }
        if (jobs.Any(x=>!Measured(x))) return prefix+"还有物料缺少完整的回读结果。请等待整批预检结束，查看是否有新增阻断，再确认是否导出。";
        return prefix+(warnings>0?"逐件打开提示，确认裁后效果及出血覆盖，处理后再继续。":"建议抽查贴边文字、二维码及色彩，核对印厂要求。")+"整批预检结束且没有阻断时，即可点右上角导出。";
    }

    private static string Resolution(Job j,double w,double h,double bleed)
    {
        double p=Number(j,"ppi"), min=Number(j,"minppi");
        if (min<30 || min>2400) return "请先在尺寸表核对「最低 PPI」，留空时按 300 检查。清晰度取决于位图像素和实际印刷尺寸；导入后再看有效 PPI，不要只改文件的 DPI 标签。";
        string pixels=(w>0 && h>0 && bleed>=0) ? "按含出血比例做整版图，至少 "+Pair(Math.Ceiling((w+2*bleed)*min/25.4-1e-8),Math.Ceiling((h+2*bleed)*min/25.4-1e-8))+" 像素。" : "";
        if (Measured(j) && p==0 && Number(j,"images")==0)
            return "本件未检出位图，矢量线条和文字不按 PPI 评估。"+(pixels!=""?"若另备 "+F(min)+" PPI 位图，"+pixels:"请先核对出血及成品尺寸，再以含出血的实际放置宽高估算整版像素。");
        string text=p>0 ? "最低实测 "+F(p)+" PPI，目标 "+F(min)+" PPI。" : "暂无实测值，目标 "+F(min)+" PPI。";
        if (Low(j)) text+="排版不变时，低清图的宽高像素各需约为原来的 "+F(Math.Ceiling(100*min/p)/100)+" 倍。";
        text+=pixels;
        return text+(Low(j)?"请换高清原稿后复检，单改 DPI 标签无效。":"按实际放置大小复检；只改 DPI 标签不会增加细节。");
    }

    // Keep both entry points behind the same local guards. The suggestion is an enum-like
    // tag only, not text to show, a score to trust or a request to change the current job.
    public static string Answer(Job j,List<Job> jobs,string question)
    {
        return GuidedAnswer(j,jobs,question,null);
    }

    private static string BadValue(Job j)
    {
        object errors;
        if (j==null || !j.TryGetValue("errors",out errors) || errors==null) return "";
        var list=errors as IEnumerable;
        if (errors is string || list==null) list=new object[]{errors};
        foreach (object err in list)
        {
            string s=Convert.ToString(err,Inv);
            if (!String.IsNullOrWhiteSpace(s) && Regex.IsMatch(s,@"(宽度|高度|单边出血|最低\s*PPI)\s*请填",RegexOptions.IgnoreCase)) return s;
        }
        return "";
    }

    public static string GuidedAnswer(Job j,List<Job> jobs,string question,string suggestedTopic)
    {
        bool auto=string.IsNullOrWhiteSpace(question);
        if (!auto && jobs!=null)
        {
            question=question.Trim();
            foreach (Job other in jobs)
            {
                string id=Field(other,"id");
                if (id=="" || question.IndexOf(id,StringComparison.OrdinalIgnoreCase)<0) continue;
                if (id.Length<3 && !Regex.IsMatch(question,@"(编号|物料)\s*[:：]?\s*"+Regex.Escape(id),RegexOptions.IgnoreCase)
                    && !Regex.IsMatch(id,@"^(?:[A-Za-z]\d?|\d[A-Za-z])$")) continue;
                if (!Regex.IsMatch(question,@"(?<![a-zA-Z0-9_-])"+Regex.Escape(id)+@"(?![a-zA-Z0-9_-])", RegexOptions.IgnoreCase|RegexOptions.CultureInvariant)) continue;
                if (j==null) return "请先在左侧选择 "+Clip(id,22)+"，再核对该物料的预检值。未选中物料时，只能给出通用印前建议。";
                if (!String.Equals(id,Field(j,"id"),StringComparison.OrdinalIgnoreCase))
                    return "当前查看的是 "+Clip(Field(j,"id"),22)+"。请先在左侧选择 "+Clip(id,22)+"，再对这件物料提问，避免套用其他稿件的结果。";
            }
        }
        if (!auto)
        {
            // Do not feed a selected SKU or unrelated row number to the intent model.
            string selected=Field(j,"id");
            if (selected.Length>=3 && question.IndexOf(selected,StringComparison.OrdinalIgnoreCase)>=0)
                question=Regex.Replace(question,@"(?<![a-zA-Z0-9_-])"+Regex.Escape(selected)+@"(?![a-zA-Z0-9_-])"," ",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
            var requested=Regex.Match(question,@"(?:物料(?:编号)?|编号)\s*[：:]?\s*([a-zA-Z]{1,12}[-_]\d{1,12})(?![a-zA-Z0-9_-])");
            if (requested.Success)
                return "当前选中项与提问中的编号不一致。请先核对尺寸表，选中对应物料后再提问，避免使用其他稿件的预检数据。";
        }
        string topic=auto ? "fix" : Topic(question);
        bool blocked=Error(j) || Low(j);
        if (blocked && (jobs==null || !jobs.Any(x=>(Error(x)||Low(x)) && Field(x,"id")==Field(j,"id"))))
        {
            // A partial batch must not hide an error already present on the selected item.
            jobs=jobs==null ? new List<Job>() : new List<Job>(jobs);
            jobs.Add(j);
        }
        if(!auto && Regex.IsMatch(question,"导出不了|导不出|无法导出|不能导出|导出失败|导出不成功|没法导出|不允许导出|禁止导出|不让导出|不可以导出|导出.*灰色")) {
            if(jobs!=null && jobs.Any(x=>Error(x)||Low(x)))return Batch(jobs);
            return Batch(jobs)+"若仍导出失败，请看报错，检查文件是否有改动、被占用，或目录是否可写。";
        }
        bool anyBlocked=blocked || (jobs!=null && jobs.Any(x=>Error(x)||Low(x)));
        if (!auto && (topic=="batch" || Regex.IsMatch(question,@"(这批|整批|全批|批次|批量|所有物料|所有成品|全都|全部).{0,16}(导出|交付|送印|通过|阻断|异常|有问题|有错|出片|提交)")))
            return Batch(jobs);
        if (!auto && anyBlocked && (topic=="export" || Regex.IsMatch(question,@"(可以|允许|能否|能不能|可否).{0,6}(导出|交付|送印|出片)")))
            return Batch(jobs);
        string invalid=BadValue(j);
        if (invalid!="")
            return (Field(j,"row")==""?"尺寸表：":"尺寸表第 "+Field(j,"row")+" 行：")+Clip(invalid,50)+"。请在「调整参数」补齐数据或修正尺寸表并复检，暂不按占位值计算尺寸和像素。";
        if (!auto && !blocked && (topic!="fix" || !Warn(j)) && topic!="privacy" && topic!="export"
            && !String.IsNullOrEmpty(suggestedTopic) && TopicNames().Contains(suggestedTopic,StringComparer.Ordinal))
            topic=suggestedTopic;
        if (topic=="batch" || (topic=="export" && anyBlocked)) return Batch(jobs);
        if (topic=="" && blocked) topic="fix";
        bool diagnostic=topic=="fix";
        if (topic=="") return "我还没把这句话对应到具体的印前问题。请一次问一个主题，例如「需要多少像素？」「出血怎么设置？」或「这批能导出吗？」。建议只依据本机预检数据。";
        if (diagnostic) topic=j==null && jobs!=null && jobs.Count>0 ? "batch" : Status(j);
        string note=First(j,"errors");
        if (note=="") note=First(j,"warnings");
        if (Error(j) && !Measured(j) && Field(j,"proof")=="" && new[]{"crop","preview","mark","white","mirror","native","fonts","color","qr","transparency"}.Contains(topic))
            return "本件暂时没有可核对的预览。先处理："+Clip(note,58).TrimEnd('。')+"。请核对本行输入和源文件，复检通过后再看裁后效果。";
        string answer=Respond(j,jobs,topic);
        if (!auto && topic=="audit" && Regex.IsMatch(question,"指纹|哈希|SHA|变化|改动|一致",RegexOptions.IgnoreCase))
            answer="导出前会分别核对尺寸表、原稿及预览 PDF 的 SHA-256 指纹是否与预检时一致。源稿和成品本就不同，别把两者的指纹直接比较。若更换文件，请重新预检并人工核对画面。";
        if (blocked && !diagnostic && !(topic=="ppi" && Low(j)))
            return "本件仍有阻断："+(Error(j)?Clip(note,34).TrimEnd('。'):"有效分辨率不足")+"。"+answer;
        if (diagnostic && note!="" && !(topic=="ppi" && Low(j)))
            answer=(Error(j)?"先处理：":"请核对：")+Clip(note,39).TrimEnd('。')+"。"+answer;
        return answer;
    }

    private static string Respond(Job j,List<Job> jobs,string topic)
    {
        string strategy=Clip(Field(j,"strategy"),12);
        double w=Number(j,"w"),h=Number(j,"h"),b=Number(j,"bleed"),crop=Number(j,"crop");
        bool measured=Measured(j), sized=w>0 && h>0;
        string way=strategy=="" ? "" : "出血方式为「"+strategy+"」。";
        string color=Clip(Field(j,"color"),22);
        string material=Clip(Field(j,"material"),22);
        string box=sized?"目标成品 "+Pair(w,h)+" mm，单边 "+F(b)+" mm，含出血 "+Pair(w+2*b,h+2*b)+" mm。":"";
        switch (topic)
        {
            case "batch": return Batch(jobs);
            case "ppi": return Resolution(j,w,h,b);
            case "vector":
                if (Number(j,"ppi")>0) return "本件检出位图，最低有效分辨率 "+F(Number(j,"ppi"))+" PPI。PDF 可混合矢量和位图；请在源稿核对嵌入图片的像素，文字与线条尽量保留矢量。";
                return (measured?"本件未检出位图，PPI 不适用。":"没有位图实测值时，请先确认预检是否完成。")+"矢量文字与线条不靠像素判断清晰度。请放大核对细线、文字及裁后边缘，再检查字体是否嵌入。";
            case "bleed":
                return box+"出血是为裁切偏差预留的画面。按印厂要求填单边毫米数，宽高只填裁后尺寸。背景铺至粉色框，重要内容留在蓝色框内，调整后复检。";
            case "size":
                return box+"成品看 TrimBox，含出血看 BleedBox。整页还留有裁切线和材质标注的空间。若尺寸不符，先查宽高顺序及毫米、厘米单位，再复检。";
            case "crop":
                return way+(strategy!=""?"单轴预计最多裁去 "+F(crop)+"%。":"")+"切到「裁后效果」对比「原稿」，放大核对文字和二维码。请按印厂安全边距把要点移到蓝框内，出血不是安全区。比例不同仍可能裁切。";
            case "mirror":
                return way+"镜像会把边缘反射到出血区，适合无文字的背景。请在「印刷稿」放大四边，查看是否重复了字、线条或人像；有重复就回源稿延展背景再复检。";
            case "native":
                return way+"原稿有明确的成品框、出血框，且比例匹配、四边余量够时，自动模式会优先保留出血。否则请对比原稿与裁后效果，必要时补足背景再导入。";
            case "white":
                return "在「印刷稿」打开框线，放大蓝色成品框与粉色出血框之间的区域。白色可能是设计留白；若是透明底或意外白缝，请在源稿将背景延伸至出血框，再重新预检。";
            case "color":
                return (color!="" && color!="—"?"本件色彩记录为 "+color+"。":"尚无完整色彩记录。")+"RGB 不一定是错误。先向印厂确认是否接收混合色彩；若要求全 CMYK，请按其指定的 ICC 配置在源稿转色，重新导出并打样核色。";
            case "fonts":
                return (measured?"回读字体嵌入 "+F(Number(j,"embedded"))+"/"+F(Number(j,"fonts"))+"。":"")+"嵌入计数也可能含标注字体，不代表没有缺字。请核对字形与换行，按许可嵌入或在副本转曲。若标注缺字，请检查本机中文字库和材质栏的特殊字符。";
            case "mark":
                return (measured?"本件识别到 "+F(Number(j,"marks"))+"/8 条裁切线。":"")+"在「印刷稿」放大四角，每角应有两条黑色短线，位于出血框外并对齐成品边。彩色预览框只作参考；若缺线，请复检后再交印。";
            case "material":
                return (material==""?"":"本件材质为「"+material+"」。")+"在尺寸表「材质」列填写纸张、克重或板材规格，限 60 字。工艺文字仅作标注，不会生成工艺版。导入后也可点「调整」修改并复检；请在印刷稿出血框外核对编号与标注。";
            case "name":
                return "点顶部「文件命名」，默认按编号、名称、成品尺寸、材质和单边出血命名。仅需 A-001.pdf 时选「仅物料编号」。自定义可拖动排序，表格优先可读取「输出文件名」。编号须唯一，前导零请用文本或 000 格式保存。";
            case "source":
                return "「源文件」只填文件名和后缀，不带路径。选定目录中须有同名的单页无密码 PDF、静态 PNG 或 JPG/JPEG。单文件上限 450 MB，单图上限 1.2 亿像素；其他格式请先在设计软件中另存。";
            case "import":
                return "点「导入任务」，选择 XLSX 或逗号分隔的 CSV 和本机设计稿目录。每行填物料编号、源文件（含后缀）、成品宽、成品高、单边出血、材质；宽高也可合写成「规格」，如 15×21cm。";
            case "edit":
                return "选中物料，点「调整」修改宽高、出血、材质或出血方式，再点「应用并复检」。调整仅对本次任务有效，不写回 Excel 或原稿；需要长期保留请同步修改尺寸表。";
            case "preview":
                return "切到「印刷稿」，点「显示框线」：蓝色是成品边界，粉色是出血边界。滚轮放大、拖动查看、双击复位。切到「裁后效果」核对文字、二维码是否完整。";
            case "export":
                return "等待整批预检结束，修复所有阻断并核对提示。点右上角导出，每次新建一个本地批次。导出前点「文件命名」核对整批名称。导出后点「打开成品目录」查看 PDF，或点「物料清单」「质检报告」「缩略图总览」逐项核对。";
            case "privacy":
                return "设计稿、尺寸表、预检实测值和提问原文始终留在本机。启用 DeepSeek V4.1 Flash 后，仅发送固定词库的意图或主题标签做知识检索。答复与数字由本机复核，模型不判定是否通过。关闭后全程离线。";
            case "pdfx":
                return "即使成品 PDF 通过预检，也不代表符合 PDF/X。先向印厂确认所需版本与输出条件，在设计软件按其要求导出。添加裁切线、标注或转色后，请用支持对应标准的印前工具检查最终文件的输出意图、字体和色彩。";
            case "proof":
                return (color!="" && color!="—"?"色彩记录："+color+"。":"")+"色彩空间名称不代表印刷效果。先向印厂索取适合纸张和工艺的 ICC 配置，在校准过的显示器软打样。关键品牌色建议按实际工艺打样，核准样张后再量产。";
            case "spot":
                return "先向印厂确认专色名称、分版方式和工艺文件格式。烫金、白墨或局部 UV 应按要求单独制版，核对套准及叠印设置。材质栏只印说明，不会自动生成工艺版；请在分色预览中逐版检查。";
            case "diecut":
                return "四角裁切线用于矩形裁切，不是异形刀线。请索取印厂刀模，按约定分层或分版，核对闭合切割路径、折痕和出血。用成品大小的样张试切，确认刀线不会误印在画面上。";
            case "overprint":
                return "细小黑字先确认印厂是否要求单黑 K 版，别把大面积黑底配方直接套给小字。按印厂规范设置叠印或挖空，在分色预览中开关各色版，重点检查白字消失、底色透出和总墨量。本工具不判定叠印。";
            case "fold":
                return "整张折页稿请按展开后的裁成尺寸填宽高，单边出血另填。折入页是否要缩窄取决于折法与纸厚，请向印厂要折线模板。避开折线安排小字、二维码，用等大纸样折一次确认页序。";
            case "duplex":
                return "正反面各做一份单页稿，分两行填表，使用不同编号，如 A-01-F 和 A-01-B。核对两面的成品尺寸和出血，与印厂确认长边或短边翻转。导出后成对交付，先试印一张核对方向和套准。";
            case "multipage":
                return "每行只接收单页设计稿。请在设计软件把多页 PDF 逐页导出，用有序且唯一的编号逐行登记，单批最多 200 件。画册先与印厂确认单页、跨页和装订顺序；本工具不自动拼版或合并。";
            case "printscale":
                return (sized?"目标成品 "+Pair(w,h)+" mm。":"")+"等大打样时，纸张要容纳整页标记，打印选「实际大小」或 100%，关闭「适合页面」和驱动自动缩放。打印后量裁切线之间的成品宽高，不要拿整张纸的尺寸比较。";
            case "qr":
                return "二维码四周保留码制要求的空白静区，整体放在印厂指定的安全边距内，避开裁切线和折痕。核对背景对比度，按实际尺寸和材质打样，在使用距离用多部手机试扫。本工具不解码或保证可扫。";
            case "transparency":
                return "透明区域会露出下方背景，白色预览不代表会印白墨。请在源稿核对底色、阴影和叠加效果，放大检查出血边缘。若印厂要求拼合透明度，请另存副本处理并打样；保留可编辑原稿。";
            case "header":
                return "表头放在前 40 行内，列名不要合并：物料编号、源文件、成品宽、成品高、单边出血、材质。XLSX 优先读「物料尺寸」表，否则读活动表，字段请放在前 48 列。公式请保存计算结果或粘贴为值。";
            case "units":
                return "表中无单位的数值默认按毫米，列名标 cm 时按厘米，也可在单元格写 15cm。宽高分列，或仅用「规格」列写 15×21cm。成品宽高不含出血，单边出血另列；请在预检里复核换算后的毫米数。";
            case "audit":
                return "先用原表核对编号、源文件和材质，再看物料清单的实测工作表：成品框和四边出血按 0.05 mm 容差回读，核对 8 条裁切线、框外标注及位图最低有效 PPI。预检不代替人工核对内容、色样和特殊工艺。";
            case "issue":
                return "先核对该行尺寸表和本地原件，检查文件是否可读、页数和扩展名是否正确。保存并关闭占用文件的软件，重新导入后查看预检结果，再决定是否送印。";
            case "waiting":
                return "本件尚缺完整的实测结果。请先等预检结束，再查看成品尺寸、四边出血和有效分辨率。若仍无结果，请核对源文件与尺寸表是否匹配后重新导入。";
            case "summary":
                return "最低有效分辨率 "+F(Number(j,"ppi"))+" PPI，达到 "+F(Number(j,"minppi"))+" PPI 目标。"+way+"单轴预计最多裁去 "+F(crop)+"%。请打开「裁后效果」核对文字、二维码与边缘，再看整批结果。";
            default:
                return "点「导入任务」选择尺寸表和本机设计稿目录。预检完成后点选物料，切到「裁后效果」核对边缘。修正阻断项，再导出整批 PDF。";
        }
    }
}
