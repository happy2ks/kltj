using System;
using System.IO;
using System.Drawing;
using System.Net;
using System.Text;
using System.IO.Packaging;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Reflection;
class Flow {
 static string dir=Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
 static string P(string f){return Path.Combine(dir,f);}
 static string[] names={"超市停车场入口","大门","西门"};
 static string[] header="接收时间,超市停车场入口进店,超市停车场入口出店,大门进店,大门出店,西门进店,西门出店,进店合计,出店合计,采集状态".Split(',');
 static int[,] font={        {28,54,99,99,107,107,99,99,54,28},        {12,28,60,12,12,12,12,12,12,63},        {62,99,3,6,12,24,48,96,99,127},        {62,99,3,3,30,3,3,3,99,62},        {6,14,30,54,102,127,6,6,6,15},        {127,96,96,96,126,3,3,3,99,62},        {28,48,96,96,126,99,99,99,99,62},        {127,99,3,3,6,12,24,24,24,24},        {62,99,99,99,62,99,99,99,99,62},        {62,99,99,99,63,3,3,3,6,60}};
 static string DigitRow(Bitmap b,int y,ref bool check){
 string s="";
 for(int x=1776;x<=1896;x+=24){
 int[] e=new int[20];int ink=0;
 for(int j=0;j<10;j++)for(int i=0;i<7;i++){
 Color c=b.GetPixel(x+3*i+1,y+3*j+1);int l=c.R+c.G+c.B;
 if(l<135||l>640)ink++;
 for(int k=0;k<20;k++)if(((font[k%10,j]&(64>>i))!=0)!=(k<10?l<135:l>640))e[k]++;
 }
 int n=0;for(int k=1;k<20;k++)if(e[k]<e[n])n=k;
 int a=e[n];Array.Sort(e);int gap=e[1]-a;
 if(ink<=3||(a>16&&s.Length>0))break;
 if(gap<3||(a>7&&(a>10||gap<12)))throw new Exception("数字模糊");
 if(a>7)check=true;s+=(n%10).ToString();
 }
 if(s=="")throw new Exception("未找到数字");return s;
 }
 static string ReadPic(Stream st,ref bool check){
 using(Bitmap b=new Bitmap(st)){
 if(b.Width!=1920||b.Height!=1080)throw new Exception("需要1920×1080画面");
 return DigitRow(b,6,ref check)+","+DigitRow(b,54,ref check);}
 }
 static string Fetch(string host,NetworkCredential cred,ref bool check){
 Uri u=new Uri("http://"+host+"/ISAPI/Streaming/channels/101/picture");
 HttpWebRequest q=(HttpWebRequest)WebRequest.Create(u);
 CredentialCache cc=new CredentialCache();cc.Add(u,"Digest",cred);
 q.Credentials=cc;q.Proxy=null;q.AllowAutoRedirect=false;q.Timeout=10000;q.ReadWriteTimeout=10000;
 using(WebResponse r=q.GetResponse())using(Stream st=r.GetResponseStream())return ReadPic(st,ref check);
 }
 static string ReadGate(string host,NetworkCredential cred){
 string last="",err="复核不一致";
 for(int a=0;a<3;a++){
 if(a>0)System.Threading.Thread.Sleep(600);
 try{bool check=false;string v=Fetch(host,cred,ref check);if(!check||last==v)return v;last=v;}
 catch(Exception ex){last="";err=ex.Message;if(err.Contains("401")||err.Contains("403"))break;}
 }throw new Exception(err);
 }
 static string[] Fields(string line){
 var list=new List<string>();bool quote=false;var s=new StringBuilder();
 for(int i=0;i<line.Length;i++){char c=line[i];if(c=='"'){if(quote&&i+1<line.Length&&line[i+1]=='"'){s.Append(c);i++;}else quote=!quote;}
 else if(c==','&&!quote){list.Add(s.ToString());s.Length=0;}else s.Append(c);}
 if(quote)throw new Exception("CSV 引号缺失");list.Add(s.ToString());return list.ToArray();
 }
 static StreamWriter Part(Package p,string path,string type){
 return new StreamWriter(p.CreatePart(new Uri(path,UriKind.Relative),"application/vnd.openxmlformats-officedocument.spreadsheetml."+type+"+xml",CompressionOption.Normal).GetStream(),new UTF8Encoding(false));}
 static void Row(StreamWriter w,string[] cells,bool title){
 w.Write("<row>");for(int i=0;i<cells.Length;i++){string v=cells[i];
 if(String.IsNullOrEmpty(v))w.Write("<c/>");
 else if(!title&&i>=2&&i<10){w.Write("<c><v>"+Int64.Parse(v)+"</v></c>");}
 else w.Write("<c t='inlineStr'><is><t>"+System.Security.SecurityElement.Escape(v)+"</t></is></c>");}w.Write("</row>");}
 static string reportNote="";
 static void InstallReport(string temp,string dest){
 if(!File.Exists(dest)){File.Move(temp,dest);return;}
 try{File.Replace(temp,dest,null);return;}
 catch(Exception ex){if(!(ex is IOException || ex is UnauthorizedAccessException || ex is NotSupportedException))throw;}
 if(!File.Exists(temp))throw new IOException("临时文件不可用，请重新同步。");
 try{
 // Some SMB shares allow ordinary writes but reject ReplaceFile.
 using(var src=File.OpenRead(temp))
 using(var target=new FileStream(dest,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){
 string backup=P("客流记录_更新前.bak");
 using(var old=new FileStream(backup,FileMode.Create,FileAccess.Write,FileShare.None)){
 target.CopyTo(old);old.Flush();}
 try{target.Position=0;src.CopyTo(target);target.SetLength(src.Length);target.Flush();}
 catch{using(var old=File.OpenRead(backup)){target.Position=0;old.CopyTo(target);target.SetLength(old.Length);target.Flush();}throw;}
 }
 reportNote="已使用兼容写入，上一版保存在 客流记录_更新前.bak。";
 }catch(Exception e){
 if(!(e is IOException || e is UnauthorizedAccessException || e is NotSupportedException))throw;
 string copy="客流记录_待同步_"+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")+".xlsx";
 File.Copy(temp,P(copy),false);
 reportNote="主表未更新，已生成完整副本 "+copy+"。请关闭所有电脑上的工作簿，检查文件写入权限，再运行 Sync.cmd。"+e.Message;
 pending=true;
 }
 }
 static bool pending=false;
 static void Report(){
 string temp=P(Guid.NewGuid().ToString()+".tmp"),dest=P("客流记录.xlsx");
 if(!File.Exists(P("counts.csv"))&&!File.Exists(P("gates.csv")))throw new Exception("暂无 CSV 数据");
 try{
 using(Package p=Package.Open(temp,FileMode.CreateNew,FileAccess.ReadWrite)){
 string rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships",ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
 using(var w=Part(p,"/xl/workbook.xml","sheet.main"))w.Write("<workbook xmlns='"+ns+"' xmlns:r='"+rel+"'><sheets><sheet name='客流记录' sheetId='1' r:id='r1'/></sheets></workbook>");
 Uri book=new Uri("/xl/workbook.xml",UriKind.Relative);
 p.CreateRelationship(book,TargetMode.Internal,rel+"/officeDocument");
 p.GetPart(book).CreateRelationship(new Uri("worksheets/sheet1.xml",UriKind.Relative),TargetMode.Internal,rel+"/worksheet","r1");
 using(var w=Part(p,"/xl/worksheets/sheet1.xml","worksheet")){
 w.Write("<worksheet xmlns='"+ns+"'><sheetViews><sheetView workbookViewId='0'><pane ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/></sheetView></sheetViews><cols><col min='1' max='2' width='15' customWidth='1'/><col min='3' max='4' width='24' customWidth='1'/><col min='5' max='10' width='14' customWidth='1'/><col min='11' max='11' width='32' customWidth='1'/></cols><sheetData>");
 Row(w,("日期,时间,"+String.Join(",",header,1,9)).Split(','),true);int count=1;
 foreach(string f in new[]{"counts.csv","gates.csv"}){
 if(!File.Exists(P(f)))continue;
 using(var r=new StreamReader(P(f),Encoding.UTF8)){
 string line=r.ReadLine();if(line==null)continue;
 while((line=r.ReadLine())!=null){if(line.Trim()=="")continue;
 string[] v=Fields(line),d=new string[11];
 if(v.Length<3||v[0].Length!=19||++count>1048576)throw new Exception("检查 "+f+" 行 "+count);
 d[0]=v[0].Substring(0,10);d[1]=v[0].Substring(11);
 if(f=="counts.csv"){d[2]=v[1];d[3]=v[2];d[10]=v[1]==""?"历史读取失败":"历史仅停车场入口";}
 else Array.Copy(v,1,d,2,9);
 Row(w,d,false);
 }}}
 w.Write("</sheetData><autoFilter ref='A1:K"+count+"'/></worksheet>");}}
 InstallReport(temp,dest);
 }finally{try{if(File.Exists(temp))File.Delete(temp);}catch(IOException){}catch(UnauthorizedAccessException){}}
 }

 static string Clock(int m){return (m/60).ToString("00")+":"+(m%60).ToString("00");}
 static int[] Schedule(){
    string v=Config("times");
    if(v=="")throw new Exception("请在 config.ini 中填写采集时间点 Times，例如 Times=10:00,12:00,15:00,18:00,20:00,23:00");
    var list=new List<int>();
    foreach(string s in v.Split(',')){
        string p=s.Trim();if(p=="")continue;
        int c=p.IndexOf(':'),h,m;
        if(c<0){if(!Int32.TryParse(p,out h)||h<0||h>23)throw new Exception("采集时间格式错误："+s);m=0;}
        else{
            if(!Int32.TryParse(p.Substring(0,c),out h)||!Int32.TryParse(p.Substring(c+1),out m))throw new Exception("采集时间格式错误："+s);
            if(h<0||h>23||m<0||m>59)throw new Exception("采集时间超出范围："+s);
        }
        list.Add(h*60+m);
    }
    if(list.Count==0)throw new Exception("请填写采集时间点 Times");
    list.Sort();
    return list.ToArray();
 }
 static DateTime Next(DateTime t){
    int[] a=Schedule();
    foreach(int m in a){DateTime d=t.Date.AddMinutes(m);if(d>=t)return d;}
    return t.Date.AddDays(1).AddMinutes(a[0]);
 }
 static DateTime First(DateTime now){
    DateTime minute=now.AddTicks(-(now.Ticks%TimeSpan.TicksPerMinute));
    return Next(minute);
 }
 static Action<string> ShowLine=delegate(string s){};
 static void Log(string s){
    string line=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"  "+s;
    try{File.AppendAllText(P("定时采集日志.txt"),line+Environment.NewLine,Encoding.UTF8);}
    catch{line+="（日志写入失败）";}
    ShowLine(line);
 }
 static string Config(string key){
    if(!File.Exists(P("config.ini")))return "";
    foreach(string line in File.ReadAllLines(P("config.ini"),Encoding.UTF8)){
        int i=line.IndexOf('=');if(i<1)continue;
        if(line.Substring(0,i).Trim().ToLowerInvariant()==key)return line.Substring(i+1).Trim();
    }
    return "";
 }
 static string[] ReadAll(){
    string user="",pwd="";
    foreach(string line in File.ReadAllLines(P("config.ini"),Encoding.UTF8)){
        int i=line.IndexOf('=');if(i<1)continue;
        string key=line.Substring(0,i).Trim().ToLowerInvariant();
        if(key=="username")user=line.Substring(i+1).Trim();
        if(key=="password")pwd=line.Substring(i+1);
    }
    if(user==""||pwd=="")throw new Exception("请填写 config.ini 中的账号和密码。");
    string[] cam={Config("ip1"),Config("ip2"),Config("ip3")};
    for(int n=0;n<3;n++)if(cam[n]=="")throw new Exception("请填写 config.ini 中的摄像机地址 IP"+(n+1)+"。");
    var cred=new NetworkCredential(user,pwd);
    string[] row=new string[10];
    row[0]=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss",System.Globalization.CultureInfo.InvariantCulture);
    bool[] blocked=new bool[3];
    int a=0,b=0;
    for(int round=0;round<3;round++){
        bool again=false;
        if(round>0){Log("30 秒后仅重试失败入口");System.Threading.Thread.Sleep(30000);}
        for(int i=0;i<3;i++){
            if(blocked[i]||row[1+2*i]!=null)continue;
            try{
                string[] pair=ReadGate(cam[i],cred).Split(',');
                a+=Int32.Parse(pair[0]);b+=Int32.Parse(pair[1]);
                row[1+2*i]=pair[0];row[2+2*i]=pair[1];
                Log(names[i]+"   进店 "+pair[0]+"   出店 "+pair[1]);
            }catch(Exception ex){
                Log(names[i]+"  "+ex.Message);
                blocked[i]=ex.Message.Contains("401")||ex.Message.Contains("403");
                if(!blocked[i])again=true;
            }
        }
        if(!again)break;
    }
    var missing=new List<string>();
    for(int i=0;i<3;i++)if(row[1+2*i]==null)missing.Add(names[i]);
    if(missing.Count==3)return null;
    if(missing.Count==0){row[7]=a.ToString();row[8]=b.ToString();row[9]="完整";}
    else row[9]=String.Join("、",missing.ToArray())+"未读到";
    return row;
 }
 static bool Recorded(string tag){
    string file=P("gates.csv");
    if(!File.Exists(file))return false;
    using(var r=new StreamReader(file,Encoding.UTF8)){
        string line=r.ReadLine();if(line==null)return false;
        if(String.Join(",",Fields(line))!=String.Join(",",header))throw new InvalidDataException("gates.csv 表头不匹配");
        while((line=r.ReadLine())!=null)if(line.Contains(tag))return true;
    }
    return false;
 }
 static readonly object copyLock=new object();
 static int version;
 [System.Runtime.InteropServices.DllImport("kernel32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode,SetLastError=true)]
 static extern bool MoveFileEx(string source,string target,int flags);
 static string Publish(string folder,byte[] data,int ticket){
    lock(copyLock){
        if(ticket!=System.Threading.Interlocked.CompareExchange(ref version,0,0))return "跳过旧版备份";
        if(!Directory.Exists(folder))return "共享目录不可用，跳过本次备份";
        string target=Path.Combine(folder,"客流记录.xlsx");
        string tmp=Path.Combine(folder,".flow-"+Guid.NewGuid().ToString("N")+".tmp");
        try{
            using(var w=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                w.Write(data,0,data.Length);w.Flush();
            }
            if(ticket!=System.Threading.Interlocked.CompareExchange(ref version,0,0))return "跳过旧版备份";
            if(!MoveFileEx(tmp,target,1))throw new System.ComponentModel.Win32Exception(System.Runtime.InteropServices.Marshal.GetLastWin32Error());
            return "共享备份已更新  "+target;
        }finally{try{if(File.Exists(tmp))File.Delete(tmp);}catch{}}
    }
 }
 static void Backup(){
    try{
        string share=Config("backup");
        if(share==""){Log("未配置备份目录，跳过共享备份（本地已保存）。");return;}
        int ticket=System.Threading.Interlocked.Increment(ref version);
        byte[] data=File.ReadAllBytes(P("客流记录.xlsx"));
        System.Threading.ThreadPool.QueueUserWorkItem(delegate{
            string msg;
            try{msg=Publish(share,data,ticket);}
            catch(Exception ex){msg="共享备份跳过，本地已保存。"+ex.Message;}
            try{Log(msg);}catch(InvalidOperationException){}
        });
    }catch(Exception ex){Log("备份未启动，本地已保存。"+ex.Message);}
 }
 static void Batch(DateTime slot){
    string tag="定时 "+slot.ToString("yyyy-MM-dd HH:mm",System.Globalization.CultureInfo.InvariantCulture);
    Log(tag+"  开始");
    if(Recorded(tag)){Log("本时段已有记录，跳过");return;}
    string[] row=ReadAll();
    if(row==null){Log("三台均失败，未新增记录");return;}
    row[9]=tag+" "+row[9];
    for(int n=0;n<4;n++){
        try{
            using(var gate=new FileStream(P("Flow.lock"),FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)){
                if(!Recorded(tag)){
                    string f=P("gates.csv");
                    bool fresh=!File.Exists(f)||new FileInfo(f).Length==0;
                    using(var w=new StreamWriter(f,true,Encoding.UTF8)){
                        if(fresh)w.WriteLine(String.Join(",",header));
                        w.WriteLine(String.Join(",",row));
                    }
                    Log("CSV 已保存，"+row[9]);
                }
                pending=false;reportNote="";Report();
                if(!pending){Log("Excel 已更新。"+reportNote);Backup();return;}
                Log(reportNote);
            }
        }catch(Exception e){Log("保存异常："+e.Message);}
        if(n<3){Log("30 秒后重试同步，不重复采集");System.Threading.Thread.Sleep(30000);}
    }
    Log("请核对 gates.csv 和工作簿，关闭 Excel 后运行 Sync.cmd");
 }
 class Window:Form{
    readonly Label state=new Label();
    readonly TextBox history=new TextBox();
    readonly Timer clock=new Timer();
    DateTime due=First(DateTime.Now);
    bool busy;
    public Window(){
        Text="客流定时采集";StartPosition=FormStartPosition.CenterScreen;
        Font=new Font("Microsoft YaHei",10);ClientSize=new Size(630,410);MinimumSize=new Size(590,390);
        BackColor=Color.White;
        Label plan=new Label();plan.SetBounds(20,16,595,32);
        plan.Text="每日采集    "+String.Join("    ",Array.ConvertAll(Schedule(),m=>Clock(m)));
        plan.Font=new Font(Font.FontFamily,14,FontStyle.Bold);
        state.SetBounds(20,60,590,32);state.ForeColor=Color.Teal;
        history.SetBounds(20,96,590,256);history.Multiline=true;history.ReadOnly=true;
        history.ScrollBars=ScrollBars.Vertical;history.BackColor=Color.WhiteSmoke;
        history.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Bottom|AnchorStyles.Right;
        Label tip=new Label();tip.SetBounds(20,368,570,30);tip.Text="最小化后继续等待。关闭窗口将停止采集，请保持电脑唤醒。";
        tip.Anchor=AnchorStyles.Bottom|AnchorStyles.Left;
        Controls.AddRange(new Control[]{plan,state,history,tip});
        ShowLine=delegate(string line){BeginInvoke((MethodInvoker)delegate{
            if(history.TextLength>24000)history.Clear();
            history.AppendText(line+Environment.NewLine);
        });};
        FormClosing+=delegate(object sender,FormClosingEventArgs e){
            if(busy&&e.CloseReason==CloseReason.UserClosing){e.Cancel=true;MessageBox.Show("正在采集或保存，请稍后退出。");}
        };
        Shown+=delegate{Log("已启动，按本机时间运行");Tick();clock.Start();};
        clock.Interval=1000;clock.Tick+=delegate{Tick();};
    }
    void Tick(){
        if(busy)return;
        DateTime now=DateTime.Now;
        if(now>=due.AddMinutes(5)){Log("已错过 "+due.ToString("MM-dd HH:mm")+"，不补填历史人数");due=First(now);}
        if(now<due){state.Text="等待中     下次 "+due.ToString("yyyy-MM-dd HH:mm")+"      当前 "+now.ToString("HH:mm:ss");return;}
        DateTime slot=due;due=Next(slot.AddMinutes(1));busy=true;
        state.Text="正在采集和同步     "+slot.ToString("MM-dd HH:mm");
        System.Threading.ThreadPool.QueueUserWorkItem(delegate{
            try{Batch(slot);}catch(Exception ex){Log("本次未完成："+ex.Message);}
            finally{BeginInvoke((MethodInvoker)delegate{busy=false;Tick();});}
        });
    }
 }
 [STAThread] static void Main(){
    Application.EnableVisualStyles();
    try{
        using(var guard=new FileStream(P("FlowTimer.lock"),FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None))
            Application.Run(new Window());
    }catch(Exception e){MessageBox.Show("请检查是否已经启动定时版及目录权限。"+e.Message,"定时采集");}
 }
}


