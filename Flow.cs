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

 static string Run(bool sync,out int code){
 code=0;
 if(sync){Report();if(pending){code=1;return reportNote;}return "已同步 Excel，没有新增记录。"+reportNote;}
 string user="",pwd="";string[] cam={"","",""};
 foreach(string line in File.ReadAllLines(P("config.ini"),Encoding.UTF8)){
 int i=line.IndexOf('=');if(i<1)continue;
 string key=line.Substring(0,i).Trim().ToLowerInvariant();
 if(key=="username")user=line.Substring(i+1).Trim();
 if(key=="password")pwd=line.Substring(i+1);
 if(key=="ip1")cam[0]=line.Substring(i+1).Trim();
 if(key=="ip2")cam[1]=line.Substring(i+1).Trim();
 if(key=="ip3")cam[2]=line.Substring(i+1).Trim();
 }
 if(user==""||pwd=="")throw new Exception("请填写 config.ini 中的账号和密码。");
 for(int n=0;n<3;n++)if(cam[n]=="")throw new Exception("请填写 config.ini 中的摄像机地址 IP"+(n+1)+"。");
 var cred=new NetworkCredential(user,pwd);
 var missing=new List<string>();string[] row=new string[10];
 row[0]=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss",System.Globalization.CultureInfo.InvariantCulture);
 int a=0,b=0;var log=new StringBuilder();log.AppendLine(row[0]);
 for(int i=0;i<3;i++){
 try{string[] pair=ReadGate(cam[i],cred).Split(',');
 row[1+2*i]=pair[0];row[2+2*i]=pair[1];a+=Int32.Parse(pair[0]);b+=Int32.Parse(pair[1]);
 log.AppendLine(names[i]+"  进店 "+pair[0]+"  出店 "+pair[1]);}
 catch(Exception ex){missing.Add(names[i]);log.AppendLine(names[i]+"  "+ex.Message);}}
 if(missing.Count==0){row[7]=a.ToString();row[8]=b.ToString();row[9]="完整";log.AppendLine("合计  进店 "+a+"  出店 "+b);}
 else{code=2;row[9]=String.Join("、",missing.ToArray())+"未读到";}
 if(missing.Count==3)return log+"全部失败，未新增记录。";
 string file=P("gates.csv");bool fresh=!File.Exists(file)||new FileInfo(file).Length==0;
 if(!fresh)using(var r=new StreamReader(file,Encoding.UTF8)){
 if(String.Join(",",Fields(r.ReadLine()))!=String.Join(",",header))throw new Exception("gates.csv 列名不匹配，未写入。");}
 using(var w=new StreamWriter(file,true,Encoding.UTF8)){
 if(fresh)w.WriteLine(String.Join(",",header));w.WriteLine(String.Join(",",row));}
 try{Report();if(pending){code=1;return log+"已保存 CSV。"+reportNote;}return log+"Excel 已更新。"+reportNote;}
 catch(Exception e){code=1;return log+"已保存 CSV，请关闭 Excel 后运行同步。"+e.Message;}
 }
 [STAThread] static int Main(string[] args){
 bool quiet=Array.IndexOf(args,"/quiet")>=0,sync=Array.IndexOf(args,"/sync")>=0;
 int code=1;string msg;
 try{
 using(var gate=new FileStream(P("Flow.lock"),FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)){
 try{msg=Run(sync,out code);}catch(Exception ex){code=1;msg=ex.Message;}
 try{File.AppendAllText(P("运行日志.txt"),DateTime.Now+" "+msg+Environment.NewLine,Encoding.UTF8);}catch{msg+=" 日志写入失败。";}
 }}
 catch(Exception ex){code=1;msg="目录忙或无写权限。"+ex.Message;}
 if(!quiet)MessageBox.Show(msg,"三入口客流统计",MessageBoxButtons.OK,code==0?MessageBoxIcon.Information:MessageBoxIcon.Warning);
 return code;
 }
}

