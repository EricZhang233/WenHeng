using System;
using System.Reflection;
using System.Windows.Forms;
using System.Drawing;
namespace EricGW{
class Trials{
[STAThread]static void Main(){
Application.EnableVisualStyles();
dynamic w=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
try{
var a=new Addin();typeof(Addin).GetField("app",BindingFlags.NonPublic|BindingFlags.Instance).SetValue(a,w);
dynamic d=w.Documents.Add();
string t="关于进一步加强机关公文管理工作做好公文格式规范化工作的通知\r各单位：\r一、工作要点\r（一）细则\r1.内容\r（1）内容\r　　文字  测试  \r机关办公室\r2026年12月30日";
d.Content.Text=t;
Console.WriteLine(a.Execute("cleanDraft"));
dynamic c=w.ActiveDocument;
foreach(dynamic p in c.Paragraphs)Console.WriteLine(p.Range.Style.NameLocal+" "+p.Range.ListFormat.ListString+" "+p.Range.Text);
Console.WriteLine(a.Execute("paging"));
c.Range(0,0).Select();Console.WriteLine(a.Execute("breakTitle"));Console.WriteLine((string)d.Content.Text==t+"\r");
var ui=new Sidebar();ui.Size=new Size(365,850);var handle=ui.Handle;
foreach(var name in new[]{"smart","agency","review"}){
ui.Attach(a,name,(int)w.ActiveWindow.Hwnd);ui.PerformLayout();
using(var bmp=new Bitmap(ui.Width,ui.Height)){ui.DrawToBitmap(bmp,new Rectangle(0,0,ui.Width,ui.Height));bmp.Save(name+"1.png");}}
ui.Dispose();
string testKey=@"Software\EricSoft\WenHengTest"+Guid.NewGuid().ToString("N");
Addin.profilePath=@"HKEY_CURRENT_USER\"+testKey;
try{
Addin.SaveAgency("示例办公室","示办");
Console.WriteLine(a.Execute("p_redNotice"));
Console.WriteLine(((string)w.ActiveDocument.Content.Text).StartsWith("示例办公室文件\r示办〔"+DateTime.Now.Year+"〕"));
dynamic tabdoc=w.Documents.Add();tabdoc.Tables.Add(tabdoc.Range(0,0),2,2);Console.WriteLine(a.Execute("draft"));
}finally{Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(testKey,false);}
}finally{w.Quit(0);}
}}}

