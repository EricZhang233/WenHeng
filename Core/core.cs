using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Office=Microsoft.Office.Core;
[assembly:ComVisible(false)]
namespace EricGW{
[ComImport,ComVisible(true),Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2{
[DispId(1)]void OnConnection([In,MarshalAs(UnmanagedType.IDispatch)]object application,[In]int mode,[In,MarshalAs(UnmanagedType.IDispatch)]object obj,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
[DispId(2)]void OnDisconnection([In]int mode,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
[DispId(3)]void OnAddInsUpdate([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
[DispId(4)]void OnStartupComplete([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
[DispId(5)]void OnBeginShutdown([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
}
[ComVisible(true),Guid("621997B5-27B3-4589-A73D-C5A87F3CAB19"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IActions{
[DispId(1)]void GWAction(Office.IRibbonControl c);
[DispId(2)]object GWImage(Office.IRibbonControl c);
[DispId(3)]string Execute(string key);
[DispId(4)]string Report(string key);
}
[ComVisible(true),Guid("EC534B85-474E-4FB3-A278-834251E57A64"),ProgId("EricSoft.WenHeng"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IActions))]
public partial class Addin:IActions,IDTExtensibility2,Office.IRibbonExtensibility,Office.ICustomTaskPaneConsumer{
static string T(string key,params object[] args){return string.Format(TextStore.Get(key),args);}
dynamic app;Office.ICTPFactory factory;
internal static Stream FileData(string file){return typeof(Addin).Assembly.GetManifestResourceStream(file);}
internal static string Read(string file){using(var r=new StreamReader(FileData(file)))return r.ReadToEnd();}
internal static string[] Lines(string file){return Read(file).Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries);}
static Dictionary<string,string> Pairs(string file){return Lines(file).ToDictionary(s=>s.Split('=')[0],s=>s.Substring(s.IndexOf('=')+1));}
static Dictionary<string,string> icons=Pairs("images.txt"),parts=Pairs("partnew.txt"),styles=Lines("styles.txt").ToDictionary(s=>s.Split(' ')[0]);
public string GetCustomUI(string id){return Read("ribbon.xml").TrimStart('\uFEFF');}
public void OnConnection(object application,int mode,object obj,ref Array custom){app=application;((Office.COMAddIn)obj).Object=this;}
public void OnDisconnection(int mode,ref Array custom){foreach(var v in panes.Values)try{v.Delete();}catch{}panes.Clear();factory=null;app=null;}
public void OnAddInsUpdate(ref Array custom){}
public void OnStartupComplete(ref Array custom){}
public void OnBeginShutdown(ref Array custom){}
public void CTPFactoryAvailable(Office.ICTPFactory f){factory=f;}
class ConvertIcon:AxHost{private ConvertIcon():base(""){} public static object Picture(Image i){return GetIPictureDispFromPicture(i);}}
public object GWImage(Office.IRibbonControl c){try{using(var s=FileData(icons[c.Id]+".png"))using(var im=new Bitmap(s))return ConvertIcon.Picture(im);}catch{return null;}}
public void GWAction(Office.IRibbonControl c){Execute(c.Tag);}
static IEnumerable<Entry> StandardEntries(){
var xml=new System.Xml.XmlDocument();xml.LoadXml(Read("standard.html"));
foreach(System.Xml.XmlElement node in xml.SelectNodes("//section"))
yield return new Entry(node["h2"].InnerText,node["p"].InnerText,node["img"]==null?"":node["img"].GetAttribute("src"));}
public static IEnumerable<string> SearchStandard(string term){
string query=Fold(term);
return StandardEntries().Where(x=>Fold(x.Name+x.Info).Contains(query)).Select(x=>x.Name+"\n"+x.Info);}
internal static string Fold(string text){
return System.Text.RegularExpressions.Regex.Replace(text.Normalize(System.Text.NormalizationForm.FormKC),@"\s+","").ToLowerInvariant().Replace("三号","3号").Replace("二号","2号").Replace("四号","4号").Replace("毫米","mm").Replace("—","-");}
public string Report(string key){
if(!new[]{"review","diag","smart","agency","about","help"}.Contains(key))throw new ArgumentException(TextStore.Get("invalid"));
TextStore.Log("report."+key);
return string.Join(Environment.NewLine,Info(key).Select(e=>e.Name+"\t"+e.Info+"\t"+e.Cmd));}
Dictionary<int,Office.CustomTaskPane> panes=new Dictionary<int,Office.CustomTaskPane>();
public string Execute(string k){
try{
TextStore.Log(k);
 if(k=="new"){NewDoc();return "OK";}
 if(app.Documents.Count==0){if(k.StartsWith("p_")&&Whole(k.Substring(2)))NewDoc();else return T("open");}
 if(k=="diag"||k=="about"||k=="review"||k=="help"||k=="standard"||k=="smart"||k=="agency"){
 int hwnd=app.ActiveWindow.Hwnd;Office.CustomTaskPane pane;foreach(int h in panes.Keys.ToArray())if(!Valid(panes[h],h))panes.Remove(h);
 if(!panes.TryGetValue(hwnd,out pane)||!Valid(pane,hwnd)){
 if(factory==null)throw new Exception(T("pane"));
 pane=factory.CreateCTP("EricSoft.WenHengSidebar",Product.Name,(object)app.ActiveWindow);
 panes[hwnd]=pane;pane.DockPosition=Office.MsoCTPDockPosition.msoCTPDockPositionRight;pane.Width=365;
 }
 var ui=(Sidebar)pane.ContentControl;if(ui.InvokeRequired)ui.Invoke(new Action(()=>ui.Attach(this,k,hwnd)));else ui.Attach(this,k,hwnd);pane.Visible=true;
 return "PANE "+ui.Stats();
 }
 return Act(k);
}catch(Exception e){return Warn(e.Message);}
}
bool Valid(Office.CustomTaskPane p,int h){try{return ((dynamic)p.Window).Hwnd==h;}catch{return false;}}
string Warn(string s){try{app.StatusBar=Product.Name+"   "+s;}catch{}return "ERROR "+s;}
internal bool Active(int h){try{return app.ActiveWindow.Hwnd==h;}catch{return false;}}
void NewDoc(){
string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"EricSoft","WenHeng");
Directory.CreateDirectory(dir);
string file=Path.Combine(dir,"WenHeng-"+Product.Version+".dotx");
if(!File.Exists(file)){using(var input=FileData("blank.dotx"))using(var output=new FileStream(file,FileMode.CreateNew))input.CopyTo(output);}
app.Documents.Add(file);
}
}}




