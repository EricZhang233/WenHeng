using System;
using System.Xml;
using System.Runtime.InteropServices;
using System.Linq;
namespace EricGW{
class Cli{
static void PrintHelp(bool skill){
Console.WriteLine(Product.Name+" "+Product.Version);
Console.WriteLine(TextStore.Get("help"));
XmlDocument xml=new XmlDocument();xml.LoadXml(TextStore.Read("ribbon.xml"));
foreach(XmlElement item in xml.SelectNodes("//*[@tag]"))Console.WriteLine(item.GetAttribute("tag")+"\t"+item.GetAttribute("label"));
Console.WriteLine(TextStore.Get("extra"));
if(skill)Console.WriteLine(TextStore.Read("guide.txt"));}
static int UserCommands(string[] args){
if(args[0]=="agency"){
if(args.Length==4&&args[1]=="set")Addin.SaveAgency(args[2],args[3]);
else if(args.Length==2&&args[1]=="get")Console.WriteLine(string.Join("\t",Addin.Agency()));
else throw new ArgumentException(TextStore.Get("invalid"));return 0;}
if(args[0]=="standard"){foreach(string line in Addin.SearchStandard(string.Join(" ",args.Skip(1))))Console.WriteLine(line);return 0;}
if(args.Length!=2||(args[0]!="run"&&args[0]!="report"))throw new ArgumentException(TextStore.Get("invalid"));
dynamic word=Marshal.GetActiveObject("Word.Application");
dynamic api=word.COMAddIns.Item("EricSoft.WenHeng").Object;
if(api==null)throw new Exception(TextStore.Get("word"));
string result=args[0]=="run"?api.Execute(args[1]):api.Report(args[1]);
Console.WriteLine(result);return args[0]=="report"||result=="OK"||result.StartsWith("PANE ")?0:1;}
[STAThread]static int Main(string[] args){
try{
if(args.Length==0||args[0]=="-help"||args[0]=="skill"){PrintHelp(args.Length>0&&args[0]=="skill");return 0;}
if(args.Length==1&&(args[0]=="register"||args[0]=="unregister")){Registration.Apply(args[0]=="register");return 0;}
TextStore.Log(args[0]=="standard"?"standard":args[0]=="agency"?"agency":"cli");
return UserCommands(args);
}catch(Exception e){TextStore.Log(e.GetType().Name);Console.Error.WriteLine(e.Message);return 1;}}
}}
