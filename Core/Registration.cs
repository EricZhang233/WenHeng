using System;
using System.IO;
using System.Reflection;
using Microsoft.Win32;
namespace EricGW{
internal static class Registration{
const string Office=@"Software\Microsoft\Office\Word\Addins\EricSoft.WenHeng";
static void Write(RegistryKey root,string path,string key,object value){
using(var k=root.CreateSubKey(path))k.SetValue(key,value);}
internal static void Apply(bool enable){
string file=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"WenHeng.Word.dll");
string name=null;
if(enable){
name=AssemblyName.GetAssemblyName(file).FullName;
Directory.CreateDirectory(TextStore.Home);
File.Copy(Assembly.GetExecutingAssembly().Location,Path.Combine(TextStore.Home,"Maintenance.exe"),true);}
foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view)){
foreach(bool pane in new[]{false,true}){
string guid=pane?"{05FA4628-32AB-47AE-86F0-0229071D7EA7}":"{EC534B85-474E-4FB3-A278-834251E57A64}";
string id=pane?"EricSoft.WenHengSidebar":"EricSoft.WenHeng";
string cls=pane?"EricGW.Sidebar":"EricGW.Addin";
string com=@"Software\Classes\CLSID\"+guid,prog=@"Software\Classes\"+id;
if(!enable){root.DeleteSubKeyTree(prog,false);root.DeleteSubKeyTree(com,false);continue;}
Write(root,prog+@"\CLSID","",guid);Write(root,com,"",cls);Write(root,com+@"\ProgId","",id);
string server=com+@"\InprocServer32";
Write(root,server,"","mscoree.dll");Write(root,server,"ThreadingModel","Both");
Write(root,server,"Assembly",name);Write(root,server,"Class",cls);
Write(root,server,"RuntimeVersion","v4.0.30319");Write(root,server,"CodeBase",new Uri(file).AbsoluteUri);
if(pane)Write(root,com+@"\Control","","");}
if(enable){Write(root,Office,"FriendlyName",Product.Name);Write(root,Office,"Description",TextStore.Get("description"));Write(root,Office,"LoadBehavior",3);}
else root.DeleteSubKeyTree(Office,false);}
TextStore.Log(enable?"registered":"unregistered");
}
}}
