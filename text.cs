using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Collections.Generic;
namespace EricGW{
internal static class TextStore{
internal static string Read(string key){
using(var r=new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream(key)))return r.ReadToEnd();}
static readonly Dictionary<string,string> words=Read("text.yaml").Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries).Select(s=>s.Split(new[]{':'},2)).ToDictionary(a=>a[0],a=>a[1].Trim().Replace("\\n","\n"));
internal static string Get(string k){return words[k];}
internal static readonly string Home=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"EricSoft","WenHeng");
internal static void Log(string action){
try{Directory.CreateDirectory(Home);string f=Path.Combine(Home,"WenHeng.log");
if(File.Exists(f)&&new FileInfo(f).Length>1048576)File.WriteAllText(f,"");
File.AppendAllText(f,DateTime.Now.ToString("s")+" "+action+Environment.NewLine);}catch(IOException){}catch(UnauthorizedAccessException){}
}
}}
