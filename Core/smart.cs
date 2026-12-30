using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Text.RegularExpressions;
namespace EricGW{
public partial class Addin{
internal static string profilePath=@"HKEY_CURRENT_USER\Software\EricSoft\WenHeng";
public static string[] Agency(){return new[]{"Agency","Code"}.Select(k=>Convert.ToString(Microsoft.Win32.Registry.GetValue(profilePath,k,""))).ToArray();}
public static void SaveAgency(string name,string code){
if(name.Length>90||code.Length>25||Regex.IsMatch(name+code,@"[\[\]\r\n\t~|]"))throw new Exception(T("agencyError"));
Microsoft.Win32.Registry.SetValue(profilePath,"Agency",name.Trim());Microsoft.Win32.Registry.SetValue(profilePath,"Code",code.Trim());TextStore.Log("agency.save");}
static string Classify(string text,int index,string next){
string x=text.Trim();
if(x=="")return "C2";
if(Regex.IsMatch(x,@"^[一二三四五六七八九十百]+、"))return "B1";
if(Regex.IsMatch(x,@"^（[一二三四五六七八九十百]+）"))return "B2";
if(Regex.IsMatch(x,@"^\d{1,3}[.．](?!\d)"))return "B3";
if(Regex.IsMatch(x,@"^（\d{1,3}）"))return "B4";
if(Regex.IsMatch(x,@"^附件[:：]"))return "D1";
if(Regex.IsMatch(x,@"^附件\s*\d*$"))return "G1";
if(Regex.IsMatch(x,@"^抄送[:：]"))return "H1";
if(Regex.IsMatch(x,@"^.{1,22}〔\d{4}〕\d+号$"))return "A5";
if(Regex.IsMatch(x,@"^\d{4}年\d{1,2}月\d{1,2}日$"))return "E2";
if(index==0&&x.EndsWith("文件"))return "A4";
if(index<6&&Regex.IsMatch(x,@"(通知|报告|决定|通报|意见|请示|批复|函|纪要|公告|通告|议案|决议|公报|命令|办法|方案)$"))return "B0";
if(index<6&&x.EndsWith("：")&&x.Length<50&&!x.Contains("如下"))return "C1";
if(x.Length<=42&&Regex.IsMatch(next.Trim(),@"^\d{4}年\d{1,2}月\d{1,2}日$"))return "E1";
return "C2";
}
static string CleanText(string s){
return Regex.Replace(s.Trim(' ','　'),@"(?<=[\u4e00-\u9fff])[ 　]{2,}(?=[\u4e00-\u9fff])","");}
string CopyDraft(dynamic doc,bool clean){
dynamic r=doc.Content;
if(doc.Type!=0||doc.ProtectionType!=-1||doc.Revisions.Count>0||doc.Comments.Count>0||doc.Tables.Count>0||doc.Shapes.Count>0||r.InlineShapes.Count>0||r.Fields.Count>0||doc.ContentControls.Count>0||doc.Footnotes.Count>0||doc.Endnotes.Count>0||doc.Sections.Count!=1||doc.Lists.Count>0||doc.Hyperlinks.Count>0||r.Font.Hidden!=0)return Warn(T("complex"));
string raw=r.Text;
if(string.IsNullOrWhiteSpace(raw)||raw.Contains("\f"))return Warn(T("pageBreak"));
var rows=raw.Substring(0,raw.Length-1).Split('\r');
if(rows.Length>800)return Warn(T("limit"));
if(clean)rows=rows.Select(CleanText).ToArray();
bool paint=app.ScreenUpdating;dynamic dest=null;
try{app.ScreenUpdating=false;NewDoc();dest=app.ActiveDocument;
if(dest==doc)throw new Exception(T("noCopy"));
dest.Range(0,0).InsertBefore(string.Join("\r",rows));
if(dest.Paragraphs.Count!=rows.Length)throw new Exception(T("paragraphs"));
for(int i=0;i<rows.Length;i++){
string key=Classify(rows[i],i,i+1<rows.Length?rows[i+1]:"");
dynamic p=dest.Paragraphs[i+1].Range;p.Style=styles[key];
if(Regex.IsMatch(key,"^B[1-4]$"))p.ListFormat.RemoveNumbers();
}
if((string)dest.Content.Text!=string.Join("\r",rows)+"\r")throw new Exception(T("copyCheck"));
dest.Range(0,0).Select();return "OK";
}finally{app.ScreenUpdating=paint;}
}
static int CutTitle(string text){
int best=-1,delta=int.MaxValue;
foreach(Match m in Regex.Matches(text,@"关于|进一步|做好|加强|开展|推进|落实|印发|实施|有关|工作方案|暨|和|及|《|的通知|的报告|的请示")){
int pos=m.Index,dist=Math.Abs(text.Length-2*pos);
if(pos>=5&&text.Length-pos>=5&&dist<delta&&dist<=text.Length/2){best=pos;delta=dist;}}
return best;}
string Polish(dynamic doc,bool title){
if(doc.ReadOnly||doc.Type!=0||doc.ProtectionType!=-1||!Ours(doc)||doc.TrackRevisions)return Warn(T("revision"));
dynamic sel=app.Selection;
if(sel.StoryType!=1||sel.Tables.Count>0)return Warn(T("body"));
app.UndoRecord.StartCustomRecord(T(title?"split":"paginate"));
try{
if(title){
dynamic r=sel.Paragraphs[1].Range;string x=((string)r.Text).TrimEnd('\r');
if(r.Style.NameLocal!=styles["B0"]||x.Contains("\v")||r.Fields.Count!=0||r.InlineShapes.Count!=0||r.ContentControls.Count!=0||r.ComputeStatistics(1)<2)return Warn(T("title"));
int cut=CutTitle(x);if(cut<0)return Warn(T("manual"));
int start=r.Start+cut;doc.Range(start,start).InsertBefore("\v");}
else{
foreach(dynamic p in doc.Paragraphs){
dynamic r=p.Range;if(r.Tables.Count>0||((string)r.Text).Trim()=="")continue;
string style=r.Style.NameLocal;
if(new[]{"B0","B1","B2","B3","B4","G2","E1"}.Any(k=>styles[k]==style))p.KeepWithNext=-1;
if(style==styles["C2"])p.WidowControl=-1;
}}
return "OK";
}finally{app.UndoRecord.EndCustomRecord();}
}
}
}

