using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Globalization;
namespace EricGW{
public class Entry{
public string Name,Info,Cmd,Clause; public int State;
public Entry(string t,string d,string c="",int s=0,string clause=""){Name=t;Info=d;Cmd=c;State=s;Clause=clause;}
}
public partial class Addin{
bool Whole(string k){return k.StartsWith("red")||new[]{"request","notice","report","reply","letter"}.Contains(k);}
bool Ours(dynamic d){try{return d.Styles[styles["C2"]].NameLocal==styles["C2"];}catch{return false;}}
bool Blank(dynamic d){return d.Content.Text=="\r"&&d.Shapes.Count==0;}
string Act(string k){
dynamic d=app.ActiveDocument,sel=app.Selection;
if(k=="draft"||k=="cleanDraft")return CopyDraft(d,k=="cleanDraft");
if(k=="breakTitle"||k=="paging")return Polish(d,k=="breakTitle");
if(k=="next"||k.StartsWith("loc:"))return Jump(d,k);
if(k=="github"){d.FollowHyperlink("https://github.com/EricZhang233",NewWindow:true);return "OK";}if(k=="preview"){app.CommandBars.ExecuteMso("FilePrint");return "OK";}
if(k=="styles"){app.CommandBars.ExecuteMso("StylesPane");return "OK";}
string id=k.Length>2?k.Substring(2):"";
if(k.StartsWith("p_")&&Whole(id)&&(!Blank(d)||!Ours(d)||d.ReadOnly||sel.StoryType!=1)){
NewDoc();d=app.ActiveDocument;sel=app.Selection;
}
if(d.ReadOnly||d.ProtectionType!=-1||d.Type==1)return Warn(T("editable"));
if(k=="layout")return ApplyPage(d);if(k=="fit"||k=="reset")return Fit(sel,k=="reset");
if(!Ours(d))return Warn(T("create"));
if(k=="s_I1"){
int story=sel.StoryType;
if(story!=8&&story!=9&&story!=11)return Warn(T("footer"));
sel.Paragraphs[1].Range.Style=styles[id];return "OK";}
if(sel.StoryType!=1)return Warn(T("body"));
if(k.StartsWith("s_")&&styles.ContainsKey(id)){
if(id=="A7"||id=="A8"){
if(sel.Start==sel.End||((string)sel.Text).Contains("\r"))return Warn(T("signer"));
sel.Range.Style=styles[id];}
else{
if((id=="A9"||id=="A10"||id=="G3")&&(sel.Start!=sel.End||sel.Paragraphs[1].Range.Text!="\r"))return Warn(T("empty"));
sel.Range.Paragraphs.Style=styles[id];}return "OK";}
if(!k.StartsWith("p_")||!parts.ContainsKey(id))return Warn(T("unknown"));
dynamic r=sel.Paragraphs[1].Range;
if(sel.Start!=sel.End||r.Text!="\r"||sel.Tables.Count>0)return Warn(T("insertHere"));
var rows=parts[id].Split('~').Select(t=>t.Split('|')).ToArray();
var profile=Agency();
foreach(var row in rows){
if(profile[0]!="")row[1]=row[1].Replace("[发文机关]",profile[0]);
if(profile[1]!="")row[1]=row[1].Replace("[机关代字]",profile[1]).Replace("[年份]",DateTime.Today.Year.ToString());
}
foreach(var row in rows){object s=d.Styles[styles[row[0]]];}
int start=r.Start,a=start;
string text=string.Join("\r",rows.Select(t=>t[1]))+(Whole(id)?"":"\r");
app.UndoRecord.StartCustomRecord(T("insert"));
bool paint=app.ScreenUpdating;
try{
app.ScreenUpdating=false;
d.Range(start,start).InsertBefore(text);
foreach(var row in rows){
string code=row[0];int len=row[1].Length;
dynamic p=d.Range(a,a+len+1);p.Style=styles[code];
if(code=="A6")d.Range(a+len-4,a+len).Style=styles["A8"];
if(id=="redIssue"&&code=="G2"){p.ParagraphFormat.PageBreakBefore=-1;p.ParagraphFormat.SpaceBefore=0f;}
if(id=="many"){p.ParagraphFormat.CharacterUnitLeftIndent=6f;p.ParagraphFormat.CharacterUnitFirstLineIndent=a==start?-4f:-1f;}
a+=len+1;}
if(!Whole(id))d.Range(a,a).Paragraphs[1].Range.Style=styles["C2"];
Match m=Regex.Match(text,@"\[[^\]\r]+\]");
if(m.Success)d.Range(start+m.Index,start+m.Index+m.Length).Select();
}finally{app.ScreenUpdating=paint;app.UndoRecord.EndCustomRecord();}
return "OK";
}
string Fit(dynamic sel,bool reset){
dynamic r=sel.Start==sel.End?sel.Paragraphs[1].Range.Duplicate:sel.Range.Duplicate;
string txt=r.Text;
if(string.IsNullOrWhiteSpace(txt))return Warn(T("select"));
txt=txt.TrimEnd('\r','\a');
r.End=r.Start+txt.Length;
if(Regex.IsMatch(txt,@"[\r\a\v\f]")||r.Fields.Count>0||r.InlineShapes.Count>0)return Warn(T("plain"));
if(reset){r.Font.Scaling=100;return "OK";}
if(r.ComputeStatistics(1)<=1)return "OK";
int orig=r.Font.Scaling;
if(orig<1||orig>600)return Warn(T("mixed"));
int lo=1,hi=orig-1,best=0;
bool paint=app.ScreenUpdating;
app.UndoRecord.StartCustomRecord(T("fit"));
try{app.ScreenUpdating=false;
while(lo<=hi){int x=(lo+hi)/2;r.Font.Scaling=x;if(r.ComputeStatistics(1)==1){best=x;lo=x+1;}else hi=x-1;}
r.Font.Scaling=best>0?best:orig;
}catch{r.Font.Scaling=orig;throw;}finally{app.ScreenUpdating=paint;app.UndoRecord.EndCustomRecord();}
if(best==0)return Warn(T("fitFail"));
app.StatusBar=T("width",best);return "OK";
}
bool Bad(dynamic p){
dynamic r=p.Range.Duplicate;if(r.End-r.Start<=1)return false;
if(r.Style.NameLocal!=styles["C2"])return false;
r.End=r.End-1;return r.Font.Size!=16||r.Font.NameFarEast!="仿宋";
}
string Jump(dynamic d,string k){
int pos=app.Selection.StoryType==1?app.Selection.End:0;
if(k=="loc:font"){dynamic first=null;foreach(dynamic p in d.Paragraphs)if(Bad(p)){if(first==null)first=p;if(p.Range.Start>=pos){p.Range.Select();return "OK";}}
if(first!=null){first.Range.Select();return "OK";}}
else if(k.StartsWith("loc:sec")){dynamic r=d.Sections[int.Parse(k.Substring(7))].Range;r.Collapse(1);r.Select();return "OK";}
else{
bool blank=k=="loc:space";dynamic r=d.Content;
for(int pass=0;pass<2;pass++){
r=d.Content;if(pass==0)r.Start=pos;
dynamic find=r.Find;find.ClearFormatting();
if(find.Execute(FindText:blank?"^p^p^p":@"\[[!\[\]^13]@\]",MatchWildcards:!blank,Forward:true,Wrap:0,Format:false)){
if(blank)r.Start=r.Start+1;r.Select();return "OK";}
}}
return Warn(T("none"));
}
static Entry Card(string key,bool button=true){
var parts=T(key).Split('|');return new Entry(parts[0],parts[1],button?key:"");}
internal List<Entry> Info(string page){
var result=new List<Entry>();
if(page=="standard")return StandardEntries().ToList();
if(page=="help"){
foreach(var row in Lines("guide.txt")){
string[] seg=row.Split(new[]{' '},3);
if(seg.Length==3&&seg[0]!=T("tabs").Split('|')[4])result.Add(new Entry(seg[0]+"  /  "+seg[1],seg[2]));}
result.Insert(1,Card("new"));result.Insert(2,Card("layout"));result.Insert(3,Card("fitInfo",false));
result.Add(Card("locate",false));result.Add(Card("styles"));
var fonts=T("fonts").Split('|');
foreach(string text in Lines("styles.txt")){
string k=text.Split(' ')[0];int index=0;
switch(k){
case "A2":case "A3":case "B1":case "G1":case "G3":index=1;break;
case "A4":index=2;break;
case "B0":case "G2":index=3;break;
case "B2":case "A8":index=4;break;
case "A9":index=5;break;
case "A10":index=6;break;
case "H1":case "H2":case "H3":index=7;break;
case "I1":index=8;break;}
result.Add(new Entry(text,fonts[index],"s_"+k));}
return result;}
if(page=="about")return new List<Entry>{new Entry(Product.Name+"  "+Product.Version,T("about"),"github"),Card("basis",false),Card("offline",false)};
if(page=="smart")return new List<Entry>{Card("draft"),Card("cleanDraft"),Card("breakTitle"),Card("paging")};
if(page=="agency")return new List<Entry>{Card("saveAgency"),Card("p_header"),Card("p_upper"),Card("p_redNotice")};
dynamic d=app.ActiveDocument;
if(page=="diag"){
result.Add(new Entry(Product.Name+"  "+Product.Version,T("connected",(string)app.Version),"",1));
result.Add(new Entry(T("current"),d.Name+"\n"+T("attached")+"  "+d.AttachedTemplate.Name));
var missing=new List<string>();
foreach(var item in styles){try{object obj=d.Styles[item.Value];}catch{missing.Add(item.Key);}}
result.Add(new Entry(T("stylesCount",styles.Count-missing.Count,styles.Count),missing.Count==0?T("full"):T("missing",string.Join("、",missing)),missing.Count==0?"styles":"new",missing.Count==0?1:2));
bool editable=!d.ReadOnly&&d.ProtectionType==-1&&d.Type!=1;
result.Add(new Entry(T(editable?"ready":"locked"),T(editable?"place":"editable"),"",editable?1:2));
result.Add(new Entry(T("resources"),T("assets"),"",1));return result;}
int kept=0;string diff="",jump="";
foreach(dynamic sec in d.Sections){
dynamic p=sec.PageSetup;
if(p.Orientation==1){kept++;continue;}
string issue=PageDifferences(p);
if(issue!=""){if(jump=="")jump="loc:sec"+sec.Index;diff+=T("sec",(int)sec.Index,issue)+"\n";}
}
string landscape=kept>0?"\n"+T("kept",kept):"";
bool allWide=kept==d.Sections.Count;
result.Add(new Entry(T("page"),(allWide?T("wide"):diff==""?T("goal"):diff.Trim())+landscape,jump,allWide?0:diff==""?1:2,"5.2"));
string t=d.Content.Text;
int n=Regex.Matches(t,@"\[[^\[\]\r]+\]").Count;
result.Add(new Entry(n==0?T("placeholders"):T("placeholderCount",n),T(n==0?"noPlaceholders":"checkPlaceholders"),n==0?"":"next",n==0?1:2));
int total=0,bad=0;
foreach(dynamic p in d.Paragraphs){if(p.Range.Style.NameLocal==styles["C2"]&&p.Range.End-p.Range.Start>1){total++;if(Bad(p))bad++;}}
result.Add(new Entry(T("fontTitle"),total==0?T("noText"):T("issues",total,bad),bad==0?"":"loc:font",bad>0?2:total>0?1:0,"7.3.3"));
int blanks=Regex.Matches(t,@"\r{3,}").Count;
result.Add(new Entry(T("spaces"),blanks==0?T("noSpaces"):T("duplicates",blanks),blanks==0?"":"loc:space",blanks==0?1:2));
result.Add(new Entry(T("final"),T("check"),"preview",0,"7.3.5"));return result;
}
}}







