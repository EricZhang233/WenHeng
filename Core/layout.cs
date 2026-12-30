using System;
using System.Collections.Generic;
namespace EricGW{
public partial class Addin{
static readonly double[] PageGoal={210,297,37,35,28,26};
static readonly string[] PageLabel=T("dimensions").Split('|');
static string PageDifferences(dynamic p){
var issues=new List<string>();
double[] actual={p.PageWidth,p.PageHeight,p.TopMargin,p.BottomMargin,p.LeftMargin,p.RightMargin};
for(int i=0;i<6;i++){
double mm=actual[i]*25.4/72;
if(Math.Abs(mm-PageGoal[i])>0.1)issues.Add(PageLabel[i]+" "+mm.ToString("0.#")+" mm");
}
if(p.Gutter!=0)issues.Add(T("gutter"));
if(p.MirrorMargins!=0)issues.Add(T("mirror"));
if(p.LayoutMode!=1||p.CharsLine!=28||p.LinesPage!=22)issues.Add(T("grid"));
return string.Join("、",issues);
}
string ApplyPage(dynamic d){
var sections=new List<int>();
int kept=0;
foreach(dynamic sec in d.Sections){
dynamic p=sec.PageSetup;
if(p.Orientation==1){kept++;continue;}
if(PageDifferences(p)!="")sections.Add(sec.Index);
}
string suffix=kept>0?T("kept",kept):"";
if(sections.Count==0){
app.StatusBar=T(kept==d.Sections.Count?"noPortrait":"aligned")+suffix;
return "OK";
}
bool paint=app.ScreenUpdating,started=false;
string error="";
try{
app.UndoRecord.StartCustomRecord(T("pageUndo"));started=true;
app.ScreenUpdating=false;
foreach(int i in sections){
dynamic p=d.Sections[i].PageSetup;
if(p.MirrorMargins!=0)p.MirrorMargins=0;
if(p.Gutter!=0)p.Gutter=0f;
p.PaperSize=7;
p.TopMargin=104.9f;p.BottomMargin=99.2f;
p.LeftMargin=79.35f;p.RightMargin=73.7f;
p.LayoutMode=1;p.CharsLine=28;p.LinesPage=22;
string diff=PageDifferences(p);
if(diff!="")throw new Exception(T("sectionError",i,diff));
}
}catch(Exception ex){error=ex.Message;}
finally{
try{if(started)app.UndoRecord.EndCustomRecord();}finally{app.ScreenUpdating=paint;}
}
if(error!="")return Warn(error+T("undo"));
app.StatusBar=T("applied",sections.Count,suffix);
return "OK";
}
}}
