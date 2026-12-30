using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using System.Runtime.InteropServices;
namespace EricGW{
[ComVisible(true),Guid("05FA4628-32AB-47AE-86F0-0229071D7EA7"),ProgId("EricSoft.WenHengSidebar"),ClassInterface(ClassInterfaceType.AutoDispatch)]
public class Sidebar:UserControl{
Addin owner;string page="review";int hwnd;
static Color navy=Color.FromArgb(26,48,80),blue=Color.FromArgb(30,91,175),muted=Color.FromArgb(76,95,121),paper=Color.FromArgb(243,246,251),green=Color.FromArgb(4,115,96),amber=Color.FromArgb(163,82,6);
Font body=new Font("Microsoft YaHei UI",9.5f),bold=new Font("Microsoft YaHei UI",10f,FontStyle.Bold),small=new Font("Microsoft YaHei UI",9f);
Panel header=new Panel(),scroll=new Panel(),tab=new Panel(),tools=new Panel();
Label status=new Label(),notice=new Label();
TextBox search=new TextBox(); Panel searchBox=new Panel();
Button action;List<Entry> data=new List<Entry>();bool busy=false;int z(int n){return (int)Math.Round(n*factor);}
float factor=1;
static string T(string key){return TextStore.Get(key);}
string[] agency;string lastPage=""; string[] ids={"review","help","standard","diag","about"},names=T("tabs").Split('|');
public Sidebar(){
using(Graphics g=CreateGraphics())factor=g.DpiX/96f;
Font=body;BackColor=paper;AutoScaleMode=AutoScaleMode.None;
header.BackColor=Color.White;tab.BackColor=Color.White;tools.BackColor=paper;
scroll.AutoScroll=true;scroll.BackColor=paper;
Controls.AddRange(new Control[]{header,tab,tools,scroll,notice});
header.Controls.Add(new Label{Text=Product.Name,ForeColor=navy,Font=new Font("Microsoft YaHei UI",14,FontStyle.Bold),AutoSize=true,Location=new Point(z(14),z(10))});
header.Controls.Add(new Label{Text=Product.Version,AutoSize=true,ForeColor=blue,Font=bold,Location=new Point(z(109),z(16))});
action=Btn(T("refresh"),()=>LoadPage());header.Controls.Add(action);
for(int i=0;i<ids.Length;i++){string id=ids[i];tab.Controls.Add(Btn(names[i],()=>{page=id;LoadPage();}));}
status.TextAlign=ContentAlignment.MiddleLeft;status.Font=small;status.ForeColor=muted;
search.Font=body;search.BorderStyle=BorderStyle.None;searchBox.BackColor=Color.White;searchBox.Controls.Add(search);
searchBox.Paint+=(s,e)=>{using(var pen=new Pen(search.Focused?blue:Color.FromArgb(165,180,202)))e.Graphics.DrawRectangle(pen,0,0,searchBox.Width-1,searchBox.Height-1);};
searchBox.Resize+=(s,e)=>searchBox.Invalidate();search.GotFocus+=(s,e)=>searchBox.Invalidate();search.LostFocus+=(s,e)=>searchBox.Invalidate();searchBox.Click+=(s,e)=>search.Focus();search.TextChanged+=(s,e)=>{if(!busy)Render();};
tools.Controls.AddRange(new Control[]{status,searchBox});
notice.Font=small;notice.ForeColor=muted;notice.TextAlign=ContentAlignment.MiddleLeft;notice.BackColor=Color.White;notice.Padding=new Padding(z(12),0,z(8),0);
SizeChanged+=(s,e)=>{if(!busy&&owner!=null)Render();};
}
Button Btn(string text,Action fn){
var b=new Button{Text=text,FlatStyle=FlatStyle.Flat,BackColor=Color.FromArgb(232,241,255),ForeColor=blue,Font=small,Cursor=Cursors.Hand,UseVisualStyleBackColor=false};
b.FlatAppearance.BorderSize=0;
b.Click+=(s,e)=>{try{fn();}catch(Exception ex){notice.Text=ex.Message;}};
return b;
}
internal void Attach(Addin a,string key,int window){owner=a;hwnd=window;page=key;LoadPage();}
internal string Stats(){return page+" "+data.Count+" "+(data.Count>0?data[0].Name:"");}
void LoadPage(){
busy=true;data.Clear();if(page=="agency"&&(agency==null||lastPage!=page))agency=Addin.Agency();if(lastPage!=page){search.Clear();lastPage=page;}
try{
if(!owner.Active(hwnd)){data.Add(new Entry(T("active"),T("return")));return;}
data=owner.Info(page);
}catch(Exception e){data.Add(new Entry(T("failed"),e.Message));}
finally{busy=false;Render();}
}
void Perform(string cmd){
if(!owner.Active(hwnd)){notice.Text=T("return");return;}
if(cmd=="saveAgency"){Addin.SaveAgency(agency[0],agency[1]);notice.Text=T("saved");return;}
string result=owner.Execute(cmd);
if(result=="OK"&&(cmd=="draft"||cmd=="cleanDraft")){notice.Text=T("copied");return;}notice.Text=result=="OK"?T("done"):result.Replace("ERROR ","");
}
int HeightOf(string s,Font f,int w){return TextRenderer.MeasureText(s,f,new Size(w,10000),TextFormatFlags.WordBreak|TextFormatFlags.NoPrefix).Height+z(4);}
static string Fold(string text){return Addin.Fold(text);}
void Render(){
if(busy||Width<120)return;
busy=true;scroll.SuspendLayout();
try{
int W=ClientSize.Width,gap=z(12),top=z(129),pad=z(13),bottom=z(44);
header.SetBounds(0,0,W,z(48));action.SetBounds(W-z(76),z(9),z(62),z(30));
tab.SetBounds(0,z(48),W,z(35));
for(int i=0;i<ids.Length;i++){var b=tab.Controls[i];b.SetBounds(W*i/ids.Length,0,W/ids.Length,tab.Height);b.BackColor=ids[i]==page?blue:Color.White;b.ForeColor=ids[i]==page?Color.White:muted;}
tools.SetBounds(0,tab.Bottom,W,z(46));
bool standard=page=="standard",canSearch=standard||page=="help";searchBox.Visible=canSearch;search.AccessibleName=T(standard?"searchStandard":"searchHelp");
status.SetBounds(gap,0,canSearch?z(40):W-2*gap,tools.Height);
searchBox.SetBounds(z(56),z(8),Math.Max(40,W-z(56)-gap),z(30));search.SetBounds(z(8),Math.Max(2,(searchBox.Height-search.PreferredHeight)/2),searchBox.Width-z(16),search.PreferredHeight);
int count=data.Count(t=>t.State==2);
status.Text=canSearch?T("search"):string.Format(T(page=="about"?"version":page),count);
notice.SetBounds(0,Height-bottom,W,bottom);
notice.Text=page=="help"?T("hint"):page=="review"?T("reviewHint"):Product.Name+"   /   EricSoft";
scroll.SetBounds(0,top,W,Math.Max(20,Height-top-bottom));
scroll.AutoScrollPosition=new Point(0,0);
while(scroll.Controls.Count>0)scroll.Controls[0].Dispose();
int width=Math.Max(130,W-2*gap-SystemInformation.VerticalScrollBarWidth),y=0;
int matches=0;string query=Fold(search.Text);foreach(var row in data){if(standard&&!Fold(row.Name+row.Info).Contains(query))continue;matches++;
if(page=="help"&&search.Text.Trim()!=""&&(row.Name+row.Info).IndexOf(search.Text.Trim(),StringComparison.OrdinalIgnoreCase)<0)continue;
string name=(row.State==1?T("pass")+"   ":row.State==2?T("verify")+"   ":"")+row.Name;
int w=width-2*pad,h1=HeightOf(name,bold,w),h2=HeightOf(row.Info,body,w);
Panel card=new Panel{BackColor=Color.White};
int h=2*pad+h1+h2+z(4)+(row.Cmd==""?0:z(38));
card.SetBounds(gap,y,width,h);
Label head=new Label{Text=name,AutoSize=false,ForeColor=row.State==1?green:row.State==2?amber:navy,Font=bold,UseMnemonic=false};
head.SetBounds(pad,pad,w,h1);
Label desc=new Label{Text=row.Info,ForeColor=muted,Font=body,UseMnemonic=false};desc.SetBounds(pad,pad+h1+z(4),w,h2);
card.Controls.AddRange(new Control[]{head,desc});
if(standard){
if(row.Cmd!=""){
var pic=new PictureBox{SizeMode=PictureBoxSizeMode.Zoom,Cursor=Cursors.Hand,AccessibleName=name};
using(var stream=Addin.FileData(row.Cmd))using(var src=Image.FromStream(stream))pic.Image=new Bitmap(src);
pic.Disposed+=(s,e)=>pic.Image.Dispose();
int ph=w*pic.Image.Height/pic.Image.Width;
pic.SetBounds(pad,pad+h1,w,ph);h=pic.Bottom+pad;card.Controls.Add(pic);
pic.Click+=(s,e)=>{bool zoom=pic.Width==w;card.AutoScrollPosition=Point.Empty;card.AutoScroll=zoom;pic.Size=zoom?pic.Image.Size:new Size(w,ph);};
}else if(row.Info==""){h=h1+pad;head.Top=pad/2;head.ForeColor=blue;card.BackColor=paper;}
card.Height=h;
}else if(row.Cmd!=""){
string key=row.Cmd;
int ix=Array.IndexOf(new[]{"draft","cleanDraft","paging","breakTitle","saveAgency","p_redNotice","p_","layout","new","styles","preview","github","s_","next"},key);
string label=T("buttons").Split('|')[ix>=0?ix:key.StartsWith("s_")?12:key.StartsWith("p_")?6:14];
if(key=="saveAgency"){
for(int i=0;i<2;i++){
int j=i;var field=new TextBox{Text=agency[i],AccessibleName=T(i==0?"agencyName":"agencyCode"),MaxLength=i==0?90:25};
var caption=new Label{Text=field.AccessibleName,ForeColor=muted,TextAlign=ContentAlignment.MiddleLeft};
int y0=h-z(38)-pad;
caption.SetBounds(pad,y0,z(78),z(26));field.SetBounds(pad+z(78),y0,Math.Max(40,w-z(78)),z(26));
field.TextChanged+=(s,e)=>agency[j]=field.Text;card.Controls.AddRange(new Control[]{caption,field});h+=z(36);}
card.Height=h;}
var btn=Btn(label,()=>Perform(key));
btn.SetBounds(pad,h-pad-z(28),Math.Min(w,z(112)),z(28));card.Controls.Add(btn);}
if(page=="review"){
string clause=row.Clause;
if(clause!=""){
var link=Btn(T("clause")+" "+clause,()=>{page="standard";LoadPage();search.Text=clause;});
if(row.Cmd==""||w<z(228)){h+=z(34);card.Height=h;}
link.SetBounds(pad+Math.Max(0,w-z(110)),h-pad-z(28),Math.Min(w,z(110)),z(28));card.Controls.Add(link);}}
scroll.Controls.Add(card);y+=h+z(10);
}
if(page=="agency")notice.Text=T("agencyHint");if(standard)notice.Text=query==""?T("stdHint"):string.Format(T("found"),matches);
if(y==0)scroll.Controls.Add(new Label{Text=T("notFound"),AutoSize=true,Location=new Point(gap,10),ForeColor=muted});
}finally{scroll.ResumeLayout(true);busy=false;}
}
}}







