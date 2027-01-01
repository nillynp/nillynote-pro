using System;
using System.Windows.Forms;
using System.Drawing;
using System.Drawing.Drawing2D;
using ButtonUI=NillyHub.AkButton;
using Glyph=NillyHub.AkIcon;
using Kind=NillyHub.AkKind;
using Draw=NillyHub.AkDraw;

namespace NillyNotePro
{
    internal sealed partial class MainForm
    {
        private Panel _suiteBar;
        private Welcome _home;
        private Button _account;
        private Label _welcomeStatus;
        private Label _logo;
        private bool _welcome;
        private ButtonUI ActionButton(Control host,string caption,Glyph icon,int width,Kind kind,Action run) {
            var b=new ButtonUI {Width=width,Height=44,Text=caption,Icon=icon,Kind=kind,Radius=11,Font=new Font("Segoe UI",10f,FontStyle.Bold),Cursor=Cursors.Hand};
            b.Click+=delegate { run(); };
            host.Controls.Add(b);
            return b;
        }
        private void BuildSuiteBar() {
            _suiteBar=new Panel{Dock=DockStyle.Top,Height=61};

            _logo=new Label {Text="NillyNote Pro",Font=new Font("Segoe UI",11.5f,FontStyle.Bold),Bounds=new Rectangle(50,0,180,60),TextAlign=ContentAlignment.MiddleLeft};
            _suiteBar.Controls.Add(_logo);
            var logo=NillyHub.IconLoader.LoadEmbeddedResourceIcon("NillyNotePro.ico",22);
            if(logo==null && Icon!=null)logo=Icon.ToBitmap();
            _suiteBar.Paint+=delegate(object sender,PaintEventArgs e) {
                if(logo!=null)e.Graphics.DrawImage(logo,20,19,22,22);
                using(var p=new Pen(_theme.Border))e.Graphics.DrawLine(p,0,60,_suiteBar.Width,60);
            };
            _suiteBar.Disposed+=delegate {if(logo!=null)logo.Dispose();};
            _account=new Button {Text="",FlatStyle=FlatStyle.Flat,Width=57,Height=42,Cursor=Cursors.Hand,AccessibleName="Λογαριασμός"};
            _account.FlatAppearance.BorderSize=0;
            _account.Paint+=delegate(object sender,PaintEventArgs e){
                var g=e.Graphics;g.SmoothingMode=SmoothingMode.AntiAlias;
                var c=_owner==""?_theme.EditorFg:_theme.Accent;
                using(var brush=new SolidBrush(_theme.TabHoverBg))g.FillEllipse(brush,4,5,32,32);
                using(var p=new Pen(_owner==""?_theme.MutedFg:c,1f))g.DrawEllipse(p,4,5,32,32);
                Draw.DrawIcon(g,Glyph.Person,20,21,19,c);
                using(var p=new Pen(c,1.5f))g.DrawLines(p,new Point[]{new Point(43,19),new Point(47,23),new Point(51,19)});
            };
            _account.Click+=delegate{ShowAccountMenu();};
            _suiteBar.Controls.Add(_account);
            var open=ActionButton(_suiteBar,"Άνοιγμα",Glyph.Folder,106,Kind.Ghost,OpenFileDialogFlow);
            var save=ActionButton(_suiteBar,"Αποθήκευση",Glyph.Save,137,Kind.Ghost,delegate{SaveActiveTab(false);});
            open.Height=save.Height=36;
            open.Font=save.Font=new Font("Segoe UI",9.5f);
            _suiteBar.Layout+=delegate{
                int w=_suiteBar.Width;
                _account.Location=new Point(w-76,9);
                save.Location=new Point(w-220,12);
                save.Visible=w>570 && !_welcome;
                open.Location=new Point(w-(_welcome || w<=570 ? 194:334),12);
                open.Visible=w>410;
            };
            _home=new Welcome{Dock=DockStyle.Fill};
            _editorHost.Controls.Add(_home);
            _home.BringToFront();
            _home.Click+=delegate{_editor.Focus();};
            _home.Visible=false;
            var create=ActionButton(_home,"Νέα σημείωση",Glyph.Edit,181,Kind.Primary,delegate{HideStart();_editor.Focus();});
            var browse=ActionButton(_home,"Άνοιγμα αρχείου",Glyph.Folder,192,Kind.Secondary,OpenFileDialogFlow);
            var word=ActionButton(_home,"Έγγραφο Word",Glyph.Plus,162,Kind.Ghost,delegate{CreateNewWordTab(null,true);});
            var sheet=ActionButton(_home,"Φύλλο Excel",Glyph.Plus,151,Kind.Ghost,delegate{CreateNewSheetTab(null,null,true);});
            word.Font=sheet.Font=new Font("Segoe UI",9.5f);
            _home.Layout+=delegate{
                int cx=_home.Width/2, y=_home.ActionsY;
                create.Location=new Point(cx-192,y);
                browse.Location=new Point(cx+1,y);
                word.Location=new Point(cx-157,y+51);
                sheet.Location=new Point(cx+5,y+51);
            };
            Shown+=delegate {
                if(_welcome)_editor.Focus();
                if(_unreadable)MessageBox.Show(this,"Η επαναφορά απέτυχε. Τα προηγούμενα πρόχειρα διατηρήθηκαν. Αποθήκευσε τις αλλαγές σε αρχεία.","NillyNote Pro");
            };
            _statusPanel.Height=32;
            _welcomeStatus=new Label{Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,Font=new Font("Segoe UI",9f)};
            _statusPanel.Controls.Add(_welcomeStatus);
            _welcomeStatus.Visible=false;
        }
        private void ShowAccountMenu() {
            var menu=NillyHub.HubMenuColors.CreateMenu(_darkMode,new Font("Segoe UI",10f));
            var header=menu.Items.Add(Member?"Nilly Graphics   ·   Συνδεδεμένος":"Nilly Graphics   ·   Επισκέπτης");
            header.ForeColor=_theme.Accent;
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(Member?"Ο λογαριασμός μου":"Σύνδεση / Εγγραφή",null,delegate {BeginInvoke((Action)ManageAccount);});
            menu.Items.Add(_darkMode?"Φωτεινό θέμα":"Σκούρο θέμα",null,delegate{ChangeTheme();});
            foreach(ToolStripItem item in menu.Items)if(!(item is ToolStripSeparator))item.Padding=new Padding(10,9,10,9);
            menu.Closed+=delegate {BeginInvoke((Action)delegate{menu.Dispose();});};
            menu.Show(_account,new Point(_account.Width-menu.PreferredSize.Width,_account.Height+4));
        }
        private void StyleSuite() {
            _suiteBar.BackColor=_theme.MenuBg;
            _welcomeStatus.ForeColor=_theme.MutedFg;
            _logo.ForeColor=_theme.EditorFg;
            _home.Theme=_theme;
            _home.BackColor=_theme.EditorBg;
            foreach(Control bar in new Control[]{_suiteBar,_home}) {
                foreach(Control c in bar.Controls)if(c is ButtonUI)((ButtonUI)c).Dark=_darkMode;
                bar.Invalidate(true);
            }
        }
        private void ShowStart() {
            _welcome=true;
            _welcomeStatus.Text=Member?"Τοπική αποθήκευση στο προφίλ":"Επισκέπτης  ·  Τοπική επεξεργασία";
            _welcomeStatus.Visible=true;
            _lblPos.Visible=_lblStats.Visible=_lblZoom.Visible=_lblEnc.Visible=_lblEol.Visible=false;
            // Keep typing, paste and IME input directed to the live editor.
            _textWrap.Dock=DockStyle.None;
            _textWrap.Bounds=new Rectangle(-128,-128,100,100);
            _home.Visible=true;
            _tabBar.Visible=false;
            _suiteBar.PerformLayout();
        }
        private void HideStart() {
            if(!_welcome)return;
            _welcome=false;
            _welcomeStatus.Visible=false;
            _lblPos.Visible=_lblStats.Visible=_lblZoom.Visible=true;
            UpdateResponsiveStatus();
            _home.Visible=false;
            _textWrap.Dock=DockStyle.Fill;
            _tabBar.Visible=true;
            _suiteBar.PerformLayout();
        }
    }

    internal sealed class Welcome : Panel
    {
        internal NoteTheme Theme;
        internal int ActionsY {get{return Height<405 ? Height/2 : Height/2+74;}}
        internal Welcome(){DoubleBuffered=true;ResizeRedraw=true;}
        protected override void OnPaint(PaintEventArgs e) {
            base.OnPaint(e);
            if(Theme==null)return;
            var g=e.Graphics;
            g.SmoothingMode=SmoothingMode.AntiAlias;
            int y=ActionsY;
            if(Height>=405) {
                var state=g.Save();
                g.TranslateTransform(Width/2,y-195);
                float scale=Math.Min(1f,(Height-285)/210f);
                g.ScaleTransform(scale,scale);
                DrawNotebook(g);
                g.Restore(state);
            }
            var flags=TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding;
            using(var h=new Font("Segoe UI",Width<560?17f:23f,FontStyle.Bold))
                TextRenderer.DrawText(g,"Γράψε μια νέα σημείωση",h,new Rectangle(0,y-103,Width,46),Theme.EditorFg,flags);
            using(var p=new Font("Segoe UI",Width<560?9f:11f))
                TextRenderer.DrawText(g,Width<560?"Ξεκίνα να γράφεις ή σύρε ένα αρχείο εδώ.":"Ξεκίνα να γράφεις ή σύρε εδώ ένα αρχείο κειμένου, Word ή Excel.",p,new Rectangle(0,y-54,Width,28),Theme.MutedFg,flags);
        }
        private static void Box(Graphics g,string hex,float x,float y,float w,float h,float r) {
            using(var path=Draw.RoundRect(x,y,w,h,r))
            using(var b=new SolidBrush(ColorTranslator.FromHtml("#"+hex)))g.FillPath(b,path);
        }
        private static void DrawNotebook(Graphics g) {
            var state=g.Save();
            g.RotateTransform(-15);
            Box(g,"245561",-69,-48,85,101,8);
            for(int i=0;i<5;i++)Box(g,"71CDDB",-60,-36+10*i,38,3,1);
            g.Restore(state);
            state=g.Save();g.RotateTransform(14);
            Box(g,"494877",-10,-54,74,108,8);
            Box(g,"AFA9FF",50,-42,8,18,3);
            Box(g,"F3B05B",50,-19,8,18,3);
            g.Restore(state);
            Box(g,"D1B89C",-43,-57,89,118,8);
            Box(g,"FFF3DF",-43,-61,89,118,8);
            Box(g,"F65A39",-29,-41,44,7,3);
            for(int i=0;i<6;i++)Box(g,"AEA493",-29,-21+i*11,i==5?32:59,3,1);
            for(int i=0;i<7;i++) {
                Box(g,"75685B",-38,-48+i*15,6,6,3);
                Box(g,"F4B43E",-50,-48+i*15,15,5,2);
            }
            state=g.Save();g.TranslateTransform(46,15);g.RotateTransform(33);
            Box(g,"FFAD40",-8,-44,16,75,3);
            Box(g,"F88212",1,-33,7,63,2);
            Box(g,"FFE6AE",-5,-28,3,55,1);
            Box(g,"413A50",-8,-37,16,6,1);
            using(var b=new SolidBrush(Color.FromArgb(245,202,143)))g.FillPolygon(b,new Point[]{new Point(-8,30),new Point(8,30),new Point(0,49)});
            g.FillPolygon(Brushes.MidnightBlue,new Point[]{new Point(-3,42),new Point(3,42),new Point(0,49)});
            g.Restore(state);
        }
    }
}