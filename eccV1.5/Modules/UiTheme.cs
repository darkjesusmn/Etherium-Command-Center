using System;
using System.Drawing;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows.Forms;

namespace Ecc {
    public sealed class UiPalette {
        public string Name { get; private set; }
        public Color Background, Panel, PanelAlt, Field, Border, Shell, Edge, Accent, AccentAlt;
        public Color Text, TextSoft, Success, Error, Warning, Muted, ButtonText;
        public Color Focus, Selection, SelectionText, InfoText, SuccessText, WarningText, ErrorText;
        internal UiPalette(string name, int background, int panel, int panelAlt, int field, int accent) {
            Name=name; Background=Hex(background); Panel=Hex(panel); PanelAlt=Hex(panelAlt); Field=Hex(field);
            Shell=Background; Border=Blend(Panel,Hex(0xC5CCDA),0.27); Edge=Blend(Panel,Hex(0xC5CCDA),0.40);
            Accent=Hex(accent); AccentAlt=Blend(Accent,Color.White,0.22);
            Text=Hex(0xE5E9F4); TextSoft=Hex(0xB4BED1); Muted=Hex(0x8F9CB4); ButtonText=Color.White;
            // Action backgrounds are deliberately darker than text/status colours.
            Success=Blend(Hex(0x287454),Accent,.18); Error=Blend(Hex(0xA53E4D),Accent,.18); Warning=Blend(Hex(0x82601F),Accent,.18);
            Focus=AccentAlt;Selection=Accent;SelectionText=ButtonText;
            InfoText=AccentAlt;SuccessText=Hex(0x75D9A9);WarningText=Hex(0xF0C65C);ErrorText=Hex(0xFF8B96);
        }
        internal static UiPalette Redesigned(string name,int background,int panel,int panelAlt,int field,int accent,int highlight,int text,int soft,int muted,int border) {
            var p=new UiPalette(name,background,panel,panelAlt,field,accent);
            p.Text=Hex(text);p.TextSoft=Hex(soft);p.Muted=Hex(muted);p.Border=p.Edge=Hex(border);
            p.AccentAlt=p.Focus=p.InfoText=Hex(highlight);p.Selection=p.Accent;p.SelectionText=p.ButtonText;
            // Status meanings are separate from dark button fills with white captions.
            p.Success=Hex(0x18553B);p.Error=Hex(0x7E293A);p.Warning=Hex(0x67470E);
            p.SuccessText=Hex(0x86E2B2);p.ErrorText=Hex(0xFFA1AC);p.WarningText=Hex(0xF3D07B);
            return p;
        }
        internal static Color Hex(int rgb) { return Color.FromArgb((rgb>>16)&255,(rgb>>8)&255,rgb&255); }
        internal static Color Blend(Color a,Color b,double t) {
            return Color.FromArgb((int)(a.R*(1-t)+b.R*t),(int)(a.G*(1-t)+b.G*t),(int)(a.B*(1-t)+b.B*t));
        }
    }
    // One selection across the shell and all server desktops. Route changes made
    // by the host are silent so a guarded command can restore its previous page.
    public sealed class DesktopNavigation : UserControl {
        private static readonly string[] globals = {"Dashboard","Performance","Profiles","Operations","Discord","Settings"};
        private readonly System.Collections.Generic.Dictionary<string,RouteButton> routes =
            new System.Collections.Generic.Dictionary<string,RouteButton>(StringComparer.Ordinal);
        private readonly Label heading;
        private string selected;
        private bool arranging;
        public event EventHandler NavigationRequested;
        public DesktopNavigation(UiPalette palette) {
            if(palette==null)throw new ArgumentNullException("palette");
            TabStop=false;
            AutoScroll=true;
            DoubleBuffered=true;
            AccessibleName="ECC navigation";
            BackColor=palette.Background;
            SuspendLayout();
            foreach(string key in globals)AddRoute(key,key);
            heading=new Label {Text="SERVERS", AccessibleName="Server profiles", TextAlign=ContentAlignment.MiddleLeft,
                ForeColor=palette.TextSoft, BackColor=palette.Background, TabStop=false};
            Controls.Add(heading);
            UiThemes.Attach(this,palette);
            SelectedKey="Dashboard";
            ArrangeRows();
            ResumeLayout(true);
        }
        private void AddRoute(string key,string label) {
            var button=new RouteButton(this,key,label,Controls.Count);
            routes.Add(key,button);
            Controls.Add(button);
        }
        public string SelectedKey {
            get{return selected;}
            set {
                string next=String.IsNullOrEmpty(value)?null:value;
                if(next==selected)return;
                if(next!=null&&!routes.ContainsKey(next))throw new ArgumentException("Unknown route.","value");
                string old=selected;
                selected=next;
                if(old!=null)routes[old].SelectRoute(false);
                if(next!=null)routes[next].SelectRoute(true);
            }
        }
        public void SetRouteEnabled(string key,bool enabled) {
            RouteButton button;
            if(!routes.TryGetValue(key,out button))throw new ArgumentException("Unknown route.","key");
            button.Enabled=enabled;
        }
        public void SetProfiles(string[] keys,string[] labels) {
            var started = System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome = "failed";
            try {
                if(keys==null||labels==null||keys.Length!=labels.Length)
                    throw new ArgumentException("Supply one label per profile key.");
                int start=globals.Length+1;
                bool unchanged=Controls.Count==start+keys.Length;
                var seen=new System.Collections.Generic.HashSet<string>(globals,StringComparer.Ordinal);
                for(int i=0;i<keys.Length;i++){
                    if(String.IsNullOrWhiteSpace(keys[i])||String.IsNullOrWhiteSpace(labels[i])||!seen.Add(keys[i]))
                        throw new ArgumentException("Profile labels and distinct nonempty keys are required.");
                    if(unchanged)unchanged=keys[i]==(string)Controls[start+i].Tag&&labels[i]==Controls[start+i].Text;
                }
                if(unchanged) { outcome = null; return; }
                if(selected!=null&&!seen.Contains(selected))SelectedKey="Dashboard";
                var offset=AutoScrollPosition;
                string focused=ActiveControl==null?null:ActiveControl.Tag as string;
                bool keepFocus=ContainsFocus;
                SuspendLayout();
                try {
                    for(int i=Controls.Count-1;i>=start;i--){
                        var row=(RouteButton)Controls[i];
                        string key=(string)row.Tag;
                        if(!seen.Contains(key)){routes.Remove(key);row.Dispose();}
                    }
                    for(int i=0;i<keys.Length;i++){
                        RouteButton row;
                        if(!routes.TryGetValue(keys[i],out row))AddRoute(keys[i],labels[i]);
                        else if(row.Text!=labels[i])row.SetLabel(labels[i]);
                        row=routes[keys[i]];
                        if(Controls[start+i]!=row)Controls.SetChildIndex(row,start+i);
                        row.TabIndex=start+i;
                    }
                    ArrangeRows();
                } finally { ResumeLayout(true); }
                AutoScrollPosition=new Point(0,-offset.Y);
                if(keepFocus&&focused!=null)routes[routes.ContainsKey(focused)?focused:"Dashboard"].Focus();
                outcome = "completed";
            } finally {
                if (outcome != null) {
                    try {
                        var trace = System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                        if (trace != null) trace("UiTheme.cs",
                            "Update server navigation rows to match the configured profiles",
                            "Navigation could not apply the profile list. Check for duplicate or reserved keys and supply one nonblank label per key before refreshing.", started, outcome);
                    } catch { /* Diagnostics must not change the operation result. */ }
                }
            }
        }
        protected override void OnResize(EventArgs e){base.OnResize(e);ArrangeRows();}
        protected override void OnFontChanged(EventArgs e){base.OnFontChanged(e);ArrangeRows();}
        private void ArrangeRows() {
            if(heading==null||arranging||IsDisposed)return;
            arranging=true;
            SuspendLayout();
            try {
                int step=Math.Max(36,Font.Height+20);
                int height=Controls.Count*step+6;
                AutoScrollMinSize=new Size(0,height);
                int width=ClientSize.Width-10;
                if(!VerticalScroll.Visible&&height>ClientSize.Height)width-=SystemInformation.VerticalScrollBarWidth;
                int y=AutoScrollPosition.Y+4;
                foreach(Control row in Controls){
                    row.SetBounds(5,y,Math.Max(1,width),step-3);
                    y+=step;
                }
            } finally {ResumeLayout(true);arranging=false;}
        }
        private void ActivateRoute(RouteButton button) {
            SelectedKey=(string)button.Tag;
            var request=NavigationRequested;
            if(request!=null)request(this,EventArgs.Empty);
        }
        private sealed class RouteButton : Button {
            private static readonly Point[] pulse={new Point(0,9),new Point(4,9),new Point(6,2),new Point(10,14),new Point(12,9),new Point(16,9)};
            private static readonly Point[] layer={new Point(0,5),new Point(8,1),new Point(16,5),new Point(8,9)};
            private static readonly Point[] play={new Point(3,1),new Point(15,8),new Point(3,15)};
            private readonly DesktopNavigation owner;
            private bool current;
            public RouteButton(DesktopNavigation owner,string key,string label,int index) {
                this.owner=owner;Name="Route_"+key;Tag=key;TabIndex=index;
                FlatStyle=FlatStyle.Flat;UseVisualStyleBackColor=false;
                TextAlign=ContentAlignment.MiddleLeft;UseMnemonic=false;AutoEllipsis=true;
                Padding=new Padding(31,0,2,0);
                BackColor=owner.BackColor;
                SetLabel(label);
            }
            internal void SetLabel(string label){Text=label;AccessibleName=label;}
            internal void SelectRoute(bool active) {
                current=active;
                AccessibleDescription=active?"Current page":null;
                var p=UiThemes.AttachedPalette(this);
                BackColor=active?p.PanelAlt:p.Background;
                Invalidate();
            }
            protected override void OnClick(EventArgs e){
                owner.ActivateRoute(this);
                base.OnClick(e);
            }
            protected override bool ProcessCmdKey(ref Message msg,Keys keyData) {
                int index=owner.Controls.IndexOf(this),step;
                switch(keyData) {
                    case Keys.Enter: PerformClick();return true;
                    case Keys.Home:index=-1;step=1;break;
                    case Keys.End:index=owner.Controls.Count;step=-1;break;
                    case Keys.Up:step=-1;break;
                    case Keys.Down:step=1;break;
                    default:return base.ProcessCmdKey(ref msg,keyData);
                }
                for(index+=step;index>=0&&index<owner.Controls.Count;index+=step){
                    var next=owner.Controls[index] as RouteButton;
                    if(next!=null&&next.CanSelect){next.Focus();owner.ScrollControlIntoView(next);break;}
                }
                return true;
            }
            protected override void OnPaint(PaintEventArgs e) {
                base.OnPaint(e);
                if(!Enabled||Width<4||Height<4)return;
                var p=UiThemes.AttachedPalette(this);
                var g=e.Graphics;
                Color ink=p.Name=="High Contrast"?p.Text:p.Focus;
                using(var pen=new Pen(current||Focused?ink:p.Background)){
                    g.DrawRectangle(pen,0,0,Width-1,Height-1);
                    if(current)g.DrawRectangle(pen,1,1,Width-3,Height-3);
                    pen.Color=current?ink:p.Text; pen.Width=1.6f;
                    var saved=g.Save();
                    try {
                        g.TranslateTransform(10,(Height-16)/2);
                        g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                        switch((string)Tag){
                            case "Dashboard":
                                for(int i=0;i<4;i++)g.DrawRectangle(pen,(i%2)*9,(i/2)*9,6,6);break;
                            case "Performance":
                                g.DrawLines(pen,pulse);break;
                            case "Profiles":
                                g.DrawPolygon(pen,layer);
                                g.DrawLine(pen,0,10,8,14);g.DrawLine(pen,8,14,16,10);break;
                            case "Operations":
                                g.DrawPolygon(pen,play);break;
                            case "Discord":
                                g.DrawRectangle(pen,1,2,14,10);g.DrawLine(pen,4,12,4,15);g.DrawLine(pen,4,15,8,12);
                                g.DrawEllipse(pen,5,6,1,1);g.DrawEllipse(pen,10,6,1,1);break;
                            case "Settings":
                                g.DrawEllipse(pen,3,3,10,10);g.DrawEllipse(pen,6,6,4,4);
                                for(int i=0;i<8;i++){
                                    double angle=i*Math.PI/4;
                                    float x=(float)Math.Cos(angle),y=(float)Math.Sin(angle);
                                    g.DrawLine(pen,8+x*5,8+y*5,8+x*8,8+y*8);
                                }break;
                            default:
                                g.DrawRectangle(pen,1,1,14,5);g.DrawRectangle(pen,1,10,14,5);
                                g.DrawLine(pen,4,3,4,4);g.DrawLine(pen,4,12,4,13);break;
                        }
                    } finally {g.Restore(saved);}
                }
            }
        }
    }
    // Styling follows control ownership. Event handlers carry no global control registry,
    // workers, fonts or timers; a disposed control releases its entire theme attachment.
    public static class UiThemes {
        public static readonly string[] Names={"Midnight","Dark","High Contrast","Forest","Violet","Graphite","Ocean","Copper","Arctic","Rose"};
        private static readonly ConditionalWeakTable<Control,StyleState> states=new ConditionalWeakTable<Control,StyleState>();
        private sealed class StyleState {
            internal UiPalette Palette; internal bool Applying;
            internal Color AuthoredBack, AuthoredFore;
            internal bool OwnsListDrawing,ListReconcilePending;internal int ListItemHeight;
            internal StyleState(UiPalette palette,Control control) { Palette=palette;AuthoredBack=control.BackColor;AuthoredFore=control.ForeColor; }
        }
        public static UiPalette Get(string name) {
            switch(name) {
                // Preview keeps Midnight's persisted identity and picker selection.
                case "eccV1.5": return UiPalette.Redesigned("Midnight",0x030717,0x09132B,0x142348,0x040C20,0x6022B7,0x32F5FF,0xF6FAFF,0xC9DDF8,0xA0B9D8,0x27BACC);
                case "Dark": return UiPalette.Redesigned("Dark",0x111214,0x1C1E21,0x292C30,0x15171A,0x37495D,0xAFCFFF,0xF5F6F8,0xD0D4DA,0xB7BEC8,0x8795A6);
                case "High Contrast":
                    var contrast=new UiPalette("High Contrast",0x000000,0x000000,0x101010,0x000000,0x003C7A);
                    contrast.Text=contrast.TextSoft=contrast.Muted=contrast.ButtonText=Color.White;
                    contrast.Border=contrast.Edge=Color.White;contrast.AccentAlt=Color.Cyan;
                    contrast.Success=UiPalette.Hex(0x004400);contrast.Error=UiPalette.Hex(0x660000);contrast.Warning=UiPalette.Hex(0x594400);
                    return contrast;
                case "Slate": return Get("Dark"); // Migrate the retired preset without losing saved selection.
                case "Forest": return UiPalette.Redesigned("Forest",0x101B16,0x1A2B22,0x273C30,0x12231A,0x235B40,0x89E0AE,0xEFF8F0,0xCEDDD0,0xB3CCB9,0x819E89);
                case "Ember": return Get("High Contrast");
                case "Violet": return UiPalette.Redesigned("Violet",0x191522,0x292136,0x382D49,0x201A2C,0x583879,0xD6B3FF,0xF6F0FF,0xDDD0EC,0xC5B5D7,0xA18CB8);
                case "Graphite": return UiPalette.Redesigned("Graphite",0x171B20,0x242B33,0x333D47,0x1B2229,0x3D5266,0xBDD8EE,0xF1F6FA,0xD0DFE8,0xB5CAD7,0x90A6B5);
                case "Ocean": return UiPalette.Redesigned("Ocean",0x0B1C24,0x12303B,0x1E414B,0x0C2530,0x15556A,0x83DDE8,0xEDF9FC,0xCAE4E9,0xACCDD5,0x7CA4AF);
                case "Copper": return UiPalette.Redesigned("Copper",0x20170F,0x32251B,0x453324,0x281D14,0x714620,0xF1BE8B,0xFFF5E9,0xE9D7C2,0xD2BBA0,0xB49A7D);
                case "Arctic": return UiPalette.Redesigned("Arctic",0x14212B,0x213442,0x2D4555,0x182B37,0x32546C,0xB4E7FF,0xF1FAFF,0xD5EAF5,0xBED6E4,0x9AB7C8);
                case "Rose": return UiPalette.Redesigned("Rose",0x21141C,0x34232E,0x462F3D,0x281A23,0x71344E,0xFFB2CF,0xFFF1F6,0xEBD0DD,0xD6B5C7,0xB28B9F);
                default: return UiPalette.Redesigned("Midnight",0x0C1322,0x18243A,0x24334C,0x101B2D,0x294C82,0xA0C8FF,0xF0F5FF,0xCBD9EE,0xB0C3DF,0x819BBC);
            }
        }
        private static bool Is(Color a,int rgb) { return a.ToArgb()==UiPalette.Hex(rgb).ToArgb(); }
        public static UiPalette AttachedPalette(Control control){
            for(var current=control;current!=null;current=current.Parent){StyleState state;if(states.TryGetValue(current,out state))return state.Palette;}
            return Get(null);
        }
        private static bool Input(Control c) { return c is TextBoxBase || c is ComboBox || c is ListBox || c is ListView || c is NumericUpDown || c is TreeView; }
        private static Color Background(Control c,Color old,UiPalette p) {
            if(old.A==0) return old; // Preserve inherited/transparent backgrounds.
            if(Input(c))return p.Field; // White may be a high-contrast border, never an input background.
            if(c is Button&&!c.Enabled)return p.Field;
            if(c is Button && old==p.AccentAlt)return p.Accent;
            if(old==p.Background||old==p.Panel||old==p.PanelAlt||old==p.Field||old==p.Shell||old==p.Border||old==p.Edge||old==p.Accent||old==p.AccentAlt||old==p.Success||old==p.Error||old==p.Warning)return old;
            if(Is(old,0x0F121E)||Is(old,0x0C0E18))return p.Background;
            if(Is(old,0x1F2434))return p.Panel;
            if(Is(old,0x262C3F))return p.PanelAlt;
            if(Is(old,0x181D2B))return p.Field;
            if(Is(old,0x131724))return p.Shell;
            if(Is(old,0x588EFF))return p.Accent;
            if(Is(old,0x7AA8FF))return c is Button?p.Accent:p.AccentAlt;
            if(Is(old,0x404862))return p.Border;
            if(Is(old,0x566182))return p.Edge;
            if(Is(old,0x4AC98A))return p.Success;
            if(Is(old,0xEF6868))return p.Error;
            if(Is(old,0xF0C65C))return p.Warning;
            if(c is Button) {
                float hue=old.GetHue();
                if(old.GetSaturation()>.20 && old.GetBrightness()>.13) {
                    if(hue<20||hue>335)return p.Error;
                    if(hue<65)return p.Warning;
                    if(hue<170)return p.Success;
                    return p.Accent;
                }
                return p.PanelAlt;
            }
            if(Input(c))return p.Field;
            if(c is Form || c is TabPage)return p.Background;
            if(old.IsSystemColor || old.GetBrightness()<.30)return p.Panel;
            return old;
        }
        private static Color Foreground(Control c,Color old,UiPalette p) {
            var navigation=c.Parent as DesktopNavigation;
            if(navigation!=null&&c is Button&&c.Enabled)
                return navigation.SelectedKey==(string)c.Tag&&p.Name!="High Contrast"?p.Focus:p.Text;
            if(c is Button)return c.Enabled?p.ButtonText:p.TextSoft;
            if(Input(c)&&old==Color.Black)return p.Text;
            if(old==p.Accent)return p.AccentAlt;
            if(Is(old,0xE5E9F4)||Is(old,0xF5F7FC)||old.IsSystemColor||old==Color.Gainsboro)return p.Text;
            if(Is(old,0xA0AAC2)||Is(old,0x616A84)||old==Color.SlateGray)return p.TextSoft;
            if(Is(old,0x588EFF)||Is(old,0x7AA8FF)||Is(old,0x6EA5FF))return p.AccentAlt;
            if(Is(old,0x4AC98A))return p.Name=="High Contrast"?UiPalette.Hex(0x75D9A9):p.SuccessText;
            if(Is(old,0xEF6868))return p.Name=="High Contrast"?UiPalette.Hex(0xFF8B96):p.ErrorText;
            if(Is(old,0xF0C65C))return p.Name=="High Contrast"?UiPalette.Hex(0xF0C65C):p.WarningText;
            if(Is(old,0x8F9CB4)&&p.Name!="High Contrast")return p.Muted;
            // Keep authored log severity and graph series colours distinguishable.
            return old;
        }
        // Dashboard refresh is UI-thread only. Compare the final themed colors,
        // rather than repeatedly assigning authored colors that events remap.
        public static void SetDashboardButton(Button button,bool enabled,Color back,Color fore,Color border) {
            if(button==null||button.IsDisposed)return;
            StyleState state;
            if(states.TryGetValue(button,out state)) {
                state.AuthoredBack=back;state.AuthoredFore=fore;
                bool wasApplying=state.Applying;
                state.Applying=true;
                try { if(button.Enabled!=enabled)button.Enabled=enabled; }
                finally { state.Applying=wasApplying; }
                var expectedBack=Background(button,back,state.Palette);
                var expectedFore=Foreground(button,fore,state.Palette);
                if(button.BackColor.ToArgb()!=expectedBack.ToArgb()||button.ForeColor.ToArgb()!=expectedFore.ToArgb()
                    ||button.UseVisualStyleBackColor||button.FlatStyle!=FlatStyle.Flat||button.FlatAppearance.BorderSize!=1)
                    Apply(button,state);
            } else {
                if(button.Enabled!=enabled)button.Enabled=enabled;
                if(button.BackColor.ToArgb()!=back.ToArgb())button.BackColor=back;
                if(button.ForeColor.ToArgb()!=fore.ToArgb())button.ForeColor=fore;
            }
            // Keep the authored dashboard border except for visible keyboard focus.
            var expectedBorder=state!=null&&state.Palette.Name!="High Contrast"&&button.Focused?state.Palette.Focus:border;
            if(button.FlatAppearance.BorderColor.ToArgb()!=expectedBorder.ToArgb())button.FlatAppearance.BorderColor=expectedBorder;
        }
        public static void SetDashboardLabel(Label label,string text) {
            if(label==null||label.IsDisposed)return;
            text=text??String.Empty;
            if(!String.Equals(label.Text,text,StringComparison.Ordinal))label.Text=text;
        }
        public static void SetDashboardLabel(Label label,string text,Color fore) {
            if(label==null||label.IsDisposed)return;
            SetDashboardLabel(label,text);
            SetDashboardColor(label,fore,false);
        }
        public static void SetDashboardBackground(Control control,Color back) {
            SetDashboardColor(control,back,true);
        }
        private static void SetDashboardColor(Control control,Color authored,bool background) {
            if(control==null||control.IsDisposed)return;
            StyleState state;
            bool attached=states.TryGetValue(control,out state);
            Color expected=authored;
            if(attached) {
                if(background){state.AuthoredBack=authored;expected=Background(control,authored,state.Palette);}
                else {state.AuthoredFore=authored;expected=Foreground(control,authored,state.Palette);}
            }
            Color actual=background?control.BackColor:control.ForeColor;
            if(actual.ToArgb()==expected.ToArgb())return;
            bool wasApplying=attached&&state.Applying;
            if(attached)state.Applying=true;
            try {if(background)control.BackColor=expected;else control.ForeColor=expected;}
            finally {if(attached)state.Applying=wasApplying;}
        }
        public static void Attach(Control root,UiPalette palette) {
            if(root==null || root.IsDisposed || palette==null)return;
            StyleState state;
            if(!states.TryGetValue(root,out state)) {
                if((root is Label||root is CheckBox||root is RadioButton||root is GroupBox||root is FlowLayoutPanel||root is TableLayoutPanel) &&
                    !TypeDescriptor.GetProperties(root)["BackColor"].ShouldSerializeValue(root))root.BackColor=Color.Transparent;
                state=new StyleState(palette,root); states.Add(root,state);
                root.ControlAdded+=ChildAdded; root.BackColorChanged+=BackChanged; root.ForeColorChanged+=ForeChanged;
                root.Disposed+=Disposed;
                root.EnabledChanged+=ColorChanged;
                if(root is ToolStrip)((ToolStrip)root).ItemAdded+=StripItemAdded;
                if(root is Button){root.Paint+=PaintDisabledButton;root.GotFocus+=FocusChanged;root.LostFocus+=FocusChanged;}
                var combo=root as ComboBox;
                if(combo!=null){combo.DrawMode=DrawMode.OwnerDrawFixed;combo.DrawItem+=DrawCombo;}
                var tabs=root as TabControl;
                if(tabs!=null && tabs.DrawMode==TabDrawMode.Normal){tabs.DrawMode=TabDrawMode.OwnerDrawFixed;tabs.DrawItem+=DrawTab;}
                if(root.GetType()==typeof(ListBox)){root.FontChanged+=ListStyleChanged;root.HandleCreated+=ListHandleCreated;}
            } else state.Palette=palette;
            Apply(root,state);
            foreach(Control child in root.Controls)Attach(child,palette);
        }
        private static void ChildAdded(object sender,ControlEventArgs e) {
            StyleState state; if(states.TryGetValue((Control)sender,out state))Attach(e.Control,state.Palette);
        }
        private static void ColorChanged(object sender,EventArgs e) {
            StyleState state; var control=(Control)sender;
            if(states.TryGetValue(control,out state)&&!state.Applying)Apply(control,state);
        }
        private static void FocusChanged(object sender,EventArgs e) {
            var control=(Control)sender;StyleState state;
            if(control is Button&&states.TryGetValue(control,out state)&&state.Palette.Name!="High Contrast"&&!state.Applying) {
                ((Button)control).FlatAppearance.BorderColor=control.Focused?state.Palette.Focus:state.Palette.Border;
            }
        }
        private static void BackChanged(object sender,EventArgs e){
            StyleState state;var control=(Control)sender;
            if(states.TryGetValue(control,out state)&&!state.Applying){state.AuthoredBack=control.BackColor;Apply(control,state);}
        }
        private static void ForeChanged(object sender,EventArgs e){
            StyleState state;var control=(Control)sender;
            if(states.TryGetValue(control,out state)&&!state.Applying){state.AuthoredFore=control.ForeColor;Apply(control,state);}
        }
        // Keep authored status captions when a strip is attached or restyled.
        // The renderer still owns selected and disabled text.
        private static Color StripText(UiPalette p,Color authored){
            if(p.Name=="High Contrast")return p.Text;
            if(authored==p.SuccessText||authored==p.Success||Is(authored,0x4AC98A))return p.SuccessText;
            if(authored==p.WarningText||authored==p.Warning||Is(authored,0xF0C65C))return p.WarningText;
            if(authored==p.ErrorText||authored==p.Error||Is(authored,0xEF6868))return p.ErrorText;
            if(authored==p.InfoText||authored==p.Accent||Is(authored,0x588EFF))return p.InfoText;
            return p.Text;
        }
        private static void StyleStripItem(ToolStripItem item,UiPalette p){
            item.ForeColor=StripText(p,item.ForeColor);
            item.BackColor=p.Panel;
            var host=item as ToolStripControlHost;
            if(host!=null)Attach(host.Control,p);
        }
        private static void StripItemAdded(object sender,ToolStripItemEventArgs e){
            StyleState state;
            if(states.TryGetValue((ToolStrip)sender,out state)&&state.Palette.Name!="High Contrast")
                StyleStripItem(e.Item,state.Palette);
        }
        private static void Apply(Control c,StyleState state) {
            if(c.IsDisposed)return; state.Applying=true;
            try {
                var p=state.Palette;
                c.BackColor=Background(c,state.AuthoredBack,p); c.ForeColor=Foreground(c,state.AuthoredFore,p);
                var button=c as Button;
                if(button!=null) { button.UseVisualStyleBackColor=false; button.FlatStyle=FlatStyle.Flat;
                    button.FlatAppearance.BorderColor=p.Name!="High Contrast"&&button.Focused?p.Focus:p.Border; button.FlatAppearance.BorderSize=1;
                    button.FlatAppearance.MouseOverBackColor=UiPalette.Blend(button.BackColor,Color.White,.10);
                    button.FlatAppearance.MouseDownBackColor=UiPalette.Blend(button.BackColor,Color.Black,.15);
                }
                var progress=c as ThemeProgressBar;
                if(progress!=null){progress.TrackColor=p.Field;progress.FillColor=p.AccentAlt;progress.BorderColor=p.Border;progress.Invalidate();}
                var numeric=c as ThemeNumericUpDown;
                if(numeric!=null)numeric.ApplyPalette(p);
                var grid=c as DataGridView;
                if(grid!=null) {
                    grid.BackgroundColor=p.Background; grid.GridColor=p.Border;grid.EnableHeadersVisualStyles=false;
                    grid.DefaultCellStyle.BackColor=p.Field;grid.DefaultCellStyle.ForeColor=p.Text;
                    grid.DefaultCellStyle.SelectionBackColor=p.Name=="High Contrast"?p.Accent:p.Selection;grid.DefaultCellStyle.SelectionForeColor=p.Name=="High Contrast"?p.ButtonText:p.SelectionText;
                    grid.ColumnHeadersDefaultCellStyle.BackColor=p.PanelAlt;grid.ColumnHeadersDefaultCellStyle.ForeColor=p.Text;
                    grid.RowHeadersDefaultCellStyle.BackColor=p.PanelAlt;grid.RowHeadersDefaultCellStyle.ForeColor=p.Text;
                }
                var list=c.GetType()==typeof(ListBox)?(ListBox)c:null;
                if(list!=null)ApplyListDrawing(list,state);
                var strip=c as ToolStrip;
                if(strip!=null){
                    strip.Renderer=p.Name=="High Contrast" && !(strip is ContextMenuStrip)?new ToolStripProfessionalRenderer(new ThemeTable(p)):new ThemeStripRenderer(p);
                    foreach(ToolStripItem item in strip.Items)StyleStripItem(item,p);
                }
                if(c.GetType().FullName=="Ecc.PerformanceGraph") {
                    c.GetType().GetMethod("ApplyPalette").Invoke(c,new object[]{p.Field,p.Text,p.TextSoft,p.Border});
                }
            } finally {state.Applying=false;}
        }
        private static void Disposed(object sender,EventArgs e) {
            var c=(Control)sender; c.ControlAdded-=ChildAdded;c.BackColorChanged-=BackChanged;c.ForeColorChanged-=ForeChanged;c.Disposed-=Disposed;c.EnabledChanged-=ColorChanged;states.Remove(c);
            var combo=c as ComboBox;if(combo!=null)combo.DrawItem-=DrawCombo;
            if(c is ToolStrip)((ToolStrip)c).ItemAdded-=StripItemAdded;
            var tabs=c as TabControl;if(tabs!=null)tabs.DrawItem-=DrawTab;
            if(c.GetType()==typeof(ListBox)){c.FontChanged-=ListStyleChanged;c.HandleCreated-=ListHandleCreated;((ListBox)c).DrawItem-=DrawList;}
            if(c is Button){c.Paint-=PaintDisabledButton;c.GotFocus-=FocusChanged;c.LostFocus-=FocusChanged;}
        }
        private static void PaintDisabledButton(object sender,PaintEventArgs e){
            var button=(Button)sender;StyleState state;if(button.Enabled||button.Image!=null||!states.TryGetValue(button,out state))return;
            var bounds=Rectangle.Inflate(button.ClientRectangle,-2,-2);if(bounds.Width<=0||bounds.Height<=0)return;
            using(var brush=new SolidBrush(button.BackColor))e.Graphics.FillRectangle(brush,bounds);
            TextRenderer.DrawText(e.Graphics,button.Text,button.Font,bounds,state.Palette.TextSoft,TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis);
        }
        private static void DrawCombo(object sender,DrawItemEventArgs e){
            var combo=(ComboBox)sender;StyleState state;if(!states.TryGetValue(combo,out state))return;
            bool selected=(e.State&DrawItemState.Selected)!=0;var p=state.Palette;
            using(var brush=new SolidBrush(selected?(p.Name=="High Contrast"?p.Accent:p.Selection):p.Field))e.Graphics.FillRectangle(brush,e.Bounds);
            var text=e.Index>=0 && e.Index<combo.Items.Count?combo.GetItemText(combo.Items[e.Index]):combo.Text;
            var fore=!combo.Enabled?p.TextSoft:selected&&p.Name!="High Contrast"?p.SelectionText:p.Text;
            TextRenderer.DrawText(e.Graphics,text,combo.Font,new Rectangle(e.Bounds.X+3,e.Bounds.Y,Math.Max(0,e.Bounds.Width-6),e.Bounds.Height),fore,TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis);
            e.DrawFocusRectangle();
        }
        // Native tab sizing already accounts for spacing around each caption.
        private const TextFormatFlags TabCaptionFlags=TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding|TextFormatFlags.EndEllipsis;
        private static void DrawTab(object sender,DrawItemEventArgs e){
            var tabs=(TabControl)sender;StyleState state;if(!states.TryGetValue(tabs,out state)||e.Index<0||e.Index>=tabs.TabPages.Count)return;
            var p=state.Palette;using(var brush=new SolidBrush(e.Index==tabs.SelectedIndex?p.Accent:p.PanelAlt))e.Graphics.FillRectangle(brush,e.Bounds);
            TextRenderer.DrawText(e.Graphics,tabs.TabPages[e.Index].Text,tabs.Font,e.Bounds,e.Index==tabs.SelectedIndex&&p.Name!="High Contrast"?p.SelectionText:p.Text,TabCaptionFlags);
        }
        private static void ListStyleChanged(object sender,EventArgs e){
            StyleState state;var list=(ListBox)sender;
            if(states.TryGetValue(list,out state)&&!state.Applying)Apply(list,state);
        }
        private static void ListHandleCreated(object sender,EventArgs e){
            StyleState state;var list=(ListBox)sender;
            if(!states.TryGetValue(list,out state)||state.Applying||state.ListReconcilePending)return;
            // Changing DrawMode recreates the HWND. Reconcile after creation,
            // never recursively from the HandleCreated callback itself.
            state.ListReconcilePending=true;
            try{list.BeginInvoke((MethodInvoker)delegate{
                state.ListReconcilePending=false;StyleState current;
                if(!list.IsDisposed&&states.TryGetValue(list,out current)&&Object.ReferenceEquals(current,state))Apply(list,state);
            });}catch(InvalidOperationException){state.ListReconcilePending=false;}
        }
        private static void ApplyListDrawing(ListBox list,StyleState state){
            // Native scrolling measures normal list rows automatically. Leave
            // horizontal/multicolumn and authored owner-drawn lists to their owners.
            // Native disabled selections can pair gray text with a blue highlight.
            // Return High Contrast lists to native drawing as soon as enabled.
            bool eligible=(!list.Enabled||state.Palette.Name!="High Contrast")&&!list.HorizontalScrollbar&&!list.MultiColumn;
            if(state.OwnsListDrawing&&(!eligible||list.DrawMode!=DrawMode.OwnerDrawFixed)){
                state.OwnsListDrawing=false;list.DrawItem-=DrawList;
                if(list.DrawMode==DrawMode.OwnerDrawFixed){int top=list.TopIndex;list.DrawMode=DrawMode.Normal;list.ItemHeight=state.ListItemHeight;if(list.Items.Count>0)list.TopIndex=Math.Min(top,list.Items.Count-1);}
            }
            if(eligible&&!state.OwnsListDrawing&&list.DrawMode==DrawMode.Normal){
                state.ListItemHeight=list.ItemHeight;int top=list.TopIndex;
                state.OwnsListDrawing=true;list.DrawItem+=DrawList;list.DrawMode=DrawMode.OwnerDrawFixed;
                if(list.Items.Count>0)list.TopIndex=Math.Min(top,list.Items.Count-1);
            }
            if(state.OwnsListDrawing){list.ItemHeight=Math.Max(state.ListItemHeight,list.Font.Height);list.Invalidate();}
        }
        private static void DrawList(object sender,DrawItemEventArgs e){
            var list=(ListBox)sender;StyleState state;
            if(!states.TryGetValue(list,out state)||!state.OwnsListDrawing)return;
            var p=state.Palette;bool selected=list.Enabled&&(e.State&DrawItemState.Selected)!=0;
            Color back=selected?p.Selection:p.Field,fore=!list.Enabled?p.TextSoft:selected?p.SelectionText:p.Text;
            if(!list.Enabled&&p.Name=="High Contrast"){
                bool marked=(e.State&DrawItemState.Selected)!=0;
                back=marked?p.Accent:p.Field;
                fore=marked?p.ButtonText:SystemColors.GrayText;
            }
            using(var brush=new SolidBrush(back))e.Graphics.FillRectangle(brush,e.Bounds);
            if(e.Index>=0&&e.Index<list.Items.Count){
                var flags=TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix;
                flags|=list.RightToLeft==RightToLeft.Yes?TextFormatFlags.RightToLeft|TextFormatFlags.Right:TextFormatFlags.Left;
                TextRenderer.DrawText(e.Graphics,list.GetItemText(list.Items[e.Index]),list.Font,e.Bounds,fore,flags);
            }
            if(list.Enabled&&(e.State&DrawItemState.Focus)!=0)ControlPaint.DrawFocusRectangle(e.Graphics,e.Bounds,fore,back);
        }
        private class ThemeTable:ProfessionalColorTable {
            protected readonly UiPalette p;internal ThemeTable(UiPalette palette){p=palette;UseSystemColors=false;}
            public override Color ToolStripGradientBegin{get{return p.Panel;}}
            public override Color ToolStripGradientMiddle{get{return p.Panel;}}
            public override Color ToolStripGradientEnd{get{return p.Panel;}}
            public override Color StatusStripGradientBegin{get{return p.Panel;}}
            public override Color StatusStripGradientEnd{get{return p.Panel;}}
            public override Color MenuItemSelected{get{return p.Accent;}}
            public override Color MenuItemBorder{get{return p.Border;}}
            public override Color ToolStripDropDownBackground{get{return p.Panel;}}
            public override Color ImageMarginGradientBegin{get{return p.Panel;}}
            public override Color ImageMarginGradientMiddle{get{return p.Panel;}}
            public override Color ImageMarginGradientEnd{get{return p.Panel;}}
        }
        private sealed class ThemeStateTable:ThemeTable {
            internal ThemeStateTable(UiPalette palette):base(palette){}
            public override Color MenuItemSelectedGradientBegin{get{return p.Selection;}}
            public override Color MenuItemSelectedGradientEnd{get{return p.Selection;}}
            public override Color MenuItemPressedGradientBegin{get{return p.Selection;}}
            public override Color MenuItemPressedGradientMiddle{get{return p.Selection;}}
            public override Color MenuItemPressedGradientEnd{get{return p.Selection;}}
            public override Color ButtonSelectedGradientBegin{get{return p.Selection;}}
            public override Color ButtonSelectedGradientMiddle{get{return p.Selection;}}
            public override Color ButtonSelectedGradientEnd{get{return p.Selection;}}
            public override Color ButtonPressedGradientBegin{get{return p.Selection;}}
            public override Color ButtonPressedGradientMiddle{get{return p.Selection;}}
            public override Color ButtonPressedGradientEnd{get{return p.Selection;}}
            public override Color ButtonCheckedGradientBegin{get{return p.Selection;}}
            public override Color ButtonCheckedGradientMiddle{get{return p.Selection;}}
            public override Color ButtonCheckedGradientEnd{get{return p.Selection;}}
            public override Color ButtonSelectedBorder{get{return p.Focus;}}
            public override Color ButtonPressedBorder{get{return p.Focus;}}
            public override Color MenuItemBorder{get{return p.Focus;}}
            public override Color ToolStripBorder{get{return p.Border;}}
            public override Color SeparatorDark{get{return p.Border;}}
            public override Color SeparatorLight{get{return p.Panel;}}
            public override Color CheckBackground{get{return p.Selection;}}
            public override Color CheckSelectedBackground{get{return p.Selection;}}
            public override Color CheckPressedBackground{get{return p.Selection;}}
        }
        private sealed class ThemeStripRenderer:ToolStripProfessionalRenderer {
            readonly UiPalette palette;
            internal ThemeStripRenderer(UiPalette p):base(new ThemeStateTable(p)){palette=p;}
            void PaintItem(ToolStripItemRenderEventArgs e,bool selected){
                var bounds=new Rectangle(Point.Empty,e.Item.Size);
                using(var brush=new SolidBrush(selected?palette.Selection:palette.Panel))e.Graphics.FillRectangle(brush,bounds);
                if(selected&&bounds.Width>0&&bounds.Height>0){using(var pen=new Pen(palette.Focus))e.Graphics.DrawRectangle(pen,0,0,bounds.Width-1,bounds.Height-1);}
            }
            protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e){PaintItem(e,e.Item.Enabled&&(e.Item.Selected||e.Item.Pressed));}
            protected override void OnRenderButtonBackground(ToolStripItemRenderEventArgs e){
                var button=e.Item as ToolStripButton;
                PaintItem(e,e.Item.Selected||e.Item.Pressed||(button!=null&&button.Checked));
            }
            protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e){
                var button=e.Item as ToolStripButton;
                // High Contrast needs the selected background fix only. Retain
                // native gray disabled captions and authored text colors.
                if(palette.Name=="High Contrast"){base.OnRenderItemText(e);return;}
                bool selected=e.Item.Selected||e.Item.Pressed||(button!=null&&button.Checked);
                var authored=e.Item.ForeColor;
                var normal=authored.IsSystemColor||authored==Color.Black?palette.Text:authored;
                e.TextColor=!e.Item.Enabled?palette.TextSoft:selected?palette.SelectionText:normal;
                // The Framework renderer forces system gray for disabled text.
                // Paint horizontal captions with the supplied text flags so the
                // palette role also reaches actual pixels (including RTL/mnemonics).
                if(!e.Item.Enabled&&e.TextDirection==ToolStripTextDirection.Horizontal)
                    TextRenderer.DrawText(e.Graphics,e.Text,e.TextFont,e.TextRectangle,e.TextColor,e.TextFormat);
                else base.OnRenderItemText(e);
            }
        }
        public static ProgressBar CreateProgressBar(){return new ThemeProgressBar();}
        public static NumericUpDown CreateNumericUpDown(){return new ThemeNumericUpDown();}
    }
    // Preserve the native numeric editor, value, buttons and accessibility.
    // Only its disabled caption needs managed painting; it never enables input.
    public sealed class ThemeNumericUpDown:NumericUpDown {
        UiPalette palette;DisabledCaption caption;bool updating;
        internal void ApplyPalette(UiPalette value){palette=value;UpdateCaption();}
        void UpdateCaption(){
            if(updating||IsDisposed||palette==null)return;
            updating=true;
            try{
                if(Enabled||palette.Name=="High Contrast"){if(caption!=null)caption.Visible=false;return;}
                TextBoxBase editor=null;
                foreach(Control child in Controls){editor=child as TextBoxBase;if(editor!=null)break;}
                if(editor==null)return;
                if(caption==null){caption=new DisabledCaption(this);Controls.Add(caption);}
                caption.BackColor=palette.Field;caption.ForeColor=palette.TextSoft;
                caption.Bounds=editor.Bounds;caption.Visible=true;caption.BringToFront();caption.Invalidate();
            }finally{updating=false;}
        }
        protected override void OnEnabledChanged(EventArgs e){base.OnEnabledChanged(e);UpdateCaption();}
        protected override void OnTextChanged(EventArgs e){base.OnTextChanged(e);UpdateCaption();}
        protected override void OnFontChanged(EventArgs e){base.OnFontChanged(e);UpdateCaption();}
        protected override void OnLayout(LayoutEventArgs e){base.OnLayout(e);UpdateCaption();}
        protected override void OnHandleCreated(EventArgs e){base.OnHandleCreated(e);UpdateCaption();}
        void PaintCaption(Graphics graphics,Rectangle bounds){
            if(palette==null||bounds.Width<=0||bounds.Height<=0)return;
            using(var brush=new SolidBrush(palette.Field))graphics.FillRectangle(brush,bounds);
            var flags=TextFormatFlags.SingleLine|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix|TextFormatFlags.EndEllipsis;
            flags|=TextAlign==HorizontalAlignment.Right?TextFormatFlags.Right:TextAlign==HorizontalAlignment.Center?TextFormatFlags.HorizontalCenter:TextFormatFlags.Left;
            if(RightToLeft==RightToLeft.Yes)flags|=TextFormatFlags.RightToLeft;
            TextRenderer.DrawText(graphics,Text,Font,bounds,palette.TextSoft,flags);
        }
        protected override void WndProc(ref Message m){
            base.WndProc(ref m);
            // UpDownBase prints its native children rather than the decorative
            // caption. Match the on-screen caption for caller-provided print DCs.
            if((m.Msg==0x317||m.Msg==0x318)&&m.WParam!=IntPtr.Zero&&caption!=null&&caption.Visible&&!Enabled&&palette!=null&&palette.Name!="High Contrast"){
                using(var graphics=Graphics.FromHdc(m.WParam))PaintCaption(graphics,caption.Bounds);
            }
        }
        sealed class DisabledCaption:Control {
            readonly ThemeNumericUpDown owner;
            internal DisabledCaption(ThemeNumericUpDown value){
                owner=value;Name="EccDisabledNumericCaption";TabStop=false;AccessibleRole=AccessibleRole.None;AccessibleName=String.Empty;
                SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
                SetStyle(ControlStyles.Selectable,false);
            }
            protected override void OnPaint(PaintEventArgs e){
                owner.PaintCaption(e.Graphics,ClientRectangle);
            }
        }
    }
    // Native ProgressBar contract retained (including Value/Style); theme paint avoids
    // the OS visual-style blue fill. Marquee has one UI timer owned by this control.
    public sealed class ThemeProgressBar:ProgressBar {
        public Color TrackColor=Color.FromArgb(24,29,43),FillColor=Color.FromArgb(122,168,255),BorderColor=Color.FromArgb(64,72,98);
        private readonly Timer animation=new Timer();
        private bool retired;
        public bool AnimationRunning {get{return !retired&&animation.Enabled;}}
        public ThemeProgressBar(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);animation.Interval=80;animation.Tick+=delegate{Invalidate();};}
        protected override void OnVisibleChanged(EventArgs e){base.OnVisibleChanged(e);UpdateAnimation();}
        protected override void WndProc(ref Message m){base.WndProc(ref m);if(m.Msg==0x402||m.Msg==0x406||m.Msg==0x40A||m.Msg==0x410){Invalidate();UpdateAnimation();}}
        protected override void OnHandleCreated(EventArgs e){base.OnHandleCreated(e);UpdateAnimation();}
        protected override void OnHandleDestroyed(EventArgs e){if(animation!=null&&!retired)animation.Stop();base.OnHandleDestroyed(e);}
        private void UpdateAnimation(){if(animation==null||retired)return;if(Visible&&Style==ProgressBarStyle.Marquee)animation.Start();else animation.Stop();}
        protected override void OnPaint(PaintEventArgs e){
            using(var track=new SolidBrush(TrackColor))e.Graphics.FillRectangle(track,ClientRectangle);
            int available=Math.Max(0,Width-2),fill=Maximum<=Minimum?0:(int)(available*((double)Value-Minimum)/(Maximum-Minimum));
            var area=new Rectangle(1,1,fill,Math.Max(0,Height-2));
            if(Style==ProgressBarStyle.Marquee){int length=Math.Max(8,available/4);int offset=(int)((Environment.TickCount&Int32.MaxValue)/20L%(available+length))-length;area=new Rectangle(offset,1,length,Math.Max(0,Height-2));}
            using(var brush=new SolidBrush(FillColor))e.Graphics.FillRectangle(brush,area);
            using(var pen=new Pen(BorderColor))if(Width>0&&Height>0)e.Graphics.DrawRectangle(pen,0,0,Width-1,Height-1);
        }
        protected override void Dispose(bool disposing){if(disposing&&!retired){retired=true;animation.Stop();animation.Dispose();}base.Dispose(disposing);}
    }
}
