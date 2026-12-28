using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace Ecc {
    // Loaded by Windows PowerShell before the portable .NET and browser files exist.
    public sealed class PortableSplash : IDisposable {
        private readonly string art;
        private readonly ManualResetEvent ready = new ManualResetEvent(false);
        private readonly ManualResetEvent answered = new ManualResetEvent(false);
        private Thread thread;
        private volatile ScreenForm form;
        private volatile bool closing, retry;
        private Exception failure;
        private sealed class Stage {
            internal readonly int Percent;
            internal readonly string Detail;
            internal Stage(int percent, string detail) {
                Percent = Math.Max(0, Math.Min(100, percent));
                Detail = detail ?? "";
            }
        }
        private volatile Stage current = new Stage(0, "Checking ECC package");

        public PortableSplash(string imagePath) { art = imagePath; }
        // Only the calling PowerShell thread invokes this delegate. The splash
        // UI thread neither writes files nor calls into the PowerShell runspace.
        public Action<string> StartupLog { get; set; }
        private void Note(string level,string detail) {
            var sink=StartupLog;
            if(sink==null)return;
            try { sink("["+level+"] StartingEcc.cs | "+detail); }
            catch(Exception) { Console.Error.WriteLine("ECC startup screen log unavailable."); }
        }
        public void Start() {
            var watch=System.Diagnostics.Stopwatch.StartNew();
            try {
                Note("DEBUG","Creating the dedicated startup screen thread.");
                if (thread != null || closing) throw new InvalidOperationException("Splash already started.");
                thread = new Thread(Run) { IsBackground = true, Name = "ECC portable startup" };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                if (!ready.WaitOne(15000)) throw new TimeoutException("ECC startup screen timed out.");
                if (failure != null) throw new InvalidOperationException("ECC startup screen failed.", failure);
                if (Artwork != "rack") Note("ERROR","Startup artwork unavailable. Restore Config/Branding from the release.");
                Note("CONTEXT","Startup screen ready for prerequisite checks. Artwork="+Artwork);
            } catch(Exception ex) {
                Note("ERROR",ex is TimeoutException ? "Startup screen did not signal readiness in 15 seconds. Check Task Manager for a stalled ECC process." :
                    "Startup screen unavailable. Verify StartingEcc.cs in the extracted package before reopening ECC.");
                Note("CONTEXT","Startup screen readiness unconfirmed. Prerequisite checks have not started.");
                throw;
            } finally { Note("PERF","Startup screen initialization took "+watch.ElapsedMilliseconds+" ms."); }
        }
        public string Artwork { get; private set; }
        private void Run() {
            try {
                using (var screen = new ScreenForm(this, art)) {
                    form = screen;
                    screen.Shown += delegate { ready.Set(); };
                    Application.Run(screen);
                }
            } catch (Exception ex) { failure = ex; }
            finally { form = null; ready.Set(); answered.Set(); }
        }
        public void Update(int percent, string detail) {
            // Coalesce progress bursts. Download callbacks never wait on painting.
            current = new Stage(percent, detail);
        }
        public bool Retry(string error) {
            var watch=System.Diagnostics.Stopwatch.StartNew();
            Note("DEBUG","Waiting for Retry or Exit after failed startup checks.");
            try {
            retry = false;
            answered.Reset();
            var screen = form;
            if (closing || screen == null) return false;
            screen.Invoke((MethodInvoker)delegate { screen.ShowError(error); });
            answered.WaitOne();
            return retry && !closing;
            } catch(Exception) {
                Note("ERROR","Retry prompt failed. Check for an existing desktop before opening ECC again.");
                throw;
            } finally {
                Note("CONTEXT",retry && !closing ? "Retry requested." : "No retry confirmed.");
                Note("PERF","Retry prompt elapsedMs="+watch.ElapsedMilliseconds);
            }
        }
        public void Capture(string path) {
            var screen = form;
            if (screen == null) throw new InvalidOperationException("Start the splash before capture.");
            screen.Invoke((MethodInvoker)delegate {
                using (var bitmap = new Bitmap(screen.Width, screen.Height)) {
                    screen.DrawToBitmap(bitmap, new Rectangle(Point.Empty, screen.Size));
                    bitmap.Save(path, ImageFormat.Png);
                }
            });
        }
        public void Dispose() {
            if (closing) return;
            closing = true;
            if (thread != null && thread.IsAlive && !thread.Join(5000)) {
                Note("ERROR","Startup screen did not close within 5000 ms.");
                throw new TimeoutException("ECC startup screen did not close.");
            }
            if(failure!=null)Note("ERROR","Startup thread exited after "+failure.GetType().Name+".");
            ready.Dispose();
            answered.Dispose();
        }

        private sealed class ScreenForm : Form {
            private readonly PortableSplash owner;
            private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
            private readonly System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
            private readonly Bitmap patch;
            private readonly TextBox error;
            private readonly Button again, exit;
            private readonly float scale;
            private Stage prior;
            private static readonly Color Navy = Color.FromArgb(6, 13, 35);
            private static readonly Color Cyan = Color.FromArgb(32, 239, 255);
            private static readonly Color Purple = Color.FromArgb(193, 111, 255);
            private static readonly Color Green = Color.FromArgb(55, 242, 169);
            private static readonly Color Alert = Color.FromArgb(255, 127, 136);
            private static readonly Color Muted = Color.FromArgb(160, 182, 214);
            private static readonly string[] Steps = {
                "Check ECC package", "Verify required files", "Prepare workspace", "Open desktop"
            };
            private static GraphicsPath Rounded(RectangleF r, float radius) {
                var path = new GraphicsPath();
                float d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
                path.AddArc(r.Left, r.Top, d, d, 180, 90);
                path.AddArc(r.Right-d, r.Top, d, d, 270, 90);
                path.AddArc(r.Right-d, r.Bottom-d, d, d, 0, 90);
                path.AddArc(r.Left, r.Bottom-d, d, d, 90, 90);
                path.CloseFigure();
                return path;
            }
            private Rectangle Box(int x, int y, int w, int h) {
                return Rectangle.Round(new RectangleF(x*scale,y*scale,w*scale,h*scale));
            }
            internal ScreenForm(PortableSplash parent, string path) {
                owner = parent;
                Text = "Etherium Command Center - Starting ECC";
                BackColor = Navy;
                ForeColor = Color.White;
                // CreateGraphics creates the window handle before the scaled size is known.
                StartPosition = FormStartPosition.Manual;
                AutoScaleMode = AutoScaleMode.None;
                FormBorderStyle = FormBorderStyle.None;
                DoubleBuffered = true;
                var area = Screen.FromPoint(Cursor.Position).WorkingArea;
                Location = area.Location;
                using (var g = CreateGraphics())
                    scale = Math.Min(g.DpiX/96f, Math.Min(area.Width/814f, area.Height/470f));
                ClientSize = Box(0,0,794,450).Size;
                Location = new Point(area.Left + (area.Width - Width) / 2,
                                     area.Top + (area.Height - Height) / 2);
                using (var outline = Rounded(ClientRectangle, 19*scale)) Region = new Region(outline);
                parent.Artwork = "text";
                foreach (var candidate in new[] { path, Path.Combine(Path.GetDirectoryName(path) ?? "", "patchy.png") }) {
                    if (!File.Exists(candidate)) continue;
                    try {
                        using (var image = Image.FromFile(candidate))
                            patch = new Bitmap(image, Box(0,0,324,324).Size);
                        parent.Artwork = candidate == path ? "rack" : "portrait";
                        break;
                    } catch (ArgumentException) { }
                    catch (UnauthorizedAccessException) { }
                    catch (System.Runtime.InteropServices.ExternalException) { }
                    catch (IOException) { }
                    catch (OutOfMemoryException) { } // GDI+ reports invalid image data this way.
                }
                error = new TextBox {
                    Bounds = Box(34,355,484,68), Multiline = true, ReadOnly = true,
                    ScrollBars = ScrollBars.Vertical, BackColor = Navy, ForeColor = Color.White,
                    BorderStyle = BorderStyle.None, Visible = false
                };
                Font = new Font("Segoe UI", 15*scale, FontStyle.Regular, GraphicsUnit.Pixel);
                again = Choice("Retry", 658, Color.FromArgb(97,36,177), Purple, true);
                exit = Choice("Exit", 540, Navy, Muted, false);
                Controls.AddRange(new Control[] { error, exit, again });
                timer.Interval = 16;
                timer.Tick += delegate {
                    if (owner.closing) { timer.Stop(); Close(); return; }
                    var s = owner.current;
                    if (prior != s) { prior = s; Invalidate(); }
                    else if (!error.Visible && s.Percent < 100) Invalidate(Box(364,116,32,178));
                };
                timer.Start();
            }
            private Button Choice(string title, int x, Color fill, Color line, bool choice) {
                var b = new Button {
                    Text = title, Bounds = Box(x,362,104,46), FlatStyle = FlatStyle.Flat,
                    BackColor = fill, Visible = false, Cursor = Cursors.Hand
                };
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(57,80,142);
                using (var path = Rounded(b.ClientRectangle,9*scale)) b.Region = new Region(path);
                b.Paint += delegate(object sender, PaintEventArgs e) {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    using (var p = Rounded(new RectangleF(1,1,b.Width-2,b.Height-2),9*scale))
                    using (var pen = new Pen(b.Focused ? Cyan : line, 1.5f)) e.Graphics.DrawPath(pen,p);
                };
                b.Click += delegate { Answer(choice); };
                return b;
            }
            private void Answer(bool choice) {
                if (!error.Visible) return;
                owner.retry = choice;
                if (choice) owner.Update(0, "Checking ECC package");
                error.Visible = again.Visible = exit.Visible = false;
                Invalidate();
                owner.answered.Set();
            }
            internal void ShowError(string message) {
                error.Text = message;
                error.Visible = again.Visible = exit.Visible = true;
                AcceptButton = again;
                CancelButton = exit;
                Activate();
                again.Focus();
                Invalidate();
            }
            protected override void OnFormClosing(FormClosingEventArgs e) {
                if (!owner.closing && e.CloseReason == CloseReason.UserClosing) {
                    e.Cancel = true;
                    Answer(false);
                }
                base.OnFormClosing(e);
            }
            private static void Caption(Graphics g, string text, int x, int y, int width,
                                        int height, int size, Color color, bool bold) {
                using (var font = new Font("Segoe UI",size,bold ? FontStyle.Bold : FontStyle.Regular,GraphicsUnit.Pixel))
                using (var brush = new SolidBrush(color))
                using (var format = new StringFormat { LineAlignment = StringAlignment.Center,
                       Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                    g.DrawString(text,font,brush,new RectangleF(x,y,width,height),format);
            }
            protected override void OnPaint(PaintEventArgs e) {
                var s = owner.current;
                int pct = s.Percent;
                int active = pct < 10 ? 0 : pct < 80 ? 1 : pct < 90 ? 2 : pct < 100 ? 3 : 4;
                bool failed = error.Visible;
                var g = e.Graphics;
                g.ScaleTransform(scale,scale);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                using (var bg = new LinearGradientBrush(new Rectangle(0,0,794,450), Color.FromArgb(23,35,77), Navy,32f))
                    g.FillRectangle(bg,0,0,794,450);
                using (var frame = Rounded(new RectangleF(1,1,792,448),18))
                using (var colors = new LinearGradientBrush(new Rectangle(0,0,794,450),Cyan,Purple,18f))
                using (var pen = new Pen(colors,2)) g.DrawPath(pen,frame);
                if (g.IsVisible(0,0,350,323)) {
                    using (var halo = new GraphicsPath()) {
                        halo.AddEllipse(-65,-52,500,480);
                        using (var glow = new PathGradientBrush(halo)) {
                            glow.CenterColor = Color.FromArgb(166,55,121,255);
                            glow.SurroundColors = new[] { Color.Transparent };
                            g.FillPath(glow,halo);
                        }
                    }
                    if (patch != null) g.DrawImage(patch,17,7,324,324);
                    else Caption(g,"ECC",79,70,228,175,92,Cyan,true);
                }
                Caption(g,"Etherium Command Center",363,32,300,28,18,Cyan,true);
                Caption(g,"eccV1.5",685,32,78,28,16,Purple,true);
                Caption(g,failed ? "Startup paused" : "Starting ECC",360,56,402,57,36,failed ? Alert : Color.White,true);
                for (int i=0;i<Steps.Length;i++) {
                    int y = 140+i*44;
                    bool done = i < active, selected = i == active;
                    Color color = done ? Green : selected ? (failed ? Alert : Cyan) : Muted;
                    using (var pen = new Pen(color,2)) {
                        if (selected && !failed)
                            g.DrawArc(pen,370,y-9,18,18,(float)(clock.ElapsedMilliseconds%950)*360/950,258);
                        else g.DrawEllipse(pen,370,y-9,18,18);
                        if (done) g.DrawLines(pen,new[]{new Point(374,y),new Point(378,y+4),new Point(384,y-4)});
                        if (selected && failed) { g.DrawLine(pen,379,y-5,379,y+1);g.DrawLine(pen,379,y+3,379,y+5); }
                    }
                    Caption(g,Steps[i],402,y-18,363,36,18,selected||done ? Color.White : Muted,selected);
                }
                using (var pen = new Pen(Color.FromArgb(63,86,133))) g.DrawLine(pen,34,321,760,321);
                if (failed) {
                    Caption(g,"Could not complete this step",31,323,600,28,16,Alert,true);
                    return;
                }
                Caption(g,s.Detail,31,333,650,44,17,Color.White,false);
                Caption(g,pct+"%",691,333,76,44,21,Cyan,true);
                using (var path = Rounded(new RectangleF(34,387,726,14),7))
                using (var track = new SolidBrush(Color.FromArgb(38,54,92))) g.FillPath(track,path);
                if (pct>0) {
                    float width = 726*pct/100f;
                    using (var path = Rounded(new RectangleF(34,387,width,14),7))
                    using (var bar = new LinearGradientBrush(new RectangleF(34,387,width,14),Purple,Cyan,0f)) {
                        for(int i=3;i>0;i--)
                            using (var pen = new Pen(Color.FromArgb(15,Cyan),i*4)) g.DrawPath(pen,path);
                        g.FillPath(bar,path);
                    }
                }
            }
            protected override void Dispose(bool disposing) {
                if (disposing) {
                    timer.Dispose();
                    if (patch != null) patch.Dispose();
                    Font.Dispose();
                }
                base.Dispose(disposing);
            }
        }
    }
}
