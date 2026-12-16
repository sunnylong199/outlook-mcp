using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

partial class OutlookMcp {
#if TRAY_TEST
    const string Prefix="OutlookTrayTest-";
#else
    const string Prefix="LocalOutlookMcp1-";
#endif
    static readonly string StateDir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),Prefix.TrimEnd('-'));
    static readonly string Exited=Path.Combine(StateDir,"exited");
    static readonly string PauseFile=Path.Combine(StateDir,"paused");
    static readonly ManualResetEvent Closing=new ManualResetEvent(false);
    static volatile bool Paused;
    static bool restart;
    static readonly List<string> history=new List<string>();
    static string last="None yet";
    static readonly string[] known={"list_mail","get_mail","list_events","get_event","list_folders","outlook_status"};
    static void Record(string tool,string outcome) {
        lock(history) {
            var time=DateTime.Now;
            if(outcome=="OK") last=time.ToString("dd MMM HH:mm:ss");
            history.Insert(0,time.ToString("HH:mm:ss")+"   "+(Array.IndexOf(known,tool)<0?"Unknown tool":tool)+"   "+outcome);
            if(history.Count>10) history.RemoveAt(10);
        }
    }
    static object Unavailable(string message) {
        return new {content=new[]{new {type="text",text=message}},isError=true};
    }
    static string DisabledReply(string line) {
        // A stopped client must never fall through to a COM call.
        Closing.Set();
        object r=Handle(line);
        return r==null?"":Json.Serialize(r).Replace("paused or stopping. Use the tray menu to resume.","stopped. Launch Codex Outlook MCP from Windows Startup to resume.");
    }
    static void Launch(string mode) {
        Process.Start(new ProcessStartInfo(typeof(OutlookMcp).Assembly.Location,mode){UseShellExecute=false,CreateNoWindow=true}).Dispose();
    }
    [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr icon);
    static Icon Envelope(Color badge) {
        using(var b=new Bitmap(32,32))
        using(var g=Graphics.FromImage(b))
        using(var pen=new Pen(Color.White,2))
        using(var fill=new SolidBrush(badge)) {
            g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            g.FillRectangle(Brushes.RoyalBlue,1,4,29,23);
            g.DrawRectangle(pen,2,5,27,20);
            g.DrawLines(pen,new[]{new Point(2,6),new Point(15,16),new Point(29,6)});
            g.FillEllipse(Brushes.White,15,15,17,17);
            g.FillEllipse(fill,17,17,13,13);
            var handle=b.GetHicon();
            try {return (Icon)Icon.FromHandle(handle).Clone();}
            finally {DestroyIcon(handle);}
        }
    }
    [DllImport("oleaut32.dll",PreserveSig=true)]
    static extern int GetActiveObject(ref Guid clsid,IntPtr reserved,out IntPtr active);
    static bool Connected() {
        IntPtr app=IntPtr.Zero;
        try {
            Guid id=Type.GetTypeFromProgID("Outlook.Application",true).GUID;
            return GetActiveObject(ref id,IntPtr.Zero,out app)==0 && app!=IntPtr.Zero;
        } catch {return false;}
        finally {if(app!=IntPtr.Zero) Marshal.Release(app);}
    }
    static void Serve(bool automatic) {
        bool created;
        using(var mutex=new Mutex(true,Name,out created)) {
            if(!created) return;
            Directory.CreateDirectory(StateDir);
            if(automatic && File.Exists(Exited)) return;
            File.Delete(Exited);
            Paused=File.Exists(PauseFile);
            Application.EnableVisualStyles();
            using(var menu=new ContextMenuStrip())
            using(var tray=new NotifyIcon())
            using(var green=Envelope(Color.SeaGreen))
            using(var red=Envelope(Color.Crimson))
            using(var amber=Envelope(Color.DarkOrange))
            using(var timer=new System.Windows.Forms.Timer {Interval=500}) {
                var status=menu.Items.Add("Outlook MCP");
                status.Enabled=false;
                var access=menu.Items.Add("Last access");
                access.Enabled=false;
                var recent=new ToolStripMenuItem("Recent activity");
                menu.Items.Add(recent);
                menu.Items.Add(new ToolStripSeparator());
                var pause=menu.Items.Add("Pause access");
                var reload=menu.Items.Add("Restart server");
                var quit=menu.Items.Add("Exit");
                Action refresh=delegate {
                    bool online=!Paused && Connected();
                    string label=Paused?"Paused":online?"Connected":"Disconnected";
                    tray.Icon=Paused?amber:online?green:red;
                    status.Text=tray.Text="Outlook MCP   "+label;
                    pause.Text=Paused?"Resume access":"Pause access";
                };
                Action populate=delegate {
                    refresh();
                    while(recent.DropDownItems.Count>0) {
                        var old=recent.DropDownItems[0];
                        recent.DropDownItems.RemoveAt(0);
                        old.Dispose();
                    }
                    lock(history) {
                        access.Text="Last access   "+last;
                        if(history.Count==0) recent.DropDownItems.Add("No requests yet").Enabled=false;
                        foreach(string row in history) recent.DropDownItems.Add(row).Enabled=false;
                    }
                };
                menu.Opening+=delegate {populate();};
                pause.Click+=delegate {
                    try {
                        if(Paused) File.Delete(PauseFile); else File.WriteAllText(PauseFile,"");
                        Paused=!Paused;
                        refresh();
                    } catch {MessageBox.Show("Could not save the access setting. Check folder permissions.","Outlook MCP");}
                };
                reload.Click+=delegate {restart=true; Closing.Set();};
                quit.Click+=delegate {
                    try {File.WriteAllText(Exited,""); Closing.Set();}
                    catch {MessageBox.Show("Could not save the exit setting. The server is still running.","Outlook MCP");}
                };
                tray.ContextMenuStrip=menu;
                refresh();
                tray.Visible=true;
                var worker=new Thread(Listen){IsBackground=true};
                worker.SetApartmentState(ApartmentState.STA);
                worker.Start();
                int ticks=0;
                timer.Tick+=delegate {
                    if(Closing.WaitOne(0)) {
                        if(!worker.IsAlive) Application.ExitThread();
                        else tray.Text="Outlook MCP   Finishing request";
                    } else if(++ticks%60==0) refresh();
                };
                timer.Start();
#if TRAY_TEST
                TestTray(tray,menu,pause,reload,quit,populate);
#endif
                Application.Run();
                tray.Visible=false;
            }
        }
        if(restart) Launch("--serve");
    }
}
