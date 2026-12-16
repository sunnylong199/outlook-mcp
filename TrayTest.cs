#if TRAY_TEST
using System;
using System.IO;
using System.Windows.Forms;
partial class OutlookMcp {
    static void TestTray(NotifyIcon icon,ContextMenuStrip menu,ToolStripItem pause,ToolStripItem reload,ToolStripItem quit,Action populate) {
        var once=new Timer {Interval=300};
        once.Tick+=delegate {
            once.Stop();
            var log=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"tray-test.log");
            try {
                if(!icon.Visible || icon.Icon==null) throw new Exception("Icon missing");
                File.AppendAllText(log,icon.Text+Environment.NewLine);
                string query="{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"tools/call\",\"params\":{\"name\":\"outlook_status\"}}";
                if(!Paused) {
                    if(!Request(query,false).Contains("\"isError\":false")) throw new Exception("Status failed");
                    pause.PerformClick();
                    if(!Paused || !Request(query,false).Contains("\"isError\":true")) throw new Exception("Pause failed");
                    populate(); populate();
                    if(((ToolStripMenuItem)menu.Items[2]).DropDownItems.Count!=2 || menu.Items[1].Text.Contains("None")) throw new Exception("History failed");
                    File.AppendAllText(log,"Access, activity and pause OK. Restarting.\r\n");
                    reload.PerformClick();
                } else {
                    if(!Request(query,false).Contains("\"isError\":true")) throw new Exception("Pause lost");
                    pause.PerformClick();
                    if(Paused || !Request(query,false).Contains("\"isError\":false")) throw new Exception("Resume failed");
                    File.AppendAllText(log,"Restart, persistent pause and resume OK. Exiting.\r\n");
                    quit.PerformClick();
                }
            } catch(Exception e) {File.AppendAllText(log,"FAILED "+e.Message); Closing.Set();}
        };
        once.Start();
    }
}
#endif
