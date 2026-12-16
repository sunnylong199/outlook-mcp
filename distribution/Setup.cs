using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using System.Web.Script.Serialization;
using System.Collections.Generic;
using System.Text;
using System.Security.Cryptography;
using D=System.Collections.Generic.Dictionary<string,object>;

class Setup {
    const string Title="Outlook MCP 1.1.0";
    static string root=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
    static string startup=Environment.GetFolderPath(Environment.SpecialFolder.Startup);
    static string folder,exe,link,cli;
    static bool test;
    static string Codex(string args) {
        var info=new ProcessStartInfo(cli,"mcp "+args) {
            UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,
            RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,
            WorkingDirectory=Path.GetDirectoryName(cli)
        };
        using(var p=Process.Start(info)) {
            var output=p.StandardOutput.ReadToEndAsync();
            var errors=p.StandardError.ReadToEndAsync();
            if(!p.WaitForExit(30000)) throw new Exception("Codex timed out. Check codex mcp list.");
            if(p.ExitCode!=0) throw new Exception("Codex MCP command failed. "+errors.Result);
            return output.Result;
        }
    }
    static bool Registered() {
        foreach(var entry in new JavaScriptSerializer().Deserialize<D[]>(Codex("list --json"))) {
            if((string)entry["name"]!="outlook_local") continue;
            var t=(D)entry["transport"];
            if(!t.ContainsKey("command") || !Same((string)t["command"],exe))
                throw new Exception("Another outlook_local registration exists. It has been left unchanged.");
            return true;
        }
        return false;
    }
    static bool Same(string x,string y){return String.Equals(x,y,StringComparison.OrdinalIgnoreCase);}
    static dynamic Shortcut(){
        dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
        return shell.CreateShortcut(link);
    }
    static void Run(string arg) {
        if(test) return;
        using(var p=Process.Start(new ProcessStartInfo(exe,arg){UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=folder})) {
            if(arg=="--stop") {
                if(!p.WaitForExit(10000)) throw new Exception("Worker busy. Close Codex and retry.");
                System.Threading.Thread.Sleep(1200);
            } else if(p.WaitForExit(1200)) throw new Exception("Worker did not stay running. Check for another instance.");
        }
    }
    static void Install(){
        if(!test && Type.GetTypeFromProgID("Outlook.Application")==null)
            throw new Exception("Classic Outlook for Windows is required. Open it and set up a profile first.");
        if(Registered() || File.Exists(link) || File.Exists(exe))
            throw new Exception("An installation already exists. Close Codex and remove the existing installation before reinstalling.");
        Directory.CreateDirectory(folder);
        bool wrote=false,registered=false,shortcut=false;
        try {
            using(var input=typeof(Setup).Assembly.GetManifestResourceStream("worker"))
            using(var output=File.Open(exe,FileMode.CreateNew,FileAccess.Write)){
                wrote=true;
                input.CopyTo(output);
            }
            Codex("add outlook_local -- \""+exe+"\"");
            registered=true;
            if(!Registered()) throw new Exception("Could not verify Codex registration.");
            dynamic s=Shortcut();
            s.TargetPath=exe;
            s.WorkingDirectory=folder;
            s.Arguments="--serve";
            s.Description="Read-only access to classic Outlook for Codex";
            s.Save();
            shortcut=true;
            if(!Same((string)Shortcut().TargetPath,exe)) throw new Exception("Could not verify startup shortcut.");
            Run("--serve");
        } catch {
            if(shortcut) File.Delete(link);
            if(registered && Registered()) Codex("remove outlook_local");
            if(wrote) File.Delete(exe);
            throw;
        }
    }
    static void Remove(){
        bool reg=Registered();
        if(File.Exists(link) && !Same((string)Shortcut().TargetPath,exe)) throw new Exception("The Startup shortcut belongs to another installation.");
        if(File.Exists(exe)){
            using(var sha=SHA256.Create())
            using(var source=typeof(Setup).Assembly.GetManifestResourceStream("worker"))
            using(var installed=File.OpenRead(exe)){
                if(Convert.ToBase64String(sha.ComputeHash(source))!=Convert.ToBase64String(sha.ComputeHash(installed)))
                    throw new Exception("The installed executable differs. Use the matching setup version to remove it.");
            }
            Run("--stop");
        }
        if(reg) Codex("remove outlook_local");
        File.Delete(link);
        File.Delete(exe);
        if(Directory.Exists(folder) && Directory.GetFileSystemEntries(folder).Length==0) Directory.Delete(folder);
    }
    static void Init(){
        folder=Path.Combine(root,"Programs","Codex Outlook MCP");
        exe=Path.Combine(folder,"OutlookMcp.exe");
        link=Path.Combine(startup,"Codex Outlook MCP.lnk");
        foreach(string part in Environment.GetEnvironmentVariable("PATH").Split(';')){
            string dir=part.Trim().Trim('"');
            if(!Path.IsPathRooted(dir)) continue;
            string path=Path.Combine(dir,"codex.exe");
            if(File.Exists(path)){cli=path;break;}
        }
        if(cli==null) throw new Exception("Install Codex and make codex.exe available on PATH first.");
    }
    [STAThread]
    static int Main(){
#if SETUP_TEST
        test=true;
        root=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"isolated");
        startup=Path.Combine(root,"Startup");
        Directory.CreateDirectory(startup);
        string home=Directory.CreateDirectory(Path.Combine(root,"codex")).FullName;
        Environment.SetEnvironmentVariable("CODEX_HOME",home);
        Init();
        Install();
        if(!Registered() || !File.Exists(exe) || !File.Exists(link)) throw new Exception("Incomplete installation");
        bool refused=false;
        try {Install();} catch {refused=true;}
        if(!refused) throw new Exception("Duplicate allowed");
        Remove();
        if(Registered() || File.Exists(exe) || File.Exists(link)) throw new Exception("Incomplete removal");
        Console.WriteLine("PASS isolated install, registration, shortcut, conflict protection, removal");
#else
        Application.EnableVisualStyles();
        try {Init();} catch(Exception e){MessageBox.Show(e.Message,Title);return 1;}
        var form=new Form { Text=Title,StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,AutoScaleMode=AutoScaleMode.Dpi };
        form.ClientSize=new System.Drawing.Size(480,230);
        form.Controls.Add(new Label {Left=22,Top=19,Width=440,Height=144,Text=
            "Install for this Windows user only\r\n\r\nThis gives all local Codex projects read-only access to your classic Outlook mail and calendars. Returned data may be processed remotely by Codex.\r\n\r\nA tray icon starts at sign-in. You can pause access from its menu. Close Codex before removing the server."});
        foreach(bool install in new[]{true,false}){
            var button=new Button {Left=install?22:170,Top=174,Width=136,Height=34,Text=install?"Install":"Remove"};
            button.Click+=delegate {
                if(!install && MessageBox.Show("Remove Outlook MCP for this user?",Title,MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
                form.Enabled=false;
                try {
                    if(install)Install();else Remove();
                    MessageBox.Show(install?"Installed. Restart Codex. Look for the envelope in the system tray or hidden icons.":"Removed. Restart Codex to refresh the tools.",Title);
                    form.Close();
                } catch(Exception e){form.Enabled=true;MessageBox.Show(e.Message,Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);}
            };
            form.Controls.Add(button);
        }
        Application.Run(form);
#endif
        return 0;
    }
}
