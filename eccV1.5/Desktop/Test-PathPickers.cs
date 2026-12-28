using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Security.AccessControl;
using System.Security.Principal;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Ecc.Desktop;

internal static class PickerTests
{
    // No global input, foreground activation or enumeration of another application's windows.
    [DllImport("user32",CharSet=CharSet.Unicode,SetLastError=true)] static extern nint CreateDesktop(string name,nint device,nint mode,int flags,uint access,nint security);
    [DllImport("user32")] static extern bool CloseDesktop(nint desktop);
    [DllImport("kernel32")] static extern uint GetCurrentThreadId();
    delegate bool Visit(nint window,nint data);
    [DllImport("user32")] static extern bool EnumThreadWindows(uint id,Visit action,nint data);
    [DllImport("user32")] static extern bool EnumChildWindows(nint parent,Visit action,nint data);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern int GetClassName(nint h,StringBuilder s,int length);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern int GetWindowText(nint h,StringBuilder s,int length);
    [DllImport("user32")] static extern bool IsWindowVisible(nint h);
    [DllImport("user32")] static extern int GetDlgCtrlID(nint h);
    [DllImport("user32")] static extern nint GetDlgItem(nint h,int id);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern nint SendMessage(nint h,int msg,nint w,string l);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern nint SendMessage(nint h,int msg,nint w,nint l);
    [DllImport("user32")] static extern bool PostMessage(nint h,int msg,nint w,nint l);
    [DllImport("user32")] static extern bool GetKeyboardState(byte[] state);
    [DllImport("user32")] static extern bool SetKeyboardState(byte[] state);
    static uint thread;
    static string Class(nint h){var s=new StringBuilder(100);GetClassName(h,s,s.Capacity);return s.ToString();}
    static string Title(nint h){var s=new StringBuilder(512);GetWindowText(h,s,s.Capacity);return s.ToString();}
    [StructLayout(LayoutKind.Sequential,Size=96)]
    struct TreeLabel {public uint mask;public nint item;public uint state,stateMask;public nint text;public int length;}
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern nint SendMessage(nint h,int msg,nint w,ref TreeLabel item);
    static bool Matches(nint tree,nint item,string label){
        var q=new TreeLabel{mask=1,item=item,length=80,text=Marshal.AllocHGlobal(160)};
        try{return SendMessage(tree,0x113e,0,ref q)!=0&&Marshal.PtrToStringUni(q.text)==label;}
        finally{Marshal.FreeHGlobal(q.text);}
    }
    static void Require(bool value,string failure){if(!value)throw new InvalidOperationException(failure);}
    static List<nint> Children(nint h){
        var rows=new List<nint>();
        EnumChildWindows(h,(c,_)=>{if(IsWindowVisible(c))rows.Add(c);return true;},0);
        return rows;
    }
    static nint Find(string title){
        nint match=0;
        EnumThreadWindows(thread,(h,_)=>{
            if(Class(h)=="#32770"&&IsWindowVisible(h)&&Title(h)==title)match=h;
            return match==0;
        },0);
        return match;
    }
    static async Task<nint> Dialog(string title){
        for(int i=0;i<125;i++){
            var h=Find(title);
            if(h!=0){
                await Task.Delay(300);
                return h;
            }
            await Task.Delay(40);
        }
        throw new TimeoutException("Missing dialog "+title);
    }
    static void Click(nint h,int id){
        var control=GetDlgItem(h,id);
        Require(control!=0&&PostMessage(control,0xf5,0,0),"Button "+id);
    }
    static void Type(nint h,string value){
        var edit=Children(h).Single(c=>Class(c)=="Edit");
        Require(SendMessage(edit,12,0,value)!=0,"Type failed");
        Click(h,1);
    }
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct Startup {
        public int size;
        public string? reserved,desktop,title;
        public int x,y,w,h,xc,yc,color,flags;
        public short show,padding;
        public nint extra,input,output,error;
    }
    struct ProcessInfo {public nint process,thread;public int pid,tid;}
    [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)]
    static extern bool CreateProcess(string exe,string command,nint process,nint thread,bool inherit,int flags,nint env,string? cwd,ref Startup start,out ProcessInfo info);
    [DllImport("kernel32")] static extern int WaitForSingleObject(nint h,int ms);
    [DllImport("kernel32")] static extern bool GetExitCodeProcess(nint h,out int exit);
    [DllImport("kernel32")] static extern bool CloseHandle(nint h);
    [STAThread]
    static int Main(string[] args){
        if(args.Length==2){
            var name="EccPickers"+Guid.NewGuid().ToString("N");
            var desktop=CreateDesktop(name,0,0,0,0x1ff,0);
            Require(desktop!=0,"Private desktop "+Marshal.GetLastWin32Error());
            var start=new Startup{size=Marshal.SizeOf<Startup>(),desktop=name};
            string exe=Environment.ProcessPath!;
            string command=$"\"{exe}\" \"{typeof(PickerTests).Assembly.Location}\" \"{args[0]}\" \"{args[1]}\" test";
            Require(CreateProcess(exe,command,0,0,true,0,0,null,ref start,out var info),"Private process "+Marshal.GetLastWin32Error());
            WaitForSingleObject(info.process,70000);
            GetExitCodeProcess(info.process,out int exit);
            CloseHandle(info.thread);
            CloseHandle(info.process);
            CloseDesktop(desktop);
            return exit;
        }
        using var watchdog=new System.Threading.Timer(_=>Environment.Exit(3),null,60000,Timeout.Infinite);
        thread=GetCurrentThreadId();
        using var form=new Form();
        int result=1;
        form.Shown+=async(_,_)=>{
            try{await Run(form,args[0],args[1]);result=0;}
            catch(Exception ex){Console.Error.WriteLine(ex);}
            finally{form.Close();}
        };
        Application.Run(form);
        return result;
    }
    static async Task Run(Form form,string runtime,string fixture){
        using var trace=new DesktopTrace(fixture,true);
        using var cancel=new CancellationTokenSource();
        using var servers=new ServerChannel(fixture,fixture,cancel.Token);
        using var view=new WebView2{Dock=DockStyle.Fill};
        form.Controls.Add(view);
        var home=new Uri(Path.Combine(fixture,"index.html"));
        var env=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(fixture,"Browser"),
            new CoreWebView2EnvironmentOptions("--disable-background-networking --disable-component-update --disable-sync"));
        await view.EnsureCoreWebView2Async(env);
        var core=view.CoreWebView2;
        var ready=new TaskCompletionSource<bool>();
        core.NavigationCompleted+=(_,e)=>ready.TrySetResult(e.IsSuccess);
        await new ProfileChannel(fixture,fixture,cancel.Token,servers).Attach(core,home);
        core.Navigate(home.AbsoluteUri);
        Require(await ready.Task,"Fixture navigation");
        Task<string> Js(string script)=>core.ExecuteScriptAsync(script);
        async Task Check(string script,Func<Task> operate,string condition){
            var actions=Task.Run(async()=>{
                try{await operate();}
                catch(Exception ex){Console.Error.WriteLine(ex);Environment.Exit(2);}
            });
            await Js("failure='';reply=null;"+script);
            await actions;
            for(int i=0;i<125;i++){
                if(await Js("!!reply")== "true"){
                    Require(await Js("!!("+condition+")")=="true","Unexpected picker result "+await Js("failure"));
                    return;
                }
                await Task.Delay(40);
            }
            throw new TimeoutException("Picker response missing");
        }
        const string folder="Select a local folder",prompt="Select Path",file="Select a launch argument file",dir="Select a launch argument folder";
        string server=Path.Combine(fixture,"Server"),client=Path.Combine(fixture,"Client Folder");
        await Js($"const server={JsonSerializer.Serialize(server)},client={JsonSerializer.Serialize(client)}");
        const string launch="draft.value='--path ';draft.setSelectionRange(7,7);insertLaunchPath(choose,draft,server,m=>failure=m)";
        await Check(launch,async()=>Click(await Dialog(prompt),2),"draft.value==='--path '&&reply.directory===''");
        Console.WriteLine("PASS V043 Cancel");
        await Check("source.value=server;browse.click()",async()=>Click(await Dialog(folder),2),"source.value===server&&reply.directory===''");
        Console.WriteLine("PASS V093 cancel");
        await Check("browse.click()",async()=>Type(await Dialog(folder),client),"source.value===client&&reply.directory===client");
        Console.WriteLine("PASS V093 source");
        await Check(launch,async()=>{Click(await Dialog(prompt),6);Type(await Dialog(file),"game.ini");},
            "draft.value==='--path \"'+server+'\\\\game.ini\"'");
        Console.WriteLine("PASS V043 Yes and V044 relative file in initial directory");
        await Check(launch,async()=>{Click(await Dialog(prompt),7);Type(await Dialog(dir),client);},
            "draft.value==='--path \"'+client+'\"'");
        Console.WriteLine("PASS V043 No");
        // Square brackets are literal in local paths. A launch output file need not exist yet.
        var bracketed=Directory.CreateDirectory(Path.Combine(server,"[unavailable]"));
        await Check(launch,async()=>{Click(await Dialog(prompt),6);Type(await Dialog(file),Path.Combine(bracketed.FullName,"new.cache"));},
            "reply.ok&&!failure&&reply.directory===server+'\\\\[unavailable]\\\\new.cache'&&draft.value==='--path \"'+reply.directory+'\"'");
        Console.WriteLine("PASS V044 literal bracket path with a new launch output file accepted and quoted");
        const string ini="Select the active Project Zomboid server INI";
        const string chooseIni="draft.value=server+'\\\\game.ini';browseProfileFolder(choose,draft,m=>failure=m,true)";
        await Check(chooseIni,async()=>Type(await Dialog(ini),"game.ini"),"draft.value===reply.directory&&reply.directory===server+'\\\\game.ini'");
        Console.WriteLine("PASS V044 existing INI starts in its parent folder");
        File.WriteAllText(Path.Combine(server,"wrong.txt"),"fixture");
        await Check(chooseIni,async()=>Type(await Dialog(ini),"wrong.txt"),"draft.value===server+'\\\\game.ini'&&!reply.ok&&!!failure");
        Console.WriteLine("PASS V044 rejected non-INI, visible error callback, last valid draft preserved");
        var denied=new DirectoryInfo(Path.Combine(fixture,"Denied"));
        var restricted=denied.GetAccessControl();
        var denyList=new FileSystemAccessRule(WindowsIdentity.GetCurrent().User!,FileSystemRights.ListDirectory,AccessControlType.Deny);
        restricted.AddAccessRule(denyList);
        try{
            denied.SetAccessControl(restricted);
            try{Directory.GetFileSystemEntries(denied.FullName);throw new Exception("Access restriction not effective");}
            catch(UnauthorizedAccessException){}
            await Check("browse.click()",async()=>Type(await Dialog(folder),denied.FullName),
                "source.value===client&&!reply.ok&&panel.querySelector('[role=status]').textContent.includes('permissions')");
            Console.WriteLine("PASS V042 denied ACL reports permissions error and preserves previous source");
        }finally{
            restricted=denied.GetAccessControl();
            restricted.RemoveAccessRuleSpecific(denyList);
            denied.SetAccessControl(restricted);
            Require(Directory.GetFileSystemEntries(denied.FullName).Length==0,"Fixture permissions not restored");
        }
        await Check("source.value=server;browse.click()",async()=>{
            var h=await Dialog(folder);
            var children=Children(h);
            var up=children.Single(c=>Class(c)=="UpBand");
            var button=Children(up).Single(c=>Class(c)=="ToolbarWindow32");
            PostMessage(button,0x201,1,0x00090009);
            PostMessage(button,0x202,0,0x00090009);
            await Task.Delay(500);
            var shell=Children(h).Single(c=>Class(c)=="SHELLDLL_DefView");
            PostMessage(shell,0x100,0x74,0);
            PostMessage(shell,0x101,0x74,0);
            await Task.Delay(300);
            Type(h,"Client Folder");
        },"source.value===client&&reply.directory===client");
        Console.WriteLine("PASS V042 Up and relative typed selection after F5");
        await Check("browse.click()",async()=>{
            var h=await Dialog(folder);
            var tree=Children(h).Single(c=>Class(c)=="SysTreeView32");
            var shell=Children(h).Single(c=>Class(c)=="SHELLDLL_DefView");
            var prior=new byte[256];
            form.Invoke(()=>{
                Require(GetKeyboardState(prior),"Get private input state");
                var keys=(byte[])prior.Clone();
                keys[16]=keys[17]=128;
                Require(SetKeyboardState(keys),"Set private input state");
                PostMessage(shell,0x100,69,0); // Ctrl+Shift+E expands the current location
                PostMessage(shell,0x101,69,0);
            });
            await Task.Delay(400);
            form.Invoke(()=>SetKeyboardState(prior));
            var selected=SendMessage(tree,0x110a,9,0); // TVM_GETNEXTITEM, TVGN_CARET
            Require(selected!=0&&Matches(tree,selected,"Client Folder"),"No current fixture folder in tree");
            Directory.CreateDirectory(Path.Combine(client,"New child"));
            PostMessage(tree,0x100,0x74,0); // F5
            PostMessage(tree,0x101,0x74,0);
            await Task.Delay(600);
            selected=SendMessage(tree,0x110a,9,0);
            SendMessage(tree,0x1102,2,selected); // TVM_EXPAND
            await Task.Delay(600);
            var child=SendMessage(tree,0x110a,4,selected);
            Require(child!=0&&Matches(tree,child,"New child"),"No new child in tree");
            SendMessage(tree,0x110b,9,child); // TVM_SELECTITEM
            await Task.Delay(600);
            Click(h,1);
        },"source.value===client+'\\\\New child'&&reply.directory===source.value");
        Console.WriteLine("PASS V042 tree expand and select newly added subfolder after F5");
        await Check("source.value=server;browse.click();source.value='edited'",async()=>Type(await Dialog(folder),client),
            "source.value==='edited'&&reply.directory===client");
        Console.WriteLine("PASS V042 stale completion preserves later draft edit");
        cancel.Cancel();
    }
}
