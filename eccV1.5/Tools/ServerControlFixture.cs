using System;
using System.IO;
using System.Threading;
using System.Diagnostics;

// Synthetic console for isolated desktop lifecycle tests. No network or game dependencies.
class EccFixture {
    static void Main(string[] args) {
        var file=Process.GetCurrentProcess().Id+".events";
        var deadline=DateTime.UtcNow.AddMinutes(3);
        File.WriteAllText(file,"boot "+string.Join(" ",args)+Environment.NewLine);
        Console.WriteLine("Fixture online "+Process.GetCurrentProcess().Id);
        Console.Error.WriteLine("Fixture stderr");
        if(File.Exists("maintenance.fixture"))
            File.AppendAllText("logs/latest.log","[Server thread/INFO]: Done (0.5s)! For help, type \"help\""+Environment.NewLine);
        using(var timer=new Timer(_=>{
            if(File.Exists("exit.fixture") || File.Exists("exit-"+Process.GetCurrentProcess().Id+".fixture") || DateTime.UtcNow>deadline)
                Environment.Exit(0);
        },null,100,100)){
            string line;
            while((line=Console.ReadLine())!=null){
                File.AppendAllText(file,line+Environment.NewLine);
                Console.WriteLine("Fixture received "+line);
                if(line=="list" && File.Exists("maintenance.fixture") && File.Exists("smoke-roster.fixture"))
                    File.AppendAllText("logs/latest.log","[Server thread/INFO]: There are 0 of a max of 20 players online:"+Environment.NewLine);
                if(line=="burst-test"){
                    for(int i=0;i<240;i++)Console.WriteLine("Burst row "+i.ToString("D3"));
                }
                if(line=="stop"){
                    if(File.Exists("backup.fixture")){
                        Thread.Sleep(12000);
                        File.WriteAllText(file+".complete","backup finished");
                    }
                    return;
                }
            }
        }
    }
}
