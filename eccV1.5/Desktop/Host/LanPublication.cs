using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.NetworkInformation;

namespace Ecc.Desktop;

internal sealed partial class LanConsole
{
    private readonly Dictionary<string,LanMdns> announcements=new();
    internal string Publication(string name)
    {
        lock(announcements){
            if(!endpoint.Aliases.Contains(name))return "inactive";
            return announcements.TryGetValue(name,out var item)&&item.State is string state&&state!="failed"
                ?state:"unavailable";
        }
    }
    partial void PublishNames(IPAddress address,string id)
    {
        lock(announcements){
            if(disposed!=0)return;
            foreach(var name in endpoint.Aliases.Where(n=>n.EndsWith(".local",StringComparison.Ordinal))){
                try{
                    var adapter=NetworkInterface.GetAllNetworkInterfaces().Single(n=>n.Id==id);
                    var properties=adapter.GetIPProperties();
                    if(properties.GetIPv4Properties()?.Index is int index&&index>0&&
                       properties.UnicastAddresses.Any(a=>a.Address.Equals(address)))
                        announcements.Add(name,LanMdns.Start(name,address,Port,index));
                }catch(Exception ex){
                    DesktopTrace.Log("WARN",Area,"Automatic LAN name unavailable ("+ex.GetType().Name+").");
                }
            }
        }
    }
    partial void WithdrawNames()
    {
        lock(announcements){
            foreach(var item in announcements.Values)item.Dispose();
            announcements.Clear();
        }
    }
}
