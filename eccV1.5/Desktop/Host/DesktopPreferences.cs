using System.Text.Json;
using System.Diagnostics;

namespace Ecc.Desktop;

internal static class DesktopPreferences
{
    internal static volatile int DiscordPollSeconds=2;
    internal static long DiscordPollMs=>1000L*DiscordPollSeconds;
    internal static volatile bool MonitorAi=false, Verbose, Recording, MultiDayBudget;
}

internal sealed partial class DesktopWindow
{
    private bool initialWindow=true;
    private void ApplyGlobalSettings(JsonElement values,string area)
    {
        long start=Stopwatch.GetTimestamp();
        try{
            ApplyPreferences(values);
            DesktopTrace.Log("CONTEXT",area,"Applied monitoring, recording and Discord polling preferences. Window state applies at startup.");
        }catch(Exception ex){
            DesktopTrace.Log("ERROR",area,"Could not apply all preferences ("+ex.GetType().Name+"). Reload settings before making further changes.");
            throw;
        }finally{
            DesktopTrace.Log("PERF",area,"Time applying preferences to the running desktop",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
    }
    private void ApplyPreferences(JsonElement values)
    {
        servers?.ApplyAutomation(values);
        DesktopPreferences.DiscordPollSeconds=values.GetProperty("PollIntervalSeconds").GetInt32();
        DesktopPreferences.Verbose=values.GetProperty("DebugMode").GetBoolean();
        DesktopPreferences.MonitorAi=values.GetProperty("DesktopAiMonitoring").GetBoolean();
        DesktopTrace.DebugEnabled=DesktopPreferences.Verbose;
        DesktopTrace.Log("DEBUG","Global Settings","Applying the saved recording limits and startup window state.");
        DesktopPreferences.MultiDayBudget=values.TryGetProperty("DesktopMultiDayBudget",out var budget) && budget.ValueKind==JsonValueKind.True;
        bool wasRecording=DesktopPreferences.Recording;
        DesktopPreferences.Recording=values.GetProperty("DesktopRecording").GetBoolean();
        if(wasRecording&&!DesktopPreferences.Recording)telemetry?.RetryRecording();
        if(initialWindow && screenshot==null)
            WindowState=values.GetProperty("DesktopMaximized").GetBoolean()?FormWindowState.Maximized:FormWindowState.Normal;
        initialWindow=false;
    }
}

