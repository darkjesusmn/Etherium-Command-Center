using System.Net.Http;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private const string FixtureKey="fake-fixture-secret";
    private sealed class MetricsFixture : HttpMessageHandler
    {
        internal int Calls;
        internal bool Timeout;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token){
            Calls++;
            if(request.RequestUri?.AbsoluteUri!="http://127.0.0.1:12435/api/ps"||request.Method!=HttpMethod.Get||
               request.Headers.Authorization?.ToString()!="Bearer "+FixtureKey)
                throw new Exception("Unexpected probe");
            if(Timeout)throw new TaskCanceledException("Synthetic timeout");
            return Task.FromResult(new HttpResponseMessage(System.Net.HttpStatusCode.OK){
                Content=new StringContent("""{"models":[{"name":"sample","size_vram":1073741824,"context_length":4096}]}""")
            });
        }
    }

    public static async Task Main(string[] args){
        var root=args.Single();
        var path=Path.Combine(root,"Config","DesktopAgents.dat");
        if(File.Exists(path))throw new Exception("Fixture must be empty");
        Environment.SetEnvironmentVariable("ECC_PATCH_MONITOR_DIR",root);
        var fake=new MetricsFixture();
        using var metrics=new AiMetrics(root,fake);
        async Task<JsonElement> ReadSample(){
            var result=JsonSerializer.SerializeToElement(await metrics.SampleAsync(CancellationToken.None));
            if(result.GetRawText().Contains(FixtureKey))throw new Exception("Exposed credentials");
            return result;
        }
        var idle=await ReadSample();
        if(fake.Calls!=0||idle.GetProperty("configured").GetBoolean()||idle.GetProperty("ollama").GetBoolean())throw new Exception("Unexpected idle probe");
        AgentStorage(path,new AgentConfig("local","127.0.0.1:12435",key:FixtureKey));
        if(File.ReadAllText(path).Contains(FixtureKey))throw new Exception("Plaintext key");
        var ok=await ReadSample();
        if(fake.Calls!=1||!ok.GetProperty("configured").GetBoolean()||!ok.GetProperty("ollama").GetBoolean()||
            ok.GetProperty("models")[0].GetProperty("vramGiB").GetDouble()!=1)throw new Exception("Configured sample failed");
        fake.Timeout=true;
        for(int i=0;i<3;i++){
            var failure=await ReadSample();
            if(fake.Calls!=2||failure.GetProperty("ollama").GetBoolean()||!failure.GetProperty("note").GetString()!.Contains("timed out"))
                throw new Exception("Timeout or backoff mismatch");
        }
        Console.WriteLine("PASS - Unconfigured idle, protected Local LLM configuration, authenticated synthetic response, timeout and backoff. No network I/O.");
    }
}
