#nullable enable
using System;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Threading;

namespace Ecc.Desktop;

internal sealed class LanMdns : IDisposable
{
    private const uint Pending = 9506;
    private readonly object gate = new();
    private readonly Func<bool, IntPtr, uint> submit;
    private readonly string host, service;
    private readonly uint ip;
    private readonly ushort port;
    private IntPtr request, instance;
    private GCHandle context;
    private bool disposed, removing;
    private volatile string state = "failed";
    internal string State => state;

    [StructLayout(LayoutKind.Sequential)]
    internal struct Request
    {
        internal uint Version, InterfaceIndex;
        internal IntPtr Instance, Callback, Context, Credentials;
        internal int Unicast;
    }

    [UnmanagedFunctionPointer(CallingConvention.Winapi)]
    internal delegate void Completion(uint status, IntPtr context, IntPtr result);
    private static readonly Completion Callback = Complete;

    [DllImport("dnsapi.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr DnsServiceConstructInstance(string service, string host, ref uint ipv4,
        IntPtr ipv6, ushort port, ushort priority, ushort weight, uint count, IntPtr keys, IntPtr values);
    [DllImport("dnsapi.dll", ExactSpelling = true)]
    private static extern void DnsServiceFreeInstance(IntPtr instance);
    [DllImport("dnsapi.dll", ExactSpelling = true)]
    private static extern uint DnsServiceRegister(IntPtr request, IntPtr cancel);
    [DllImport("dnsapi.dll", ExactSpelling = true)]
    private static extern uint DnsServiceDeRegister(IntPtr request, IntPtr cancel);

    internal static LanMdns Start(string name, IPAddress address, int port, int interfaceIndex) =>
        new(name, address, port, interfaceIndex, static (remove, p) =>
            remove ? DnsServiceDeRegister(p, IntPtr.Zero) : DnsServiceRegister(p, IntPtr.Zero));

    // The submission seam allows offline tests to exercise the native request and callback ABI.
    internal LanMdns(string name, IPAddress address, int port, int interfaceIndex, Func<bool, IntPtr, uint> submit)
    {
        this.submit = submit;
        host = name;
        service = "";
        if (!OperatingSystem.IsWindows() || interfaceIndex <= 0 || port is < 1 or > 65535 ||
            address?.AddressFamily != AddressFamily.InterNetwork || IPAddress.IsLoopback(address) ||
            string.IsNullOrEmpty(name) || !name.EndsWith(".local", StringComparison.OrdinalIgnoreCase)) return;
        string label = name[..^6];
        if (label.Length is < 1 or > 63 || label[0] == '-' || label[^1] == '-') return;
        foreach (char c in label)
            if (!char.IsAsciiLetterOrDigit(c) && c != '-') return;
        byte[] bytes = address.GetAddressBytes();
        if (bytes[0] is 0 or >= 224) return;
        ip = BitConverter.ToUInt32(bytes);
        this.port = (ushort)port;
        service = label + "._https._tcp.local";
        lock (gate)
        {
            try
            {
                uint ipv4 = ip;
                instance = DnsServiceConstructInstance(service, host, ref ipv4, IntPtr.Zero, this.port,
                    0, 0, 0, IntPtr.Zero, IntPtr.Zero);
                if (instance == IntPtr.Zero) return;
                context = GCHandle.Alloc(this);
                request = Marshal.AllocHGlobal(Marshal.SizeOf<Request>());
                Marshal.StructureToPtr(new Request
                {
                    Version = 1, InterfaceIndex = (uint)interfaceIndex, Instance = instance,
                    Callback = Marshal.GetFunctionPointerForDelegate(Callback), Context = GCHandle.ToIntPtr(context)
                }, request, false);
                state = "pending";
                uint status = submit(false, request);
                if (status != Pending) Fail(status);
            }
            catch (Exception) { Fail(0); }
        }
    }

    private void Fail(uint status)
    {
        state = status is 52 or 183 or 9006 or 9007 or 9711 ? "conflict" : "failed";
        Release();
    }

    private void Release()
    {
        if (context.IsAllocated) context.Free();
        Marshal.FreeHGlobal(request);
        request = IntPtr.Zero;
        if (instance != IntPtr.Zero) DnsServiceFreeInstance(instance);
        instance = IntPtr.Zero;
    }

    private static void Complete(uint status, IntPtr token, IntPtr result)
    {
        // Never re-enter DNSAPI from its own callback or free a request while submit is returning.
        var owner = (LanMdns)GCHandle.FromIntPtr(token).Target!;
        ThreadPool.QueueUserWorkItem(_ => owner.Finish(status, result));
    }

    private static bool Matches(IntPtr result, int index, string expected) =>
        string.Equals(Marshal.PtrToStringUni(Marshal.ReadIntPtr(result, index * IntPtr.Size))?.TrimEnd('.'),
            expected, StringComparison.OrdinalIgnoreCase);

    private void Finish(uint status, IntPtr result)
    {
        lock (gate)
        {
            bool freeCopy = result != IntPtr.Zero && result != instance;
            try
            {
                if (removing) { Release(); return; }
                if (status != 0) { Fail(status); return; }
                if (result == IntPtr.Zero) state = "failed";
                else if (!Matches(result, 0, service) || !Matches(result, 1, host)) state = "conflict";
                else
                {
                    IntPtr reportedIp = Marshal.ReadIntPtr(result, 2 * IntPtr.Size);
                    state = (reportedIp == IntPtr.Zero || unchecked((uint)Marshal.ReadInt32(reportedIp)) == ip)
                        && unchecked((ushort)Marshal.ReadInt16(result, 4 * IntPtr.Size)) == port
                        ? "advertised" : "failed";
                }
                if (disposed || state != "advertised")
                {
                    // A renamed registration must be withdrawn under its actual registered name.
                    if (freeCopy)
                    {
                        Marshal.WriteIntPtr(request, Marshal.OffsetOf<Request>(nameof(Request.Instance)).ToInt32(), result);
                        DnsServiceFreeInstance(instance);
                        instance = result;
                        freeCopy = false;
                    }
                    Withdraw();
                }
            }
            finally { if (freeCopy) DnsServiceFreeInstance(result); }
        }
    }

    private void Withdraw()
    {
        removing = true;
        if (disposed) state = "failed";
        try { if (submit(true, request) == Pending) return; }
        catch (Exception) { }
        Release();
    }

    public void Dispose()
    {
        lock (gate)
        {
            if (disposed) return;
            disposed = true;
            // While pending, the GCHandle roots the request until Finish can withdraw a late success.
            if (state == "advertised") Withdraw();
        }
    }
}
