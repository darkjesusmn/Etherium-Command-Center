namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    private readonly TimeProvider updateClock=TimeProvider.System;
    private const string HytaleManualUpdate="Stop Hytale and run the official downloader yourself on the server PC. Verify files in Hytale Manager before starting.";

    // Older desktop clients may still submit an update approval. Refuse it
    // before acquiring a grant, stopping a server or dispatching a worker.
    internal Task<object> AgentUpdate(string agent,string prefix,string op,string id,string revision) =>
        Task.FromException<object>(new InvalidDataException(HytaleManualUpdate));
}
