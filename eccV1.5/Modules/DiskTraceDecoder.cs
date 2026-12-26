using System;
using System.IO;

namespace Ecc {
    public enum DiskTraceEventKind { ReadInit, WriteInit, ReadComplete, WriteComplete, ThreadStart, ThreadEnd, ThreadRundownStart, ThreadRundownEnd, ProcessStart, ProcessEnd, ProcessRundownStart, ProcessRundownEnd }
    // Numeric facts only. ProcessKey is a kernel identity key, NOT a process
    // creation timestamp. No event in this layer asserts verified profile ownership.
    public sealed class DecodedDiskTraceEvent {
        public readonly DiskTraceEventKind Kind;
        public readonly long TimestampQpc;
        public readonly long? RequestQpc;
        public readonly uint ProcessId, ThreadId, TransferBytes, ParentProcessId;
        public readonly int DiskNumber;
        public readonly ulong Irp, ProcessKey;
        public bool HasIssuingThread { get { return ThreadId != 0 && ThreadId != UInt32.MaxValue; } }
        internal DecodedDiskTraceEvent(DiskTraceEventKind kind, long timestamp, long? request, uint pid, uint tid, uint bytes, int disk, ulong irp, ulong key, uint parent = 0) {
            Kind = kind; TimestampQpc = timestamp; RequestQpc = request;
            ParentProcessId = parent;
            ProcessId = pid; ThreadId = tid; TransferBytes = bytes; DiskNumber = disk; Irp = irp; ProcessKey = key;
        }
    }
    public static class DiskTraceDecoder {
        // Known layouts only. An unsupported layout must invalidate the provider,
        // never fall back to completion-context header PID/TID or guessed offsets.
        public static int NumericPrefixLength(Guid provider, byte opcode, byte version, int pointerSize) {
            if (pointerSize != 4 && pointerSize != 8) throw new ArgumentException("Invalid event pointer size.");
            if (provider == WindowsDiskTraceReaderApi.DiskProvider) {
                if (opcode == 10 || opcode == 11) {
                    if (version < 1 || version > 3) throw new InvalidDataException("Unsupported disk completion layout.");
                    return 36 + 2 * pointerSize;
                }
                if (opcode == 12 || opcode == 13) {
                    if (version != 3) throw new InvalidDataException("Unsupported disk initiation layout.");
                    return pointerSize + 4;
                }
                return 0; // Flush/driver events are not read/write byte transfers.
            }
            if (provider == WindowsDiskTraceReaderApi.ThreadProvider) {
                if (opcode < 1 || opcode > 4) return 0;
                if (version < 2 || version > 3) throw new InvalidDataException("Unsupported thread identity layout.");
                return 8;
            }
            if (provider == WindowsDiskTraceReaderApi.ProcessProvider) {
                if (opcode < 1 || opcode > 4) return 0;
                if (version < 2 || version > 4) throw new InvalidDataException("Unsupported process identity layout.");
                // Version 2 has the same leading process key/PID but no
                // DirectoryTableBase pointer. Never copy its SID/string suffix.
                return version == 2 ? 16 + pointerSize : 16 + 2 * pointerSize;
            }
            return 0;
        }
        private static uint U32(byte[] data, int offset) {
            // ETW Windows payloads are little endian, independent of host conversion.
            return (uint)data[offset] | ((uint)data[offset + 1] << 8) | ((uint)data[offset + 2] << 16) | ((uint)data[offset + 3] << 24);
        }
        private static ulong U64(byte[] data, int offset) { return U32(data, offset) | ((ulong)U32(data, offset + 4) << 32); }
        private static ulong Pointer(byte[] data, int offset, int size) { return size == 4 ? U32(data, offset) : U64(data, offset); }
        private static void Issuer(uint thread) { if (thread == 0 || thread == UInt32.MaxValue) throw new InvalidDataException("Disk issuing thread is unavailable."); }
        public static string DescribeFailure(DiskTraceRecord record, Exception error) {
            string reason = error == null ? "Unknown decode failure." : error.GetType().Name + ": " + error.Message;
            string schema = record == null ? "null record" : "provider=" + record.Provider + " op=" + record.Opcode +
                " ver=" + record.Version + " bits=" + (record.PointerSize * 8) + " len=" + record.Payload.Length;
            if (record != null) {
                byte[] data = record.Payload;
                if (record.Provider == WindowsDiskTraceReaderApi.ProcessProvider && data.Length >= record.PointerSize + 4)
                    schema += " pid=" + U32(data, record.PointerSize) + " keyPresent=" + (Pointer(data, 0, record.PointerSize) != 0);
                else if (record.Provider == WindowsDiskTraceReaderApi.ThreadProvider && data.Length >= 8)
                    schema += " pid=" + U32(data, 0) + " tid=" + U32(data, 4);
                else if (record.Provider == WindowsDiskTraceReaderApi.DiskProvider) {
                    int offset = record.Opcode == 12 || record.Opcode == 13 ? record.PointerSize : 32 + 2 * record.PointerSize;
                    if (data.Length >= offset + 4) schema += " tid=" + U32(data, offset);
                }
            }
            return "Disk decode rejected: " + reason.Substring(0, Math.Min(reason.Length, 120)) + " [" + schema + "]";
        }
        public static DecodedDiskTraceEvent Decode(DiskTraceRecord record) {
            var report = DiskTiming.Report;
            if (report == null) return DecodeCore(record);
            // Time one record per 1024 per reader. Count every rejected decode,
            // with no duration contribution from an untimed rejection.
            if ((unchecked(decodeSequence++) & 1023) != 0) {
                try { return DecodeCore(record); }
                catch { report("Sampler.DiskTraceDecoder", 0, true); throw; }
            }
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = DecodeCore(record);
                failed = false;
                return value;
            } finally { report("Sampler.DiskTraceDecoder", started, failed); }
        }
        [ThreadStatic] private static uint decodeSequence;
        private static DecodedDiskTraceEvent DecodeCore(DiskTraceRecord record) {
            if (record == null) throw new ArgumentNullException("record");
            int length = NumericPrefixLength(record.Provider, record.Opcode, record.Version, record.PointerSize);
            if (length == 0) return null;
            byte[] data = record.Payload;
            if (data.Length < length) throw new InvalidDataException("Truncated numeric disk/identity payload.");
            int size = record.PointerSize;
            if (record.Provider == WindowsDiskTraceReaderApi.DiskProvider) {
                if (record.Opcode == 12 || record.Opcode == 13) {
                    ulong irp = Pointer(data, 0, size); uint thread = U32(data, size);
                    if (irp == 0) throw new InvalidDataException("Disk initiation has no IRP identity.");
                    return new DecodedDiskTraceEvent(record.Opcode == 12 ? DiskTraceEventKind.ReadInit : DiskTraceEventKind.WriteInit, record.TimestampQpc, null, 0, thread, 0, -1, irp, 0);
                }
                uint disk = U32(data, 0), bytes = U32(data, 8), tid = U32(data, 32 + 2 * size);
                ulong packet = Pointer(data, 24 + size, size), elapsed = U64(data, 24 + 2 * size);
                // An unavailable issuer is an ownership gap, not malformed byte
                // layout. Correlation must retain it without inventing a PID/TID.
                if (disk > Int32.MaxValue) throw new InvalidDataException("Physical disk number exceeds supported range.");
                if (packet == 0) throw new InvalidDataException("Disk completion has no IRP identity.");
                if (elapsed > (ulong)record.TimestampQpc) throw new InvalidDataException("Disk response time exceeds the event timestamp.");
                return new DecodedDiskTraceEvent(record.Opcode == 10 ? DiskTraceEventKind.ReadComplete : DiskTraceEventKind.WriteComplete,
                    record.TimestampQpc, record.TimestampQpc - (long)elapsed, 0, tid, bytes, (int)disk, packet, 0);
            }
            if (record.Provider == WindowsDiskTraceReaderApi.ThreadProvider) {
                uint pid = U32(data, 0), tid = U32(data, 4);
                // PID zero is Windows' idle pseudo-process, never an owned game
                // identity. Its zero thread/key facts are not malformed game data.
                if (pid == 0) return null;
                Issuer(tid);
                if (pid == UInt32.MaxValue) throw new InvalidDataException("Thread process identity is unavailable.");
                return new DecodedDiskTraceEvent((DiskTraceEventKind)((int)DiskTraceEventKind.ThreadStart + record.Opcode - 1), record.TimestampQpc, null, pid, tid, 0, -1, 0, 0);
            }
            uint process = U32(data, size); ulong key = Pointer(data, 0, size);
            if (process == 0) return null;
            if (process == UInt32.MaxValue || key == 0) throw new InvalidDataException("Process lifetime identity is unavailable.");
            return new DecodedDiskTraceEvent((DiskTraceEventKind)((int)DiskTraceEventKind.ProcessStart + record.Opcode - 1), record.TimestampQpc, null, process, 0, 0, -1, 0, key, U32(data, size + 4));
        }
    }
}
