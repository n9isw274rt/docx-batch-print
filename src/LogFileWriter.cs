using System.Collections.Concurrent;
using System.Text;

namespace DocxPrint;

/// <summary>
/// 日志磁盘写入放到单一后台线程并合并短时间内的多条日志，避免 UI 线程每条日志同步打盘；
/// 队列满或写入失败时静默丢弃，绝不影响打印/界面。界面里的日志文本框仍同步更新。
/// </summary>
internal static class LogFileWriter
{
    private sealed record Entry(string FilePath, string Line);

    private static readonly BlockingCollection<Entry> Queue = new(new ConcurrentQueue<Entry>(), 2048);
    private static readonly object WorkerGate = new();
    private static readonly object FileGate = new();
    private static Thread? _worker;
    private static int _dropped;

    static LogFileWriter()
    {
        AppDomain.CurrentDomain.ProcessExit += (_, _) => FlushNow();
    }

    public static void Enqueue(string line)
    {
        try
        {
            var dir = Path.Combine(AppSettings.DataDir, "logs");
            var file = Path.Combine(dir, $"{DateTime.Now:yyyyMMdd}.log");
            EnsureWorker();
            if (!Queue.TryAdd(new Entry(file, line + Environment.NewLine)))
                Interlocked.Increment(ref _dropped);
        }
        catch { }
    }

    private static void EnsureWorker()
    {
        if (_worker is not null) return;
        lock (WorkerGate)
        {
            if (_worker is not null) return;
            _worker = new Thread(WorkerLoop) { IsBackground = true, Name = "DocxPrint.LogWriter" };
            _worker.Start();
        }
    }

    private static void WorkerLoop()
    {
        var buffers = new Dictionary<string, StringBuilder>(StringComparer.OrdinalIgnoreCase);
        foreach (var first in Queue.GetConsumingEnumerable())
        {
            Add(buffers, first);
            var count = 1;
            while (count < 256 && Queue.TryTake(out var next, 5))
            {
                Add(buffers, next);
                count++;
            }
            Flush(buffers);
        }
    }

    private static void Add(Dictionary<string, StringBuilder> buffers, Entry entry)
    {
        if (!buffers.TryGetValue(entry.FilePath, out var sb))
        {
            sb = new StringBuilder(512);
            buffers[entry.FilePath] = sb;
        }
        sb.Append(entry.Line);
    }

    private static void Flush(Dictionary<string, StringBuilder> buffers)
    {
        if (buffers.Count == 0) return;
        lock (FileGate)
        {
            foreach (var (file, sb) in buffers)
            {
                try
                {
                    var dir = Path.GetDirectoryName(file);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    File.AppendAllText(file, sb.ToString());
                }
                catch { }
            }
        }
        buffers.Clear();
    }

    /// <summary>进程退出时尽力写完队列里剩余的日志（最多等一个短窗口）。</summary>
    private static void FlushNow()
    {
        try
        {
            var buffers = new Dictionary<string, StringBuilder>(StringComparer.OrdinalIgnoreCase);
            while (Queue.TryTake(out var entry)) Add(buffers, entry);
            Flush(buffers);
        }
        catch { }
    }
}
