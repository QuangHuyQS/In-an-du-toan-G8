using System;
using System.Collections.Concurrent;
using System.Threading;
using System.Threading.Tasks;
using InAnG8.Core.Plan;

namespace InAnG8.App.Services;

/// <summary>
/// Một luồng nền giữ MỘT máy in nền (Excel) cho cả app: mọi lệnh in / xem trước xếp hàng chạy lần lượt.
/// Máy in nền chỉ khởi động khi có việc đầu tiên; Dispose (đóng app) tắt êm (xem ExcelSession.Dispose).
/// </summary>
public sealed class PrintWorker : IDisposable
{
    readonly BlockingCollection<Action> _q = new();
    readonly Thread _t;
    Func<IPrintHost> _factory;
    IPrintHost? _host;

    public PrintWorker(Func<IPrintHost> factory)
    {
        _factory = factory;
        _t = new Thread(() => { foreach (var a in _q.GetConsumingEnumerable()) a(); }) { IsBackground = true, Name = "InAnG8.PrintWorker" };
        _t.Start();
    }

    public string HostName { get; set; } = "Excel";

    /// <summary>Đổi máy in nền (Excel ↔ LibreOffice): xếp hàng sau việc đang chạy, tắt máy cũ, máy mới khởi động khi có việc.</summary>
    public void SwitchHost(Func<IPrintHost> factory, string name)
    {
        _q.Add(() =>
        {
            try { _host?.Dispose(); } catch { }
            _host = null;
            _factory = factory;
            HostName = name;
        });
    }

    /// <summary>Chạy f trên luồng in (sau các việc đã xếp trước).</summary>
    public Task<T> Run<T>(Func<IPrintHost, T> f)
    {
        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        _q.Add(() =>
        {
            try { tcs.SetResult(f(_host ??= _factory())); }
            catch (Exception e) { tcs.SetException(e); }
        });
        return tcs.Task;
    }

    public void Dispose()
    {
        _q.CompleteAdding();
        _t.Join(60000);
        try { _host?.Dispose(); } catch { }
        _host = null;
    }
}
