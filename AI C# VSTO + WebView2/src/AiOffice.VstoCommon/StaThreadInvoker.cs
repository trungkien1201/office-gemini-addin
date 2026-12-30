using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace AiOffice.VstoCommon
{
    /// <summary>
    /// Marshals Office COM Interop execution safely onto the host WinForms STA UI thread.
    /// Prevents RPC_E_WRONG_THREAD and cross-thread UI deadlocks.
    /// </summary>
    public sealed class StaThreadInvoker
    {
        private readonly Control _control;
        private readonly int _staThreadId;

        public StaThreadInvoker(Control control)
        {
            _control = control ?? throw new ArgumentNullException(nameof(control));
            _staThreadId = Thread.CurrentThread.ManagedThreadId;
            if (!_control.IsHandleCreated)
            {
                _ = _control.Handle;
            }
        }

        /// <summary>
        /// Creates a persistent hidden message-only WinForms host control owned for the lifetime
        /// of the VSTO Add-In so Office COM marshaling stays valid even when individual document task panes close.
        /// </summary>
        public static StaThreadInvoker CreatePersistent()
        {
            var host = new Control
            {
                Visible = false,
                TabStop = false
            };
            _ = host.Handle;
            return new StaThreadInvoker(host);
        }

        public Task<T> InvokeAsync<T>(Func<T> func, CancellationToken ct = default)
        {
            if (func == null) throw new ArgumentNullException(nameof(func));
            if (ct.IsCancellationRequested) return Task.FromCanceled<T>(ct);

            if (Thread.CurrentThread.ManagedThreadId == _staThreadId && !_control.InvokeRequired)
            {
                try
                {
                    return Task.FromResult(func());
                }
                catch (Exception ex)
                {
                    return Task.FromException<T>(ex);
                }
            }

            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            var execution = ExecutionContext.Capture();
            try
            {
                _control.BeginInvoke((Action)(() =>
                {
                    if (ct.IsCancellationRequested)
                    {
                        tcs.TrySetCanceled(ct);
                        return;
                    }
                    try
                    {
                        if (execution == null) tcs.TrySetResult(func());
                        else ExecutionContext.Run(execution, _ => tcs.TrySetResult(func()), null);
                    }
                    catch (Exception ex)
                    {
                        tcs.TrySetException(ex);
                    }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }
    }
}
