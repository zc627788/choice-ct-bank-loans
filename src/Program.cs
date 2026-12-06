using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Windows.Forms;

internal sealed class TeeTextWriter : TextWriter
{
    private readonly TextWriter primary;
    private readonly TextWriter secondary;

    internal TeeTextWriter(TextWriter primary, TextWriter secondary)
    {
        this.primary = primary;
        this.secondary = secondary;
    }

    public override Encoding Encoding
    {
        get { return Encoding.UTF8; }
    }

    public override void Write(char value)
    {
        primary.Write(value);
        if (secondary != null) secondary.Write(value);
    }

    public override void Write(string value)
    {
        primary.Write(value);
        if (secondary != null) secondary.Write(value);
    }

    public override void WriteLine(string value)
    {
        primary.WriteLine(value);
        if (secondary != null) secondary.WriteLine(value);
    }

    public override void Flush()
    {
        primary.Flush();
        if (secondary != null) secondary.Flush();
    }
}

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            return MainCore(args);
        }
        catch (Exception error)
        {
            if (args.Length == 0)
            {
                MessageBox.Show(
                    "启动失败：" + error.Message,
                    "Choice 批量导出",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            else
            {
                Console.Error.WriteLine(error.Message);
            }
            return 1;
        }
    }

    private static int MainCore(string[] args)
    {
        if (IsReadOnly(args)) return Run(args);
        using (var gate = new Mutex(false, @"Local\ChoiceBankLoansBatchExporter"))
        {
            bool owned;
            try
            {
                owned = gate.WaitOne(0);
            }
            catch (AbandonedMutexException)
            {
                owned = true;
            }
            if (!owned)
            {
                if (args.Length == 0)
                    MessageBox.Show("已有导出程序在运行，请等待当前任务完成。", "Choice 批量导出");
                else
                    Console.Error.WriteLine("已有导出程序在运行，请等待当前任务完成。");
                return 2;
            }
            try
            {
                return Run(args);
            }
            finally
            {
                gate.ReleaseMutex();
            }
        }
    }

    private static int Run(string[] args)
    {
        Application.DoEvents();
        bool interactive = args.Length == 0;
        if (interactive)
        {
            args = Launcher.Choose();
            if (args == null) return 0;
        }

        TextWriter originalOut = Console.Out;
        try
        {
            Console.OutputEncoding = Encoding.UTF8;
        }
        catch
        {
        }

        string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "choice-run.log");
        using (var stream = new FileStream(logFilePath, FileMode.Append, FileAccess.Write, FileShare.ReadWrite))
        using (var logWriter = new StreamWriter(stream, new UTF8Encoding(true)) { AutoFlush = true })
        using (var tee = new TeeTextWriter(logWriter, interactive ? null : originalOut))
        {
            Console.SetOut(tee);
            Console.SetError(tee);
            logWriter.WriteLine("[{0:yyyy-MM-dd HH:mm:ss.fff}] PID {1} {2}", DateTime.Now, Process.GetCurrentProcess().Id, string.Join(" ", args));

            ConsoleCancelEventHandler cancelHandler = (sender, e) =>
            {
                e.Cancel = true;
                ChoiceBatchExporter.RequestStop("收到控制台中断信号");
            };
            try
            {
                Console.CancelKeyPress += cancelHandler;
            }
            catch
            {
            }

            int result;
            try
            {
                result = ChoiceBatchExporter.Execute(args);
            }
            catch (OperationCanceledException canceled)
            {
                tee.WriteLine("任务已停止：" + canceled.Message);
                result = 2;
            }
            catch (Exception error)
            {
                tee.WriteLine("运行异常：" + error.Message);
                logWriter.WriteLine(error.ToString());
                result = 1;
            }
            finally
            {
                try
                {
                    Console.CancelKeyPress -= cancelHandler;
                }
                catch
                {
                }
            }

            logWriter.WriteLine("[{0:yyyy-MM-dd HH:mm:ss.fff}] Exit {1}", DateTime.Now, result);
            if (interactive)
            {
                MessageBox.Show(
                    result == 0
                        ? "本次运行已完成！请查看保存目录中的各省 Excel 文件、企业明细及运行汇总。"
                        : result == 2
                            ? "本次运行已停止，已完成文件和断点均已保留。\r\n" + logFilePath
                            : "本次运行出现异常，请查看日志后重跑续接。\r\n" + logFilePath,
                    "Choice 批量导出",
                    MessageBoxButtons.OK,
                    result == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            return result;
        }
    }

    private static bool IsReadOnly(string[] args)
    {
        return args.Length > 0 && (args[0] == "--verify" || args[0] == "--help" || args[0] == "-h");
    }
}
