using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Running;
using BenchmarkDotNet.Toolchains.InProcess.Emit;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    public class Program
    {
        public static void Main(string[] args)
        {
            // BenchmarkDotNet's own --inProcess switch adds a separate default job next to the
            // [SimpleJob] of each class, so every benchmark runs twice and the default job runs
            // far more iterations. Handle the switch here instead, as a mutator that only changes
            // the toolchain of the jobs the classes declare.
            IConfig? config = null;
            if (args.Any(a => string.Equals(a, "--inProcess", StringComparison.OrdinalIgnoreCase)))
            {
                args = args.Where(a => !string.Equals(a, "--inProcess", StringComparison.OrdinalIgnoreCase)).ToArray();
                config = DefaultConfig.Instance.AddJob(Job.Default.WithToolchain(InProcessEmitToolchain.Instance).AsMutator());
            }

            BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly).Run(args, config);
        }
    }
}
