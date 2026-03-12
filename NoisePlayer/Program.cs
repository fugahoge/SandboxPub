using NAudio.Wave;

class Program
{
    static void Main(string[] args)
    {
        var noiseType = args.Length > 0 ? args[0].ToLower() : "pink";
        if (noiseType != "pink" && noiseType != "brown")
            throw new ArgumentException($"Unknown type: '{noiseType}'. Use 'pink' or 'brown'.");

        Console.WriteLine($"[{noiseType} noise] Playing... Press Ctrl+C to stop.");

        using var waveOut = new WaveOutEvent();
        waveOut.Init(noiseType == "pink" ? CreatePinkNoise() : CreateBrownNoise());
        waveOut.Play();

        var cts = new CancellationTokenSource();
        Console.CancelKeyPress += (_, e) => { e.Cancel = true; cts.Cancel(); };

        while (!cts.Token.IsCancellationRequested)
            Thread.Sleep(100);

        Console.WriteLine("Stopped.");
    }

    static IWaveProvider CreatePinkNoise()
    {
        var rng = new Random();
        var rows = new double[16];
        double runningSum = 0;
        int index = 0;

        return new FuncWaveProvider(buffer =>
        {
            for (int i = 0; i < buffer.Length; i++)
            {
                index++;
                int bits = Math.Min(TrailingZeros(index), rows.Length - 1);
                runningSum -= rows[bits];
                rows[bits] = rng.NextDouble() * 2 - 1;
                runningSum += rows[bits];

                double white = rng.NextDouble() * 2 - 1;
                buffer[i] = (float)((runningSum + white) / (rows.Length + 1) * 0.5);
            }
        });
    }

    static IWaveProvider CreateBrownNoise()
    {
        var rng = new Random();
        double last = 0;

        return new FuncWaveProvider(buffer =>
        {
            for (int i = 0; i < buffer.Length; i++)
            {
                last = Math.Clamp(last + (rng.NextDouble() * 2 - 1) * 0.02, -1.0, 1.0);
                buffer[i] = (float)last;
            }
        });
    }

    static int TrailingZeros(int n)
    {
        int count = 0;
        while ((n & 1) == 0) { n >>= 1; count++; }
        return count;
    }
}

class FuncWaveProvider(Action<float[]> fill) : IWaveProvider
{
    public WaveFormat WaveFormat { get; } = WaveFormat.CreateIeeeFloatWaveFormat(44100, 1);
    private readonly float[] _floatBuf = new float[4096];

    public int Read(byte[] buffer, int offset, int count)
    {
        int floatCount = count / 4;
        fill(_floatBuf.AsSpan(0, floatCount).ToArray());
        Buffer.BlockCopy(_floatBuf, 0, buffer, offset, count);
        return count;
    }
}
