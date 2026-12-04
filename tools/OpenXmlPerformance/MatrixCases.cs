using System.Numerics;

internal static class MatrixCases
{
    private sealed record Result(double[] Values, string Backend, double? Upload = null, double? Kernel = null,
        double? Readback = null, string? Reason = null);

    internal static void Run(Benchmark bench, int size, string gpuMode, int warmups, int repetitions)
    {
        var left = new double[size * size];
        var right = new double[left.Length];
        for (int i = 0; i < left.Length; i++)
        {
            left[i] = LeftValue(i);
            right[i] = RightValue(i);
        }

        OpenClMatrix? device = null;
        string? failure = gpuMode.StartsWith("fallback:", StringComparison.Ordinal) ? gpuMode[9..] : null;
        double[]? expected = null;
        try
        {
            for (int i = 0; i < warmups + repetitions; i++)
            {
                if (i == warmups) bench.DiscardSamples();
                if (gpuMode != "cpu" && expected is not null && i % 2 == 0) Gpu();
                var scalar = bench.Measure("multiply-host-arrays", () => Scalar(left, right, size), "cpu-scalar");
                expected ??= scalar;
                Verify(expected, scalar, size);
                Verify(expected, bench.Measure("multiply-host-arrays", () => Vectorized(left, right, size, false), "cpu-simd"), size);
                Verify(expected, bench.Measure("multiply-host-arrays", () => Vectorized(left, right, size, true), "cpu-simd-parallel"), size);
                if (gpuMode != "cpu" && (i == 0 || i % 2 != 0)) Gpu();
            }
        }
        finally
        {
            device?.Dispose();
        }

        void Gpu()
        {
            var result = bench.Measure("multiply-host-arrays", Compute,
                metrics: value => (value.Backend, value.Upload, value.Kernel, value.Readback, value.Reason));
            Verify(expected!, result.Values, size);
        }

        Result Compute()
        {
            if (failure is null)
            {
                try
                {
                    if (gpuMode == "simulate") throw new OpenClException("Simulated OpenCL allocation failure.");
                    device ??= new OpenClMatrix(size);
                    var result = device.Multiply(left, right);
                    return new Result(result.Values, device.Backend, result.Upload, result.Kernel, result.Readback);
                }
                catch (Exception exception) when (exception is OpenClException or DllNotFoundException or
                                                   EntryPointNotFoundException or BadImageFormatException)
                {
                    failure = exception.Message;
                    device?.Dispose();
                    device = null;
                }
            }
            return new Result(Vectorized(left, right, size, true), "cpu-fallback", Reason: failure);
        }
    }

    internal static double LeftValue(int index) => ((index * 13 + 19) % 103 - 51) / 32.0;
    internal static double RightValue(int index) => ((index * 17 + 3) % 97 - 48) / 19.0;

    private static double[] Scalar(double[] left, double[] right, int size)
    {
        var output = new double[left.Length];
        for (int row = 0; row < size; row++)
        for (int column = 0; column < size; column++)
        {
            double sum = 0;
            for (int k = 0; k < size; k++) sum += left[row * size + k] * right[k * size + column];
            output[row * size + column] = sum;
        }
        return output;
    }

    private static double[] Vectorized(double[] left, double[] right, int size, bool parallel)
    {
        var output = new double[left.Length];
        if (parallel) Parallel.For(0, size, Row);
        else for (int row = 0; row < size; row++) Row(row);
        return output;

        void Row(int row)
        {
            int rowStart = row * size;
            int width = Vector<double>.Count;
            for (int k = 0; k < size; k++)
            {
                double scalar = left[rowStart + k];
                var factor = new Vector<double>(scalar);
                int rightStart = k * size;
                int column = 0;
                for (; column <= size - width; column += width)
                {
                    var partial = new Vector<double>(output, rowStart + column);
                    var source = new Vector<double>(right, rightStart + column);
                    (partial + source * factor).CopyTo(output, rowStart + column);
                }
                for (; column < size; column++) output[rowStart + column] += right[rightStart + column] * scalar;
            }
        }
    }

    private static void Verify(double[] expected, double[] actual, int size)
    {
        for (int i = 0; i < expected.Length; i++)
            if (!double.IsFinite(actual[i]) ||
                Math.Abs(expected[i] - actual[i]) > 1e-10 * Math.Max(1, Math.Abs(expected[i])))
                throw new InvalidDataException($"Matrix parity failed at row {i / size}, column {i % size}.");
    }
}
