using System.Runtime.InteropServices;
using System.Text;

internal sealed class OpenClException(string message) : Exception(message);

internal sealed unsafe class OpenClMatrix : IDisposable
{
    private const string Library = "OpenXmlPerformance.OpenCL";
    private const int Tile = 16;
    private const ulong DeviceTypeGpu = 1UL << 2;
    private const ulong QueueProfilingEnable = 1UL << 1;
    private const ulong MemReadOnly = 1UL << 2;
    private const ulong MemWriteOnly = 1UL << 1;
    private const uint DeviceName = 0x102B, DriverVersion = 0x102D, DeviceExtensions = 0x1030;
    private const uint BuildLog = 0x1183, ProfilingStart = 0x1282, ProfilingEnd = 0x1283;
    private readonly int size;
    private readonly nuint bytes;
    private nint context, queue, program, kernel, left, right, output;

    static OpenClMatrix()
    {
        NativeLibrary.SetDllImportResolver(typeof(OpenClMatrix).Assembly, (name, assembly, searchPath) =>
        {
            if (name != Library) return 0;
            string file = OperatingSystem.IsWindows() ? "OpenCL.dll" :
                OperatingSystem.IsMacOS() ? "/System/Library/Frameworks/OpenCL.framework/OpenCL" : "libOpenCL.so.1";
            var safeSearchPath = OperatingSystem.IsWindows() ? DllImportSearchPath.System32 : searchPath;
            return NativeLibrary.TryLoad(file, assembly, safeSearchPath, out nint library) ? library : 0;
        });
    }

    internal string Backend { get; }

    internal OpenClMatrix(int size)
    {
        this.size = size;
        bytes = checked((nuint)size * (nuint)size * sizeof(double));
        nint device = SelectDevice();
        Backend = $"opencl-fp64: {DeviceString(device, DeviceName)} ({DeviceString(device, DriverVersion)})";
        try
        {
            context = clCreateContext(null, 1, &device, 0, 0, out int status);
            Check(status, "create context");
            queue = clCreateCommandQueue(context, device, QueueProfilingEnable, out status);
            Check(status, "create command queue");
            byte[] source = Encoding.UTF8.GetBytes(KernelSource);
            fixed (byte* pointer = source)
            {
                nuint length = (nuint)source.Length;
                program = clCreateProgramWithSource(context, 1, &pointer, &length, out status);
                Check(status, "create program");
            }
            status = clBuildProgram(program, 1, &device, 0, 0, 0);
            if (status != 0)
                throw new OpenClException($"OpenCL build failed ({status}): {ProgramLog(device)}");
            kernel = clCreateKernel(program, "multiply", out status);
            Check(status, "create kernel");
            left = Allocate(MemReadOnly);
            right = Allocate(MemReadOnly);
            output = Allocate(MemWriteOnly);
            SetArgument(0, left);
            SetArgument(1, right);
            SetArgument(2, output);
            SetArgument(3, size);
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    internal (double[] Values, double Upload, double Kernel, double Readback) Multiply(double[] a, double[] b)
    {
        var result = new double[a.Length];
        nint writeA = 0, writeB = 0, compute = 0, read = 0;
        nuint padded = (nuint)((size + Tile - 1) / Tile * Tile);
        nuint* global = stackalloc nuint[2] { padded, padded };
        nuint* local = stackalloc nuint[2] { Tile, Tile };
        try
        {
            fixed (double* pa = a, pb = b, pc = result)
            {
                // Blocking transfers keep managed pointers valid without pinning beyond this scope.
                Check(clEnqueueWriteBuffer(queue, left, 1, 0, bytes, pa, 0, null, &writeA), "upload left matrix");
                Check(clEnqueueWriteBuffer(queue, right, 1, 0, bytes, pb, 0, null, &writeB), "upload right matrix");
                Check(clEnqueueNDRangeKernel(queue, kernel, 2, null, global, local, 0, null, &compute), "execute kernel");
                Check(clEnqueueReadBuffer(queue, output, 1, 0, bytes, pc, 0, null, &read), "read result");
            }
            return (result, Duration(writeA) + Duration(writeB), Duration(compute), Duration(read));
        }
        finally
        {
            foreach (nint item in new[] { writeA, writeB, compute, read })
                if (item != 0) clReleaseEvent(item);
        }
    }

    private static nint SelectDevice()
    {
        int status = clGetPlatformIDs(0, null, out uint platforms);
        if (status == -1001 || platforms == 0) throw new OpenClException("No OpenCL platform is registered.");
        Check(status, "enumerate platforms");
        var platformIds = new nint[platforms];
        fixed (nint* ids = platformIds) Check(clGetPlatformIDs(platforms, ids, out _), "read platforms");
        string? match = Environment.GetEnvironmentVariable("COMPUMASTER_EXCEL_BENCH_GPU");
        foreach (nint platform in platformIds)
        {
            status = clGetDeviceIDs(platform, DeviceTypeGpu, 0, null, out uint count);
            if (status == -1) continue;
            Check(status, "enumerate GPUs");
            var devices = new nint[count];
            fixed (nint* ids = devices) Check(clGetDeviceIDs(platform, DeviceTypeGpu, count, ids, out _), "read GPUs");
            foreach (nint device in devices)
                if (DeviceString(device, DeviceExtensions).Split(' ').Contains("cl_khr_fp64") &&
                    (string.IsNullOrEmpty(match) || DeviceString(device, DeviceName).Contains(match, StringComparison.OrdinalIgnoreCase)))
                    return device;
        }
        throw new OpenClException("No matching OpenCL GPU with FP64 support is available.");
    }

    private static string DeviceString(nint device, uint key)
    {
        Check(clGetDeviceInfo(device, key, 0, null, out nuint length), "query device information");
        byte[] buffer = new byte[checked((int)length)];
        fixed (byte* data = buffer) Check(clGetDeviceInfo(device, key, length, data, out _), "read device information");
        return Encoding.UTF8.GetString(buffer).TrimEnd('\0');
    }

    private string ProgramLog(nint device)
    {
        Check(clGetProgramBuildInfo(program, device, BuildLog, 0, null, out nuint length), "query build log");
        byte[] buffer = new byte[checked((int)length)];
        fixed (byte* data = buffer) Check(clGetProgramBuildInfo(program, device, BuildLog, length, data, out _), "read build log");
        return Encoding.UTF8.GetString(buffer).TrimEnd('\0');
    }

    private nint Allocate(ulong flags)
    {
        nint buffer = clCreateBuffer(context, flags, bytes, 0, out int status);
        Check(status, "allocate device buffer");
        return buffer;
    }

    private void SetArgument<T>(uint index, T value) where T : unmanaged =>
        Check(clSetKernelArg(kernel, index, (nuint)sizeof(T), &value), "set kernel argument");

    private static double Duration(nint item)
    {
        Check(clGetEventProfilingInfo(item, ProfilingStart, sizeof(ulong), out ulong start, null), "query GPU start time");
        Check(clGetEventProfilingInfo(item, ProfilingEnd, sizeof(ulong), out ulong end, null), "query GPU end time");
        if (end < start) throw new OpenClException("The GPU reported an invalid profiling interval.");
        return (end - start) / 1_000_000.0;
    }

    private static void Check(int status, string operation)
    {
        if (status != 0) throw new OpenClException($"OpenCL could not {operation} (status {status}).");
    }

    public void Dispose()
    {
        if (output != 0) clReleaseMemObject(output);
        if (right != 0) clReleaseMemObject(right);
        if (left != 0) clReleaseMemObject(left);
        if (kernel != 0) clReleaseKernel(kernel);
        if (program != 0) clReleaseProgram(program);
        if (queue != 0) clReleaseCommandQueue(queue);
        if (context != 0) clReleaseContext(context);
        output = right = left = kernel = program = queue = context = 0;
    }

    private const string KernelSource = """
        #pragma OPENCL EXTENSION cl_khr_fp64 : enable
        #pragma OPENCL FP_CONTRACT OFF
        #define TILE 16
        __kernel void multiply(__global const double *a, __global const double *b,
                               __global double *c, const int size) {
            int column = get_global_id(0), row = get_global_id(1);
            int x = get_local_id(0), y = get_local_id(1);
            __local double leftTile[TILE][TILE];
            __local double rightTile[TILE][TILE];
            double sum = 0.0;
            for (int base = 0; base < size; base += TILE) {
                leftTile[y][x] = row < size && base + x < size ? a[row * size + base + x] : 0.0;
                rightTile[y][x] = base + y < size && column < size ? b[(base + y) * size + column] : 0.0;
                barrier(CLK_LOCAL_MEM_FENCE);
                for (int k = 0; k < TILE; k++) sum += leftTile[y][k] * rightTile[k][x];
                barrier(CLK_LOCAL_MEM_FENCE);
            }
            if (row < size && column < size) c[row * size + column] = sum;
        }
        """;

    [DllImport(Library)] private static extern int clGetPlatformIDs(uint count, nint* platforms, out uint found);
    [DllImport(Library)] private static extern int clGetDeviceIDs(nint platform, ulong type, uint count, nint* devices, out uint found);
    [DllImport(Library)] private static extern int clGetDeviceInfo(nint device, uint name, nuint bytes, void* value, out nuint written);
    [DllImport(Library)] private static extern nint clCreateContext(nint* properties, uint count, nint* devices, nint callback, nint user, out int error);
    [DllImport(Library)] private static extern nint clCreateCommandQueue(nint context, nint device, ulong properties, out int error);
    [DllImport(Library)] private static extern nint clCreateProgramWithSource(nint context, uint count, byte** strings, nuint* lengths, out int error);
    [DllImport(Library)] private static extern int clBuildProgram(nint program, uint count, nint* devices, nint options, nint callback, nint user);
    [DllImport(Library)] private static extern int clGetProgramBuildInfo(nint program, nint device, uint key, nuint bytes, void* value, out nuint written);
    [DllImport(Library)] private static extern nint clCreateKernel(nint program, [MarshalAs(UnmanagedType.LPStr)] string name, out int error);
    [DllImport(Library)] private static extern nint clCreateBuffer(nint context, ulong flags, nuint size, nint hostPointer, out int error);
    [DllImport(Library)] private static extern int clSetKernelArg(nint kernel, uint arg, nuint bytes, void* data);
    [DllImport(Library)] private static extern int clEnqueueWriteBuffer(nint queue, nint buffer, uint blocking, nuint offset, nuint bytes, void* data, uint count, nint* waits, nint* result);
    [DllImport(Library)] private static extern int clEnqueueReadBuffer(nint queue, nint buffer, uint blocking, nuint offset, nuint bytes, void* data, uint count, nint* waits, nint* result);
    [DllImport(Library)] private static extern int clEnqueueNDRangeKernel(nint queue, nint kernel, uint dimensions, nuint* offset, nuint* globalSize, nuint* localSize, uint count, nint* waits, nint* result);
    [DllImport(Library)] private static extern int clGetEventProfilingInfo(nint item, uint key, nuint bytes, out ulong value, nuint* written);
    [DllImport(Library)] private static extern int clReleaseEvent(nint item);
    [DllImport(Library)] private static extern int clReleaseMemObject(nint buffer);
    [DllImport(Library)] private static extern int clReleaseKernel(nint kernel);
    [DllImport(Library)] private static extern int clReleaseProgram(nint program);
    [DllImport(Library)] private static extern int clReleaseCommandQueue(nint queue);
    [DllImport(Library)] private static extern int clReleaseContext(nint context);
}
