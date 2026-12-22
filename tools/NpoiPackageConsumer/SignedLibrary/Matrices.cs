using MathNet.Numerics.LinearAlgebra;

/// <summary>Exposes a signed Math.NET type from a library independent of the importer.</summary>
public static class Matrices
{
    /// <summary>Returns a two-by-two identity matrix.</summary>
    public static Matrix<double> Identity() => Matrix<double>.Build.DenseIdentity(2);
}
