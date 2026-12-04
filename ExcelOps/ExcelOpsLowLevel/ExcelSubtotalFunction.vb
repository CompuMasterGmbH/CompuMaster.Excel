Namespace ExcelOps

    ''' <summary>Specifies the aggregation used in worksheet SUBTOTAL formulas.</summary>
    Public Enum ExcelSubtotalFunction
        ''' <summary>Returns the average.</summary>
        Average = 1
        ''' <summary>Counts numeric values.</summary>
        CountNumbers = 2
        ''' <summary>Counts nonempty values.</summary>
        CountValues = 3
        ''' <summary>Returns the largest value.</summary>
        Maximum = 4
        ''' <summary>Returns the smallest value.</summary>
        Minimum = 5
        ''' <summary>Multiplies the values.</summary>
        Product = 6
        ''' <summary>Returns the sample standard deviation.</summary>
        SampleStandardDeviation = 7
        ''' <summary>Returns the population standard deviation.</summary>
        PopulationStandardDeviation = 8
        ''' <summary>Adds the values.</summary>
        Sum = 9
        ''' <summary>Returns the sample variance.</summary>
        SampleVariance = 10
        ''' <summary>Returns the population variance.</summary>
        PopulationVariance = 11
    End Enum

End Namespace
