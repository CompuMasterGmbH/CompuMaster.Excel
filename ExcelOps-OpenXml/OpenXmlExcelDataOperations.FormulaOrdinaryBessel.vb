Imports MathNet.Numerics

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class FormulaCalculation
            ' Rational and asymptotic coefficients for integer-order Bessel functions (Numerical Recipes, section 6.5).
            Private Const BesselTwoOverPi As Double = 0.636619772
            Private Shared ReadOnly J0Numerator As Double() = {57568490574.0, -13362590354.0, 651619640.7, -11214424.18, 77392.33017, -184.9052456}
            Private Shared ReadOnly J0Denominator As Double() = {57568490411.0, 1029532985.0, 9494680.718, 59272.64853, 267.8532712, 1.0}
            Private Shared ReadOnly J1Numerator As Double() = {72362614232.0, -7895059235.0, 242396853.1, -2972611.439, 15704.4826, -30.16036606}
            Private Shared ReadOnly J1Denominator As Double() = {144725228442.0, 2300535178.0, 18583304.74, 99447.43394, 376.9991397, 1.0}
            Private Shared ReadOnly Y0Numerator As Double() = {-2957821389.0, 7062834065.0, -512359803.6, 10879881.29, -86327.92757, 228.4622733}
            Private Shared ReadOnly Y0Denominator As Double() = {40076544269.0, 745249964.8, 7189466.438, 47447.2647, 226.1030244, 1.0}
            Private Shared ReadOnly Y1Numerator As Double() = {-4.900604943E12, 1.275274390E12, -5.153438139E10, 7.349264551E8, -4.237922726E6, 8511.937935}
            Private Shared ReadOnly Y1Denominator As Double() = {2.499580570E13, 4.244419664E11, 3.733650367E9, 2.245904002E7, 102042.605, 354.9632885, 1.0}
            Private Shared ReadOnly OrderZeroCosine As Double() = {1.0, -0.001098628627, 0.00002734510407, -0.000002073370639, 0.0000002093887211}
            Private Shared ReadOnly OrderZeroSine As Double() = {-0.01562499995, 0.0001430488765, -0.000006911147651, 0.0000007621095161, -0.0000000934945152}
            Private Shared ReadOnly OrderOneCosine As Double() = {1.0, 0.00183105, -0.00003516396496, 0.000002457520174, -0.000000240337019}
            Private Shared ReadOnly OrderOneSine As Double() = {0.04687499995, -0.0002002690873, 0.000008449199096, -0.00000088228987, 0.000000105787412}

            ' Excel's large-argument J approximations have a separate coefficient table.
            Private Shared ReadOnly J0FarCosine As Double() = {1.0, -0.001098628267, 0.00002734510407, -0.000002073370639, 0.0000002093887211}
            Private Shared ReadOnly J0FarSine As Double() = {-0.01562499995, 0.0001430488765, -0.000006911147651, 0.0000007621095161, -0.0000000934935152}
            Private Shared ReadOnly J1FarCosine As Double() = {1.0, 0.00183105, -0.00003516396496, -0.00003516396496, 0.000002457520174, -0.000000240337019}

            Private Shared Function OrdinaryBessel(secondKind As Boolean, rank As Double, x As Double) As Double
                If rank <= 1.0 Then Return BesselStartingValue(secondKind, rank = 1.0, x)
                If x = 0.0 Then Return 0.0
                If rank > 4096.0 OrElse x < 1.0E-150 Then
                    Return If(secondKind, SpecialFunctions.BesselY(rank, x), SpecialFunctions.BesselJ(rank, x))
                End If

                Dim order = CInt(rank)
                Dim stepSize = 2.0 / x
                If secondKind OrElse x > rank Then
                    Dim previous = BesselStartingValue(secondKind, False, x)
                    Dim current = BesselStartingValue(secondKind, True, x)
                    For index = 1 To order - 1
                        Dim following = index * stepSize * current - previous
                        If Double.IsInfinity(following) Then Return following
                        previous = current
                        current = following
                    Next
                    Return current
                End If

                ' For J(n, x) at x <= n, run the recurrence backward and normalize by the sum of the even orders.
                Dim start = 2 * ((order + CInt(Math.Floor(Math.Sqrt(40.0 * order)))) \ 2)
                Dim nextOrder = 0.0
                Dim currentOrder = 1.0
                Dim requested = 0.0
                Dim evenOrderSum = 0.0
                For index = start To 1 Step -1
                    Dim preceding = index * stepSize * currentOrder - nextOrder
                    nextOrder = currentOrder
                    currentOrder = preceding
                    If Math.Abs(currentOrder) > 1.0E10 Then
                        nextOrder *= 1.0E-10
                        currentOrder *= 1.0E-10
                        requested *= 1.0E-10
                        evenOrderSum *= 1.0E-10
                    End If
                    If index Mod 2 <> 0 Then evenOrderSum += currentOrder
                    If index = order Then requested = nextOrder
                Next
                Return requested / (2.0 * evenOrderSum - currentOrder)
            End Function

            Private Shared Function BesselStartingValue(secondKind As Boolean, orderOne As Boolean, x As Double) As Double
                If x < 8.0 Then
                    Dim square = x * x
                    Dim factor = If(orderOne, x, 1.0)
                    Dim j = factor * BesselPolynomial(If(orderOne, J1Numerator, J0Numerator), square) /
                        BesselPolynomial(If(orderOne, J1Denominator, J0Denominator), square)
                    If Not secondKind Then Return j
                    Dim regular = factor * BesselPolynomial(If(orderOne, Y1Numerator, Y0Numerator), square) /
                        BesselPolynomial(If(orderOne, Y1Denominator, Y0Denominator), square)
                    Dim singular = If(orderOne, 1.0 / x, 0.0)
                    Return regular + BesselTwoOverPi * (j * Math.Log(x) - singular)
                End If

                Dim inverse = 8.0 / x
                Dim inverseSquare = inverse * inverse
                Dim cosine = If(orderOne, If(secondKind, OrderOneCosine, J1FarCosine), If(secondKind, OrderZeroCosine, J0FarCosine))
                Dim sine = If(orderOne, OrderOneSine, If(secondKind, OrderZeroSine, J0FarSine))
                Dim primary = BesselPolynomial(cosine, inverseSquare)
                Dim correction = inverse * BesselPolynomial(sine, inverseSquare)
                Dim phase = x - If(orderOne, 2.356194491, 0.785398164)
                Dim scale = Math.Sqrt(BesselTwoOverPi / x)
                Return scale * If(secondKind, Math.Sin(phase) * primary + Math.Cos(phase) * correction,
                                             Math.Cos(phase) * primary - Math.Sin(phase) * correction)
            End Function

        End Class

    End Class

End Namespace
