Imports System.Numerics

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Partial Private NotInheritable Class FormulaCalculation

            Private Shared Function DivideWithWorksheetPrecision(numerator As Double, denominator As Double) As Double
                Dim quotient = numerator / denominator
                If Double.IsInfinity(quotient) OrElse Double.IsNaN(quotient) OrElse Math.Abs(quotient) < SmallestNormalDouble Then Return quotient

                Const exponentMask As Long = &H7FFL
                Const hiddenBit As Long = &H10000000000000L
                Const fractionMask As Long = hiddenBit - 1
                Dim quotientBits = BitConverter.DoubleToInt64Bits(Math.Abs(quotient))
                If (quotientBits And 1L) = 0L Then Return quotient

                Dim numeratorBits = BitConverter.DoubleToInt64Bits(Math.Abs(numerator))
                Dim denominatorBits = BitConverter.DoubleToInt64Bits(Math.Abs(denominator))
                Dim numeratorExponent = CInt((numeratorBits >> 52) And exponentMask)
                Dim denominatorExponent = CInt((denominatorBits >> 52) And exponentMask)
                If numeratorExponent = 0 OrElse denominatorExponent = 0 Then Return quotient
                Dim quotientExponent = CInt((quotientBits >> 52) And exponentMask)
                Dim shift = numeratorExponent - denominatorExponent - quotientExponent + 1023 + 52
                Dim numeratorSignificand = (numeratorBits And fractionMask) Or hiddenBit
                Dim denominatorSignificand = (denominatorBits And fractionMask) Or hiddenBit
                Dim quotientSignificand = (quotientBits And fractionMask) Or hiddenBit

                ' Excel on the reference build rounds division through a 64-bit binary significand.
                ' A result can change only when that rounding lands exactly on a Double midpoint.
                Dim scaledNumerator = New BigInteger(numeratorSignificand) << shift
                Dim errorNumerator = scaledNumerator - New BigInteger(quotientSignificand) * denominatorSignificand
                Dim distanceToMidpoint = denominatorSignificand - (BigInteger.Abs(errorNumerator) << 1)
                If (distanceToMidpoint << 11) > denominatorSignificand Then Return quotient

                Dim adjusted = BitConverter.Int64BitsToDouble(quotientBits + errorNumerator.Sign)
                Return If(quotient < 0, -adjusted, adjusted)
            End Function

        End Class
    End Class

End Namespace
