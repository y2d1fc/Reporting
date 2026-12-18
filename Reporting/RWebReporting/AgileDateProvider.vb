

Imports System.Globalization

<Assembly: CLSCompliant(True)> 
''' <summary>
''' Custom Formatter for providing suffix text for day numbers 
''' (e.g. "1st", "22nd", "14th", etc.)
''' </summary>
Public NotInheritable Class AgileDateProvider
    Implements IFormatProvider
    Implements ICustomFormatter
    Private Function IFormatProvider_GetFormat(ByVal formatType As Type) As Object Implements IFormatProvider.GetFormat
        'If GetType(ICustomFormatter).Equals(formatType) Then
        Return Me
        'Else
        '    Return Nothing
        'End If
    End Function


    Private Function ICustomFormatter_Format(ByVal format As String, ByVal arg As Object, ByVal formatProvider As IFormatProvider) As String Implements ICustomFormatter.Format
        ' If this is a DateTime with a supported format string...

        If Not String.IsNullOrEmpty(format) AndAlso TypeOf arg Is DateTime Then
            Dim theDateTime As DateTime = CType(arg, DateTime)
            Dim formatString As String = format.Trim()

            If formatString.Equals("Dx", StringComparison.Ordinal) Then
                Return String.Format(formatProvider, "{1} {0:MMMM} {0:yyyy}", theDateTime, FormatDayNumberSuffix(theDateTime))

            ElseIf formatString.Equals("Mx", StringComparison.OrdinalIgnoreCase) Then
                Return String.Format(formatProvider, "{1} {0:MMMM}", theDateTime, FormatDayNumberSuffix(theDateTime))

            ElseIf formatString.Equals("fx", StringComparison.Ordinal) Then
                Return String.Format(formatProvider, "{1} {0:MMMM} {0:yyyy} {0:t}", theDateTime, FormatDayNumberSuffix(theDateTime))

            ElseIf formatString.Equals("Fx", StringComparison.Ordinal) Then
                Return String.Format(formatProvider, "{1} {0:MMMM} {0:yyyy} {0:T}", theDateTime, FormatDayNumberSuffix(theDateTime))

            ElseIf formatString.Equals("x", StringComparison.Ordinal) Then
                Return GetDayNumberSuffix(theDateTime)

            ElseIf formatString.Equals("Rx", StringComparison.OrdinalIgnoreCase) Then
                Return String.Format(formatProvider, "{0:ddd}, {1} {0:MMM} {0:yyyy} {0:T} GMT", theDateTime, FormatDayNumberSuffix(theDateTime))

            ElseIf formatString.Equals("Ux", StringComparison.Ordinal) Then
                Return String.Format(formatProvider, "{1} {0:MMMM} {0:yyyy} {0:T}", theDateTime, FormatDayNumberSuffix(theDateTime))
            End If

            format = format.Replace("x", GetDayNumberSuffix(theDateTime, "\"))
        End If

        ' If it's not a DateTime or has an unsupported format...


        If TypeOf arg Is IFormattable Then
            Return DirectCast(arg, IFormattable).ToString(format, formatProvider)
        Else
            Return arg.ToString()
        End If
    End Function


    ''' <summary>
    ''' Returns day number with two character suffix text for the 
    ''' day number component in the given date value
    ''' </summary>
    ''' <param name="theDate">theDate</param>
    ''' <returns>String of day number including suffix (1st, 2nd, 3rd, 4th etc.)</returns>
    Private Shared Function FormatDayNumberSuffix(ByVal theDate As DateTime, Optional ByVal ForceTwoDigits As Boolean = False) As String
        Dim ret As String
        If ForceTwoDigits Then
            ret = theDate.Day.ToString("00")
        Else
            ret = theDate.Day.ToString("0")
        End If
        Return ret & GetDayNumberSuffix(theDate)
    End Function

    ''' <summary>
    ''' Returns just the two character suffix text for the 
    ''' day number component in the given date value
    ''' </summary>
    ''' <param name="theDate">theDate</param>
    ''' <returns>String of day number suffix (st, nd, rd or th)</returns>
    Private Shared Function GetDayNumberSuffix(ByVal theDate As DateTime, Optional ByVal QualLiteral As String = "") As String

        Dim day As Integer = theDate.Day

        Select Case day
            Case 1, 21, 31
                'st
                Return QualLiteral & "s" & QualLiteral & "t"
            Case 2, 22
                'nd
                Return QualLiteral & "n" & QualLiteral & "d"
            Case 3, 23
                'rd
                Return QualLiteral & "r" & QualLiteral & "d"
            Case Else
                'th
                Return QualLiteral & "t" & QualLiteral & "h"
        End Select
    End Function


End Class

