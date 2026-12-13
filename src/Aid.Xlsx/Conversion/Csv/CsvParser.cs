using System.Text;

namespace Aid.Xlsx.Conversion.Csv;

/// <summary>
/// Streaming reader for RFC 4180-style delimited text. Quoted fields may contain the delimiter,
/// the quote character (doubled), and line breaks.
/// </summary>
internal static class CsvParser
{
    internal static void Read(TextReader reader, char delimiter, char quote, Action<string[]> onRecord)
    {
        var field = new StringBuilder(64);
        var record = new List<string>(16);
        var inQuotes = false;
        var fieldStarted = false;

        while (true)
        {
            var next = reader.Read();
            if (next < 0)
                break;

            var ch = (char)next;
            if (inQuotes)
            {
                if (ch == quote)
                {
                    if (reader.Peek() == quote)
                    {
                        reader.Read();
                        field.Append(quote);
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    field.Append(ch);
                }

                continue;
            }

            if (ch == quote && field.Length == 0)
            {
                inQuotes = true;
                fieldStarted = true;
                continue;
            }

            if (ch == delimiter)
            {
                record.Add(field.ToString());
                field.Clear();
                fieldStarted = true;
                continue;
            }

            if (ch is '\r' or '\n')
            {
                if (ch == '\r' && reader.Peek() == '\n')
                    reader.Read();

                record.Add(field.ToString());
                field.Clear();
                fieldStarted = false;
                onRecord([.. record]);
                record.Clear();
                continue;
            }

            field.Append(ch);
            fieldStarted = true;
        }

        if (inQuotes)
            throw new InvalidDataException("The delimited text ends inside a quoted field.");

        if (fieldStarted || record.Count > 0)
        {
            record.Add(field.ToString());
            onRecord([.. record]);
        }
    }
}
