using System.Text;

namespace ExcelFileSplitter.Core;

/// <summary>
/// Z których innych zapytań korzysta kod M. Potrzebne, żeby nie kazać zapytaniu brać kluczy z takiego, które samo
/// je czyta - Power Query odmówiłby wtedy odświeżenia (odwołanie w kółko).
/// </summary>
public static class QueryReferences
{
    private enum Scope { Let, Record, Other }

    private static readonly HashSet<string> Keywords = new(StringComparer.Ordinal)
    {
        "and", "as", "each", "else", "error", "false", "if", "in", "is", "let", "meta", "not", "null", "or",
        "otherwise", "section", "shared", "then", "true", "try", "type",
    };

    public static HashSet<string> Find(string code, IEnumerable<string> queryNames)
    {
        var queries = new HashSet<string>(queryNames, StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        var ownSteps = new HashSet<string>(StringComparer.Ordinal);

        var scopes = new Stack<Scope>();

        // Zaraz po „let”, „[” i po przecinku w nich stoi nazwa kroku albo pola, a nie odwołanie.
        bool naming = false;

        int position = 0;
        while (position < code.Length)
        {
            char character = code[position];

            if (char.IsWhiteSpace(character))
            {
                position++;
            }
            else if (At(code, position, "//"))
            {
                int end = code.IndexOf('\n', position);
                position = end < 0 ? code.Length : end + 1;
            }
            else if (At(code, position, "/*"))
            {
                int end = code.IndexOf("*/", position + 2, StringComparison.Ordinal);
                position = end < 0 ? code.Length : end + 2;
            }
            else if (character == '"')
            {
                ReadQuoted(code, ref position);
            }
            else if (At(code, position, "#\""))
            {
                position++;
                Meet(ReadQuoted(code, ref position));
            }
            else if (character == '_' || char.IsLetter(character))
            {
                int start = position;
                while (position < code.Length && IsNamePart(code[position])) position++;
                string word = code[start..position];

                if (word == "let")
                {
                    scopes.Push(Scope.Let);
                    naming = true;
                }
                else if (word == "in" && !naming)
                {
                    while (scopes.Count > 0 && scopes.Pop() != Scope.Let) { }
                }
                else if (naming || !Keywords.Contains(word))
                {
                    Meet(word);
                }
            }
            else if (At(code, position, "=>") || At(code, position, "<=") || At(code, position, ">="))
            {
                position += 2;
            }
            else
            {
                position++;
                switch (character)
                {
                    case '=':
                        naming = false;
                        break;
                    case ',':
                        naming = scopes.Count > 0 && scopes.Peek() is Scope.Let or Scope.Record;
                        break;
                    case '[' when FieldEnd(code, position) is int end:
                        position = end;
                        break;
                    case '[':
                        scopes.Push(Scope.Record);
                        naming = true;
                        break;
                    case '(' or '{':
                        scopes.Push(Scope.Other);
                        naming = false;
                        break;
                    case ')' or '}' or ']':
                        if (scopes.Count > 0 && scopes.Peek() != Scope.Let) scopes.Pop();
                        naming = false;
                        break;
                }
            }
        }

        used.ExceptWith(ownSteps);
        return used;

        void Meet(string name)
        {
            if (naming)
            {
                if (scopes.Peek() == Scope.Let) ownSteps.Add(name);
            }
            else if (queries.Contains(name))
            {
                used.Add(name);
            }
        }
    }

    private static bool At(string code, int position, string text) =>
        string.CompareOrdinal(code, position, text, 0, text.Length) == 0;

    private static bool IsNamePart(char character) => character is '_' or '.' || char.IsLetterOrDigit(character);

    /// <summary>Stoi na otwierającym cudzysłowie, zostawia za zamykającym.</summary>
    private static string ReadQuoted(string code, ref int position)
    {
        var text = new StringBuilder();
        position++;
        while (position < code.Length)
        {
            if (code[position] == '"')
            {
                if (position + 1 < code.Length && code[position + 1] == '"') position++;
                else
                {
                    position++;
                    break;
                }
            }
            text.Append(code[position++]);
        }
        return text.ToString();
    }

    /// <summary>Koniec odwołania do kolumny, np. [Klienci]. Null, gdy nawias otwiera rekord: [Nazwa = wartość].</summary>
    private static int? FieldEnd(string code, int position)
    {
        while (position < code.Length)
        {
            switch (code[position])
            {
                case ']': return position + 1;
                case '[' or '=': return null;
                case '"':
                    ReadQuoted(code, ref position);
                    break;
                default:
                    position++;
                    break;
            }
        }
        return null;
    }
}
