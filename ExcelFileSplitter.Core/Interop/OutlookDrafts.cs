using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Interop;

public sealed class OutlookUnavailableException(string message, Exception? cause = null) : InvalidOperationException(message, cause);

/// <summary>Zakłada maile w „Wersjach roboczych” klasycznego Outlooka. Niczego nie wysyła.</summary>
public static class OutlookDrafts
{
    private const int MailItem = 0;
    private const int DraftsFolder = 16;

    private const string UseFilesInstead =
        "Nowy Outlook nie pozwala innym programom zakładać maili - użyj wtedy przycisku „Zapisz jako pliki .eml”.";

    /// <summary>Zwraca odbiorców, dla których szkic powstał.</summary>
    public static List<string> Create(
        IReadOnlyList<MailDraft> drafts, IProgressReporter reporter, CancellationToken cancellation = default)
    {
        dynamic outlook = Start();
        var created = new List<string>();
        try
        {
            foreach (MailDraft draft in drafts)
            {
                if (cancellation.IsCancellationRequested)
                {
                    reporter.Warning($"przerwano na żądanie użytkownika - szkiców: {created.Count} z {drafts.Count}");
                    break;
                }

                try
                {
                    CreateOne(outlook, draft);
                    created.Add(draft.Recipient);
                    reporter.Detail($"szkic dla {draft.Recipient}: {Path.GetFileName(draft.Attachment)}");
                }
                catch (Exception exception) when (Com.SaysNo(exception) && !Com.SessionIsDead(exception))
                {
                    reporter.Warning($"nie udało się założyć szkicu dla {draft.Recipient}: {exception.Message.Trim()}");
                }
                catch (Exception exception) when (Com.SessionIsDead(exception))
                {
                    reporter.Warning($"Outlook przestał odpowiadać ({exception.Message.Trim()}) - szkiców: {created.Count} z {drafts.Count}");
                    break;
                }
            }

            if (created.Count > 0) Com.WhenClosing(() => outlook.Session.GetDefaultFolder(DraftsFolder).Display());
            return created;
        }
        finally
        {
            Release(outlook);
        }
    }

    private static object Start()
    {
        Type? type = Type.GetTypeFromProgID("Outlook.Application")
                     ?? throw new OutlookUnavailableException($"Na tym komputerze nie ma klasycznego Outlooka. {UseFilesInstead}");
        try
        {
            return Activator.CreateInstance(type) ?? throw new OutlookUnavailableException($"Outlook się nie uruchomił. {UseFilesInstead}");
        }
        catch (Exception exception) when (exception is COMException or InvalidCastException or System.Reflection.TargetInvocationException)
        {
            throw new OutlookUnavailableException(
                $"Nie udało się połączyć z klasycznym Outlookiem ({exception.Message.Trim()}). {UseFilesInstead} Ten sam błąd " +
                "pojawia się, gdy tylko jeden z programów działa jako administrator.", exception);
        }
    }

    private static void CreateOne(dynamic outlook, MailDraft draft)
    {
        dynamic mail = outlook.CreateItem(MailItem);
        object? inspector = null;
        try
        {
            mail.To = string.Join("; ", draft.To);
            if (draft.Cc.Count > 0) mail.CC = string.Join("; ", draft.Cc);
            mail.Subject = draft.Subject;

            // Samo sięgnięcie po okno maila, bez pokazywania go, wstawia do treści podpis użytkownika.
            inspector = Com.Or<object?>(() => mail.GetInspector, null);
            string withSignature = Com.Or<string?>(() => (string?)mail.HTMLBody, null) ?? "";
            mail.HTMLBody = PutBefore(withSignature, EmlFile.HtmlBody(draft.Body));

            mail.Attachments.Add(draft.Attachment);
            mail.Save();
        }
        finally
        {
            Release(inspector);
            Release(mail);
        }
    }

    /// <summary>Wstawia treść na początek maila, przed podpis, który jest już w środku.</summary>
    internal static string PutBefore(string html, string text)
    {
        Match body = Regex.Match(html, "<body[^>]*>", RegexOptions.IgnoreCase);
        return body.Success
            ? html.Insert(body.Index + body.Length, text)
            : $"<html><body>{text}{html}</body></html>";
    }

    private static void Release(object? comObject)
    {
        if (OperatingSystem.IsWindows() && comObject is not null && Marshal.IsComObject(comObject)) Marshal.ReleaseComObject(comObject);
    }
}
