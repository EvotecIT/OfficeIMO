namespace OfficeIMO.Email;

/// <summary>The details of an appointment, task or contact that Outlook shows above the notes and that an email header does not have.</summary>
internal static class EmailHtmlItemFields {
    internal static IEnumerable<KeyValuePair<string, string?>> Create(EmailDocument document, System.Globalization.CultureInfo? culture) {
        if (document.Appointment is { } appointment) {
            bool allDay = appointment.IsAllDay == true;
            // A date that the time zone of the item does not confirm can be off by one, so the stored time is shown instead.
            if (allDay && OutlookAllDayDates.Find(appointment.Start, appointment.End, appointment) is { IsCertain: true } dates) {
                yield return Field("Start", FormatDate(dates.First, culture));
                // The stored end is the midnight after the last day.
                yield return Field("End", appointment.End.HasValue ? FormatDate(dates.After > dates.First ? dates.After.AddDays(-1) : dates.First, culture) : null);
            } else {
                yield return Field("Start", FormatTime(appointment.Start, false, culture));
                yield return Field("End", FormatTime(appointment.End, false, culture));
            }
            if (allDay) yield return Field("All day", "Yes");
            yield return Field("Location", appointment.Location);
            yield return Field("Recurrence", appointment.RecurrencePattern ??
                (appointment.IsRecurring == true || appointment.Recurrence != null ? "Repeats" : null));
        }
        if (document.Task is { } task) {
            yield return Field("Start", FormatTime(task.Start, true, culture));
            yield return Field("Due", FormatTime(task.Due, true, culture));
            yield return Field("Status", task.Status switch {
                0 => "Not started", 1 => "In progress", 2 => "Completed", 3 => "Waiting on someone else", 4 => "Deferred",
                _ => task.IsComplete == true ? "Completed" : null
            });
            yield return Field("Completed", FormatTime(task.CompletedAt, true, culture));
            yield return Field("Percent complete", task.PercentComplete?.ToString("P0", culture ?? System.Globalization.CultureInfo.InvariantCulture));
            yield return Field("Owner", task.Owner);
            if (task.IsRecurring == true || task.Recurrence != null) yield return Field("Recurrence", "Repeats");
        }
        if (document.Contact is not { } contact) yield break;
        yield return Field("Name", contact.DisplayName == document.Subject ? null : contact.DisplayName);
        yield return Field("Company", contact.CompanyName);
        yield return Field("Department", contact.Department);
        yield return Field("Job title", contact.JobTitle);
        yield return Field("Email", FormatEmail(contact.Email1));
        yield return Field("Email 2", FormatEmail(contact.Email2));
        yield return Field("Email 3", FormatEmail(contact.Email3));
        yield return Field("Instant messaging", contact.InstantMessagingAddress);
        OutlookContactPhones phones = contact.Phones;
        yield return Field("Primary phone", phones.Primary);
        yield return Field("Business phone", phones.Business);
        yield return Field("Business phone 2", phones.Business2);
        yield return Field("Company phone", phones.CompanyMain);
        yield return Field("Assistant phone", phones.Assistant);
        yield return Field("Mobile phone", phones.Mobile);
        yield return Field("Home phone", phones.Home);
        yield return Field("Home phone 2", phones.Home2);
        yield return Field("Other phone", phones.Other);
        yield return Field("Car phone", phones.Car);
        yield return Field("Radio phone", phones.Radio);
        yield return Field("Pager", phones.Pager);
        yield return Field("Callback", phones.Callback);
        yield return Field("Business fax", phones.BusinessFax);
        yield return Field("Home fax", phones.HomeFax);
        yield return Field("Primary fax", phones.PrimaryFax);
        yield return Field("Telex", phones.Telex);
        yield return Field("Text telephone", phones.TextTelephone);
        yield return Field("ISDN", phones.Isdn);
        string? business = FormatAddress(contact.BusinessAddress);
        string? work = FormatAddress(contact.WorkAddress);
        string? home = FormatAddress(contact.HomeAddress);
        string? other = FormatAddress(contact.OtherAddress);
        yield return Field("Business address", business == home || business == other ? null : business);
        yield return Field("Work address", work == business && business != home && business != other ? null : work);
        yield return Field("Home address", home);
        yield return Field("Other address", other);
        yield return Field("Business web page", contact.BusinessHomePage);
        yield return Field("Personal web page", contact.PersonalHomePage);
        yield return Field("Birthday", FormatAnniversary(contact.Birthday, culture));
        yield return Field("Anniversary", FormatAnniversary(contact.WeddingAnniversary, culture));
        yield return Field("Manager", contact.ManagerName);
        yield return Field("Assistant", contact.AssistantName);
        yield return Field("Spouse", contact.SpouseName);
        yield return Field("Children", string.Join(", ", contact.Children));
        yield return Field("Office", contact.OfficeLocation);
        yield return Field("Profession", contact.Profession);
        yield return Field("Nickname", contact.NickName);
    }

    private static KeyValuePair<string, string?> Field(string name, string? value) => new KeyValuePair<string, string?>(name, value);

    private static string? FormatTime(DateTimeOffset? value, bool dateOnly, System.Globalization.CultureInfo? culture) =>
        value is not { } time ? null : time.ToString(dateOnly ? "dddd, d MMMM yyyy" : "dddd, d MMMM yyyy HH:mm zzz", CultureFor(time, culture));

    private static string? FormatDate(DateTime date, System.Globalization.CultureInfo? culture) =>
        FormatTime(new DateTimeOffset(date, TimeSpan.Zero), true, culture);

    // The year 1604 stands for a date without a year.
    private static string? FormatAnniversary(DateTimeOffset? value, System.Globalization.CultureInfo? culture) =>
        value is not { } date ? null : date.ToString(date.Year == 1604 ? "d MMMM" : "d MMMM yyyy", CultureFor(date, culture));

    // A date outside the range of the culture's calendar has no text in that calendar.
    private static System.Globalization.CultureInfo CultureFor(DateTimeOffset value, System.Globalization.CultureInfo? culture) =>
        Internal.OfficeDateText.CultureFor(value.DateTime, culture) ?? System.Globalization.CultureInfo.InvariantCulture;

    private static string? FormatEmail(OutlookContactEmailAddress email) => string.IsNullOrWhiteSpace(email.Address)
        ? email.DisplayName
        : string.IsNullOrWhiteSpace(email.DisplayName) || email.DisplayName == email.Address ? email.Address : email.DisplayName + " <" + email.Address + ">";

    private static string? FormatAddress(OutlookPostalAddress address) {
        if (!string.IsNullOrWhiteSpace(address.Formatted)) {
            return string.Join(", ", address.Formatted!.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()));
        }
        string text = string.Join(", ", new[] { address.PostOfficeBox, address.Street, address.City, address.StateOrProvince, address.PostalCode,
            address.Country }.Where(value => !string.IsNullOrWhiteSpace(value)));
        return text.Length == 0 ? null : text;
    }
}
