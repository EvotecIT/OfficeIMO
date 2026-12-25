using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    /// <summary>
    /// Copies an ordinary message, so it can be edited without changing this one. Attachment content is shared. The file
    /// association, raw source, raw TNEF attributes and typed Outlook items such as appointments are not copied.
    /// </summary>
    internal EmailDocument CreateMessageCopy() {
        var copy = new EmailDocument {
            Format = Format,
            OutlookItemKind = OutlookItemKind,
            MessageClass = MessageClass,
            OutlookCodePage = OutlookCodePage,
            Subject = Subject,
            From = CopyAddress(From),
            Sender = CopyAddress(Sender),
            ReceivedBy = CopyAddress(ReceivedBy),
            ReceivedRepresenting = CopyAddress(ReceivedRepresenting),
            MessageId = MessageId,
            Date = Date,
            ReceivedDate = ReceivedDate,
            MimeRegenerationLosses = MimeRegenerationLosses == null ? null : new List<MimeRegenerationLoss>(MimeRegenerationLosses),
            MimeHasRelatedScope = MimeHasRelatedScope,
            MimeRelatedHtmlAlternativeLocation = MimeRelatedHtmlAlternativeLocation,
            MimeHasMessageBody = MimeHasMessageBody,
            MimeSemanticSourceHasTextBody = MimeSemanticSourceHasTextBody
        };
        Body.CopyTo(copy.Body);
        copy.Protection.MessageClass = Protection.MessageClass;
        CopyMetadata(MessageMetadata, copy.MessageMetadata);
        copy._headers.AddRange(_headers.Select(header => new EmailHeader(header.Name, header.Value, header.RawValue)));
        copy._recipients.AddRange(_recipients.Select(CopyRecipient));
        copy._attachments.AddRange(_attachments.Select(attachment => attachment.CreateCopy()));
        copy._mapiProperties.AddRange(_mapiProperties.Select(MapiPropertySnapshot.Clone));
        if (_mapiWritePatch != null) copy.MapiWritePatch.Append(_mapiWritePatch);
        foreach (KeyValuePair<string, object?> property in _properties) copy._properties[property.Key] = property.Value;
        return copy;
    }

    internal static EmailAddress? CopyAddress(EmailAddress? address) => address == null ? null :
        new EmailAddress(address.Address, address.DisplayName, address.RawValue) { AddressType = address.AddressType };

    internal static EmailRecipient CopyRecipient(EmailRecipient recipient) {
        var copy = new EmailRecipient(recipient.Kind, CopyAddress(recipient.Address)!) {
            MapiRowId = recipient.MapiRowId,
            MapiObjectType = recipient.MapiObjectType,
            MapiDisplayType = recipient.MapiDisplayType,
            MapiDisplayTypeEx = recipient.MapiDisplayTypeEx
        };
        copy.MapiPropertyList.AddRange(recipient.MapiPropertyList.Select(MapiPropertySnapshot.Clone));
        return copy;
    }

    private static void CopyMetadata(EmailMessageMetadata source, EmailMessageMetadata target) {
        target.FollowUp.Status = source.FollowUp.Status;
        target.FollowUp.RawStatus = source.FollowUp.RawStatus;
        target.FollowUp.Request = source.FollowUp.Request;
        target.FollowUp.Title = source.FollowUp.Title;
        target.FollowUp.Start = source.FollowUp.Start;
        target.FollowUp.Due = source.FollowUp.Due;
        target.FollowUp.CompletedAt = source.FollowUp.CompletedAt;
        target.FollowUp.Icon = source.FollowUp.Icon;
        target.FollowUp.FlagString = source.FollowUp.FlagString;
        target.FollowUp.ValidRequestProof = source.FollowUp.ValidRequestProof;
        target.FollowUp.ToDoItemFlags = source.FollowUp.ToDoItemFlags;
        target.Reminder.IsSet = source.Reminder.IsSet;
        target.Reminder.DeltaMinutes = source.Reminder.DeltaMinutes;
        target.Reminder.Time = source.Reminder.Time;
        target.Reminder.SignalTime = source.Reminder.SignalTime;
        target.Reminder.Override = source.Reminder.Override;
        target.Reminder.PlaySound = source.Reminder.PlaySound;
        target.Reminder.SoundFile = source.Reminder.SoundFile;
        if (source.Voting.OptionsClearRequested) target.Voting.ClearOptions();
        target.Voting.Response = source.Voting.Response;
        target.Voting.RawVerbStream = (byte[]?)source.Voting.RawVerbStream?.Clone();
        target.Voting.OptionsDecoded = source.Voting.OptionsDecoded;
        foreach (OutlookVoteOption option in source.Voting.Options) {
            target.Voting.Options.Add(new OutlookVoteOption(option.DisplayName) {
                Id = option.Id,
                SendBehavior = option.SendBehavior,
                UseUsReplyHeaders = option.UseUsReplyHeaders
            });
        }
        target.SubjectPrefix = source.SubjectPrefix;
        target.NormalizedSubject = source.NormalizedSubject;
        target.ConversationTopic = source.ConversationTopic;
        target.ConversationIndex = (byte[]?)source.ConversationIndex?.Clone();
        target.InternetReferences = source.InternetReferences;
        target.InReplyToId = source.InReplyToId;
        target.Importance = source.Importance;
        target.Priority = source.Priority;
        target.IconIndex = source.IconIndex;
        target.IsDraft = source.IsDraft;
        target.IsRead = source.IsRead;
        target.ReadReceiptRequested = source.ReadReceiptRequested;
        target.ReadReceiptDestination = source.ReadReceiptDestination;
        target.DeliveryReceiptRequested = source.DeliveryReceiptRequested;
        target.DeliveryReceiptDestination = source.DeliveryReceiptDestination;
        target.Sensitivity = source.Sensitivity;
        target.OriginalSensitivity = source.OriginalSensitivity;
        target.LastModifierName = source.LastModifierName;
        target.LocaleId = source.LocaleId;
        target.DeclaredSize = source.DeclaredSize;
        target.ConversationId = (byte[]?)source.ConversationId?.Clone();
        target.EditorFormat = source.EditorFormat;
        target.ReactionsSummary = (byte[]?)source.ReactionsSummary?.Clone();
        target.OwnerReactionHistory = (byte[]?)source.OwnerReactionHistory?.Clone();
        target.OwnerReactionType = source.OwnerReactionType;
        target.OwnerReactionTime = source.OwnerReactionTime;
        target.ReactionsCount = source.ReactionsCount;
        target.CreatedDate = source.CreatedDate;
        target.ModifiedDate = source.ModifiedDate;
        foreach (string category in source.Categories) target.Categories.Add(category);
    }
}
