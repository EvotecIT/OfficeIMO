namespace OfficeIMO.Email.Tests;

public sealed class EmailAddressParsingTests {
    [Theory]
    [InlineData("ada@example.test", "ada@example.test", null)]
    [InlineData("Ada Lovelace <ada@example.test>", "ada@example.test", "Ada Lovelace")]
    [InlineData("\"Lovelace, Ada\" <ada@example.test>", "ada@example.test", "Lovelace, Ada")]
    [InlineData("=?utf-8?B?Wm/Dqw==?= <zoe@example.test>", "zoe@example.test", "Zo\u00EB")]
    [InlineData("\"ada, b\"@example.test", "\"ada, b\"@example.test", null)]
    [InlineData("\"ada@home\"@example.test", "\"ada@home\"@example.test", null)]
    [InlineData("Zo\u00EB <zo\u00EB@b\u00FCcher.example>", "zo\u00EB@b\u00FCcher.example", "Zo\u00EB")]
    public void One_address_is_read_in_header_form(string text, string address, string? displayName) {
        EmailAddress parsed = EmailAddress.Parse(text);

        Assert.Equal(address, parsed.Address);
        Assert.Equal(displayName, parsed.DisplayName);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Ada Lovelace")]
    [InlineData("ada@example.test, ben@example.test")]
    [InlineData("ada@")]
    [InlineData("Ada <ada@>")]
    [InlineData("Ada <@example.test>")]
    [InlineData("ada@home@example.test")]
    [InlineData("Ada <ada@home@example.test>")]
    [InlineData("Ada <ada@example..test>")]
    public void Text_without_exactly_one_address_is_refused(string? text) {
        Assert.False(EmailAddress.TryParse(text, out EmailAddress? address));
        Assert.Null(address);
        if (text != null) Assert.Throws<FormatException>(() => EmailAddress.Parse(text));
    }

    [Fact]
    public void Attachment_length_follows_new_content() {
        var attachment = new EmailAttachment { Content = new byte[3], Length = 3 };

        attachment.Content = new byte[5];

        Assert.Equal(5, attachment.Length);
    }
}
