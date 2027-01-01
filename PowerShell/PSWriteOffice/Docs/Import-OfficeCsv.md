---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Import-OfficeCsv
## SYNOPSIS
Imports CSV rows as PSCustomObjects, dictionaries, or a DataTable.

## SYNTAX
### Path (Default)
```powershell
Import-OfficeCsv [-Path] <string[]> [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-Delimiter <string>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### Document
```powershell
Import-OfficeCsv -Document <CsvDocument> [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### PathCulture
```powershell
Import-OfficeCsv [-Path] <string[]> -UseCulture [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### PathDetect
```powershell
Import-OfficeCsv [-Path] <string[]> -DetectDelimiter [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-DelimiterCandidates <char[]>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### LiteralPath
```powershell
Import-OfficeCsv -LiteralPath <string[]> [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-Delimiter <string>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### LiteralPathCulture
```powershell
Import-OfficeCsv -LiteralPath <string[]> -UseCulture [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

### LiteralPathDetect
```powershell
Import-OfficeCsv -LiteralPath <string[]> -DetectDelimiter [-NoHeader] [-Header <string[]>] [-SkipRows <int>] [-DelimiterCandidates <char[]>] [-TrimWhitespace] [-AllowEmptyLines] [-NoSkipCommentRowsBeforeHeader] [-SkipCommentRows] [-CommentCharacter <char>] [-NoW3CFieldsHeader] [-ColumnCountMismatchPolicy <CsvColumnCountMismatchPolicy>] [-DuplicateHeaderBehavior <CsvDuplicateHeaderBehavior>] [-NullValue <string>] [-QuoteCharacter <char>] [-EscapeCharacter <Char>] [-DateTimeFormats <string[]>] [-AllowOtherDateTimeFormats] [-QuoteParsingMode <CsvQuoteParsingMode>] [-StaticColumns <IDictionary>] [-CompressionType <CsvCompressionType>] [-MaxDecompressedBytes <Int64>] [-MaxInputBytes <Int64>] [-Mode <CsvReadMode>] [-Culture <cultureinfo>] [-Encoding <Encoding>] [-ParseErrorAction <CsvParseErrorAction>] [-MaxParseErrors <int>] [-MaxFieldLength <Int32>] [-MaxQuotedFieldLength <Int32>] [-NormalizeQuotes] [-InternStrings] [-ProgressInterval <Int32>] [-InferSchema] [-SchemaSampleRows <int>] [-ColumnType <IDictionary>] [-As <OfficeCsvOutput>] [<CommonParameters>]
```

## DESCRIPTION
Uses the CSV header to map fields to property names.

## EXAMPLES

### EXAMPLE 1
```powershell
Import-OfficeCsv -Path .\data.csv | Format-Table
```

Imports each row as a PSCustomObject.

### EXAMPLE 2
```powershell
Import-OfficeCsv -Path .\data.csv -As Hashtable | ForEach-Object { $_['Name'] }
```

Uses hashtables for dynamic schemas or key-based access.

### EXAMPLE 3
```powershell
Import-OfficeCsv -Path .\data.csv -As DataTable
```

Emits one DataTable per input file for database and table-oriented workflows.

## PARAMETERS

### -AllowEmptyLines
Allow empty lines in the input.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowOtherDateTimeFormats
Also read text as a date when it matches none of -DateTimeFormats but is an ISO 8601 date or one the culture recognizes.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -As
Output shape: Object, Hashtable, DataTable, DataReader or Document.

```yaml
Type: OfficeCsvOutput
Parameter Sets: Path, Document, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Object, Hashtable, DataTable, DataReader, Document

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ColumnCountMismatchPolicy
Controls how rows with fewer or more fields than the header are handled.

```yaml
Type: CsvColumnCountMismatchPolicy
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Strict, PadMissingFieldsAndIgnoreExtraFields

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ColumnType
Explicit column types used when emitting DataTable or IDataReader output.

```yaml
Type: IDictionary
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CommentCharacter
Character that identifies comment rows.

```yaml
Type: Char
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CompressionType
Compression used when reading files. Auto infers from the file extension.

```yaml
Type: CsvCompressionType
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: None, Auto, GZip, Deflate, Brotli, ZLib

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Culture
Culture used for type conversions.

```yaml
Type: CultureInfo
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DateTimeFormats
Exact date/time formats used by typed conversions and validation. Text that matches none of them is not read as a date, unless -AllowOtherDateTimeFormats is set.

```yaml
Type: String[]
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Delimiter
Field delimiter, including multi-character delimiters.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DelimiterCandidates
Delimiter candidates to consider when detecting the delimiter.

```yaml
Type: Char[]
Parameter Sets: PathDetect, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DetectDelimiter
Detect the delimiter from the first meaningful records.

```yaml
Type: SwitchParameter
Parameter Sets: PathDetect, LiteralPathDetect
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
CSV document to read when already loaded.

```yaml
Type: CsvDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -DuplicateHeaderBehavior
Controls how duplicate header names are handled.

```yaml
Type: CsvDuplicateHeaderBehavior
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Preserve, Rename, Throw

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Encoding
Encoding used when reading the file: a name such as utf8 or unicode, a code page number or an Encoding object.

```yaml
Type: Encoding
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -EscapeCharacter
Character that escapes the quote character, or itself, inside quoted fields, such as a backslash. Leave unset to read a doubled quote character as one.

```yaml
Type: Char
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Header
Explicit header names to use; when provided, the first CSV record is treated as data.

```yaml
Type: String[]
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InferSchema
Infer typed columns when -As DataTable or -As DataReader is used.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InternStrings
Reuse repeated string values through a per-read cache.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to one or more CSV files.

```yaml
Type: String[]
Parameter Sets: LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -MaxDecompressedBytes
Maximum decompressed bytes to read from compressed CSV files. The default is 256 MiB or 200 times the compressed size, whichever is larger.

```yaml
Type: Int64
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxFieldLength
Maximum length allowed for any parsed field.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxInputBytes
Maximum input bytes to read. Streamed imports read files of any size unless this is set; imports that load the
whole file into memory default to 256 MiB.

```yaml
Type: Int64
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxParseErrors
Maximum number of records skipped with -ParseErrorAction SkipRow before parsing fails.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxQuotedFieldLength
Maximum length allowed for fields parsed from quoted records.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Mode
Load mode controlling materialization.

```yaml
Type: CsvReadMode
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Stream, InMemory

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoHeader
Treat the first record as data and generate default column names.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NormalizeQuotes
Normalize curly quote characters to straight quotes.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoSkipCommentRowsBeforeHeader
Keep comment rows while discovering the header.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoW3CFieldsHeader
Disable W3C Extended Log File Format #Fields: headers.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NullValue
Token that is materialized as null when importing rows.

```yaml
Type: String
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ParseErrorAction
How malformed records are handled. With SkipRow, each file's skipped records are written as non-terminating errors once that file has been read; capture them with -ErrorVariable. When parsing a file stops at -MaxParseErrors, that file's skipped records aren't written, only the terminating error; errors from files read before it, and rows already streamed, stay.

```yaml
Type: CsvParseErrorAction
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Throw, SkipRow

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Path to one or more CSV files. Wildcards are supported.

```yaml
Type: String[]
Parameter Sets: Path, PathCulture, PathDetect
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### -ProgressInterval
Report progress every N parsed records.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -QuoteCharacter
Character that encloses quoted fields. Defaults to the double quote.

```yaml
Type: Char
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -QuoteParsingMode
Controls whether malformed quoted fields are parsed leniently or rejected.

```yaml
Type: CsvQuoteParsingMode
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values: Lenient, Strict, None

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SchemaSampleRows
Maximum row count inspected when schema inference is enabled.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SkipCommentRows
Skip comment rows throughout the file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SkipRows
Number of parsed CSV records to skip before header discovery or data output.

```yaml
Type: Int32
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StaticColumns
Static columns appended to every imported row.

```yaml
Type: IDictionary
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TrimWhitespace
Trim whitespace around unquoted fields.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathCulture, PathDetect, LiteralPath, LiteralPathCulture, LiteralPathDetect
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -UseCulture
Use the list separator from the selected or current culture as the delimiter.

```yaml
Type: SwitchParameter
Parameter Sets: PathCulture, LiteralPathCulture
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Csv.CsvDocument`
- `System.String[]`

## OUTPUTS

- `System.Management.Automation.PSObject`
- `System.Collections.Generic.Dictionary[System.String,System.Object]`
- `System.Data.DataTable`
- `System.Data.IDataReader`
- `OfficeIMO.Csv.CsvDocument`

## RELATED LINKS

- None
