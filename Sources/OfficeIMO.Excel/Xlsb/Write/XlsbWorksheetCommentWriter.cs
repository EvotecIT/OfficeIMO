using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using Reader = OfficeIMO.Excel.Xlsb.Read.XlsbWorksheetCommentReader;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// The legacy comments of a worksheet as the native writers accept them: one WorksheetCommentsPart, the VmlDrawingPart
    /// its LegacyDrawing element names, and nothing else related to the worksheet.
    /// </summary>
    internal sealed class XlsbWorksheetCommentModel {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private XlsbWorksheetCommentModel(ExcelPartRef commentsPart, OfficeXmlNode comments, ExcelPartRef vmlPart) {
            CommentsPart = commentsPart;
            Comments = comments;
            VmlPart = vmlPart;
        }

        internal ExcelPartRef CommentsPart { get; }

        internal OfficeXmlNode Comments { get; }

        internal ExcelPartRef VmlPart { get; }

        internal byte[] ReadVml() => VmlPart.Exists ? VmlPart.ReadAllBytes() : Array.Empty<byte>();

        /// <summary>The drawing of a worksheet that has no notes any more.</summary>
        internal static byte[] ReadDrawing(ExcelSheet sheet) {
            sheet.CommitCommentVmlChanges();
            string? id = XlsbWorksheetMarkup.Root(sheet).Child(Spreadsheet, "legacyDrawing").Attribute(OfficeXmlNamespaces.Relationships, "id");
            return ExcelPartRef.Worksheet(sheet).GetPartById(id).ReadAllBytes();
        }

        /// <summary>Reads and validates the worksheet's comments; null when the worksheet has none.</summary>
        internal static XlsbWorksheetCommentModel? Read(ExcelSheet sheet, string operation) {
            sheet.CommitCommentVmlChanges();
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(sheet);
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            var drawings = worksheet.Children(Spreadsheet, "legacyDrawing").ToList();
            ExcelPartRef commentsPart = worksheetPart.Parts.Select(pair => pair.Part)
                .FirstOrDefault(part => part.RelationshipType == XlsbCommentRelationships.Comments);
            if (commentsPart.IsNone) {
                if (drawings.Count != 0) throw new NotSupportedException($"{operation} supports a legacy VML drawing only for the comments of worksheet '{sheet.Name}'.");
                return null;
            }
            if (drawings.Count > 1) throw new NotSupportedException($"{operation} requires at most one legacy drawing on worksheet '{sheet.Name}'.");
            ExcelPartRef vmlPart = default;
            if (drawings.Count == 1) {
                OfficeXmlNode drawing = drawings[0];
                vmlPart = worksheetPart.GetPartById(drawing.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (drawing.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(drawing) || drawing.Attributes().Count != 1
                    || vmlPart.RelationshipType != XlsbCommentRelationships.VmlDrawing) {
                    throw new NotSupportedException($"{operation} found an unsupported legacy drawing on worksheet '{sheet.Name}'.");
                }
            }
            if (ExcelDocument.HasPartRelationships(commentsPart, includeHyperlinks: false)) {
                throw new NotSupportedException($"{operation} found relationships from the comments part of worksheet '{sheet.Name}'.");
            }
            OfficeXmlNode comments = commentsPart.Root;
            if (!comments.Is(Spreadsheet, "comments"))
                throw new NotSupportedException($"{operation} found an empty comments part on worksheet '{sheet.Name}'.");
            Validate(comments, sheet.Name, operation);
            return new XlsbWorksheetCommentModel(commentsPart, comments, vmlPart);
        }

        private static void Validate(OfficeXmlNode comments, string sheetName, string operation) {
            string message = $"{operation} found legacy comment content it cannot encode on worksheet '{sheetName}'";
            if (XlsbWorkbookMarkup.UnsupportedAttribute(comments, Array.Empty<string>()) != null || ExcelDocument.HasMiscellaneousPartChildren(comments) || comments.Children().ToList().Any(child => !child.Is(Spreadsheet, "authors") && !child.Is(Spreadsheet, "commentList"))
                || comments.Children(Spreadsheet, "authors").ToList().Count > 1 || comments.Children(Spreadsheet, "commentList").ToList().Count > 1) {
                throw new NotSupportedException(message + ".");
            }
            OfficeXmlNode authorList = comments.Child(Spreadsheet, "authors");
            if (authorList.HasAttributes || ExcelDocument.HasMiscellaneousPartChildren(authorList) || authorList.Children().ToList().Any(child => !child.Is(Spreadsheet, "author"))) {
                throw new NotSupportedException(message + ".");
            }
            string[] authors = ReadAuthors(comments);
            foreach (string author in authors) {
                if (author.Length < 1 || author.Length > Reader.MaximumAuthorLength) {
                    throw new NotSupportedException($"{operation} requires comment author names of 1 to {Reader.MaximumAuthorLength} characters on worksheet '{sheetName}'; '{author}' does not fit.");
                }
            }
            var cells = new HashSet<(int Row, int Column)>();
            OfficeXmlNode list = comments.Child(Spreadsheet, "commentList");
            if (ExcelDocument.HasMiscellaneousPartChildren(list)) throw new NotSupportedException(message + ".");
            foreach (OfficeXmlNode comment in list.Children()) {
                OfficeXmlNode text = comment.FirstChild;
                if (!comment.Is(Spreadsheet, "comment") || !text.Is(Spreadsheet, "text") || text.NextSibling.Exists
                    || ExcelDocument.HasMiscellaneousPartChildren(comment)
                    || XlsbWorkbookMarkup.UnsupportedAttribute(comment, new[] { "ref", "authorId", "guid", "shapeId" }) != null) {
                    throw new NotSupportedException(message + ".");
                }
                string? reference = comment.Attribute("ref");
                if (!TryParseCell(reference, out int row, out int column) || !cells.Add((row, column))) {
                    throw new NotSupportedException($"{message}: comment reference '{reference}' is not a single, unique cell.");
                }
                if ((XlsbWorkbookMarkup.ReadUInt32(comment, "authorId") ?? 0U) >= (uint)authors.Length) {
                    throw new NotSupportedException($"{message}: the comment on {reference} has no author.");
                }
                if (text.HasAttributes || ExcelDocument.HasMiscellaneousPartChildren(text) || text.Children().ToList().Any(item => !item.Is(Spreadsheet, "r") && !item.Is(Spreadsheet, "t"))
                    || (text.Child(Spreadsheet, "t").Exists && (text.FirstChild.NextSibling.Exists))
                    || text.Children(Spreadsheet, "r").ToList().Any(run => ExcelDocument.HasMiscellaneousPartChildren(run)
                        || run.Children().ToList().Any(item => !item.Is(Spreadsheet, "rPr") && !item.Is(Spreadsheet, "t")))) {
                    throw new NotSupportedException($"{message}: the comment on {reference} has text structure other than plain or formatted runs.");
                }
                if (GetText(text).Length > Reader.MaxTextLength) {
                    throw new NotSupportedException($"{message}: the comment on {reference} is longer than {Reader.MaxTextLength} characters.");
                }
            }
        }

        internal static string[] ReadAuthors(OfficeXmlNode comments) =>
            comments.Child(Spreadsheet, "authors").Children(Spreadsheet, "author").ToList().Select(author => author.InnerText).ToArray();

        internal static string GetText(OfficeXmlNode text) {
            OfficeXmlNode plain = text.Child(Spreadsheet, "t");
            if (plain.Exists) return Utilities.ExcelSanitizer.DecodeXString(plain.InnerText);
            return string.Concat(text.Children(Spreadsheet, "r").ToList().Select(run =>
                Utilities.ExcelSanitizer.DecodeXString(run.ChildText(Spreadsheet, "t") ?? string.Empty)));
        }

        internal static bool TryParseCell(string? reference, out int row, out int column) {
            row = 0;
            column = 0;
            return !string.IsNullOrWhiteSpace(reference)
                && XlsbPayloadWriter.TryParseRange(reference!, out row, out column, out int lastRow, out int lastColumn)
                && row == lastRow && column == lastColumn;
        }
    }

    /// <summary>Encodes legacy comments as a BIFF12 Comments part (MS-XLSB 2.1.7.8) with its VML drawing and BrtLegacyDrawing.</summary>
    internal static class XlsbWorksheetCommentWriter {
        internal const int BrtLegacyDrawing = 551;
        private const int BrtUid = 3072;
        // cver = 1 and the ACProductVersion Excel writes before a BrtUid (MS-XLSB 2.5.1).
        private static readonly byte[] RevisionProduct = { 0x01, 0x00, 0x00, 0x10, 0x00, 0x80 };
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            XlsbWorksheetCommentModel? model = XlsbWorksheetCommentModel.Read(context.Sheet, "Native XLSB generation");
            if (model == null) return;
            if (context.Parts == null || context.RichText == null) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add the comments part of new worksheet '{context.Sheet.Name}'; save as .xlsx to retain the comments.");
            }
            if (model.VmlPart.IsNone) {
                throw new NotSupportedException($"Native XLSB generation requires the VML drawing that displays the comments on worksheet '{context.Sheet.Name}'.");
            }
            if (ExcelDocument.HasPartRelationships(model.VmlPart, includeHyperlinks: true)) {
                throw new NotSupportedException($"Native XLSB generation cannot carry the related parts of the comment drawing on worksheet '{context.Sheet.Name}'.");
            }

            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(context.Sheet);
            AppendPart(model, context.Parts, context.RichText, context.Sheet);
            string vmlPartName = context.Parts.Names.Next("xl/drawings/vmlDrawing", ".vml");
            context.Parts.AddPart(new XlsbGeneratedPart(vmlPartName, XlsbCommentRelationships.VmlDrawingContentType, model.ReadVml()));
            string vmlId = context.Parts.AddRelationship(XlsbCommentRelationships.VmlDrawing, vmlPartName, worksheetPart.GetIdOfPart(model.VmlPart));
            using var payload = new MemoryStream();
            XlsbPayloadWriter.WriteWideString(payload, vmlId);
            records.Drawings.Add(new XlsbGeneratedRecord(BrtLegacyDrawing, payload.ToArray()));
        }

        /// <summary>Adds the notes of a loaded worksheet and returns its <paramref name="drawing"/> of other objects with their shapes.</summary>
        internal static byte[] AppendComments(XlsbWorksheetPackageParts parts, XlsbWorksheetFeatureContext context, byte[] drawing) {
            XlsbWorksheetCommentModel model = XlsbWorksheetCommentModel.Read(context.Sheet, "Native XLSB rewriting")!;
            if (context.RichText == null) throw new NotSupportedException($"Native XLSB rewriting cannot encode the comments on worksheet '{context.Sheet.Name}' without a style table.");
            if (model.VmlPart.IsNone) throw new NotSupportedException($"Native XLSB rewriting requires the VML drawing that displays the comments on worksheet '{context.Sheet.Name}'.");
            AppendPart(model, parts, context.RichText, context.Sheet);
            try {
                return ExcelSheet.AddNoteShapes(drawing, model.ReadVml(), context.Sheet.Name);
            } catch (InvalidDataException exception) {
                throw new NotSupportedException(exception.Message, exception);
            }
        }

        private static void AppendPart(XlsbWorksheetCommentModel model, XlsbWorksheetPackageParts parts, XlsbRichTextFontTable fonts, ExcelSheet sheet) {
            string name = parts.Names.Next("xl/comments", ".bin");
            parts.AddPart(new XlsbGeneratedPart(name, XlsbCommentRelationships.CommentsContentType, CreatePart(model.Comments, fonts, native: null, nativeStyles: null, sheet.Name)));
            // Keep the relationship ids of the editable model so the adopted package and the model still agree.
            parts.AddRelationship(XlsbCommentRelationships.Comments, name, ExcelPartRef.Worksheet(sheet).GetIdOfPart(model.CommentsPart));
        }

        /// <summary>
        /// Encodes COMMENTS for <paramref name="comments"/>. A comment equal to the projection of the native comment on the
        /// same cell keeps that comment's records, with only its author index updated.
        /// </summary>
        internal static byte[] CreatePart(OfficeXmlNode comments, XlsbRichTextFontTable fonts, XlsbComments? native, XlsbStylesheet? nativeStyles,
            string sheetName) {
            string[] authors = XlsbWorksheetCommentModel.ReadAuthors(comments);
            var nativeByCell = native?.Items.ToDictionary(item => (item.Row, item.Column));
            using var output = new MemoryStream();
            XlsbRecordWriter.Write(output, Reader.BrtBeginComments);
            XlsbRecordWriter.Write(output, Reader.BrtBeginCommentAuthors);
            foreach (string author in authors) {
                using var payload = new MemoryStream();
                XlsbPayloadWriter.WriteWideString(payload, author);
                XlsbRecordWriter.Write(output, Reader.BrtCommentAuthor, payload.ToArray());
            }
            XlsbRecordWriter.Write(output, Reader.BrtEndCommentAuthors);
            XlsbRecordWriter.Write(output, Reader.BrtBeginCommentList);
            foreach (OfficeXmlNode comment in comments.Child(Spreadsheet, "commentList").Children(Spreadsheet, "comment")) {
                XlsbWorksheetCommentModel.TryParseCell(comment.Attribute("ref"), out int row, out int column);
                int authorIndex = checked((int)(XlsbWorkbookMarkup.ReadUInt32(comment, "authorId") ?? 0U));
                OfficeXmlNode text = comment.Child(Spreadsheet, "text");
                XlsbComment? source = null;
                nativeByCell?.TryGetValue((row, column), out source);
                if (source != null && !comment.HasAttribute("guid")
                    && string.Equals(native!.Authors[source.AuthorIndex], authors[authorIndex], StringComparison.Ordinal)
                    && XlsbProjectionXmlComparer.SameContent(text, XlsbWorksheetCommentProjector.CreateText(source, nativeStyles))) {
                    WriteNativeComment(output, source.Records, authorIndex);
                    continue;
                }
                WriteComment(output, comment, row, column, authorIndex, text, fonts, sheetName, source);
            }
            XlsbRecordWriter.Write(output, Reader.BrtEndCommentList);
            if (native != null && native.TrailingRecords.Length != 0) output.Write(native.TrailingRecords, 0, native.TrailingRecords.Length);
            XlsbRecordWriter.Write(output, Reader.BrtEndComments);
            return output.ToArray();
        }

        private static void WriteComment(Stream output, OfficeXmlNode comment, int row, int column, int authorIndex, OfficeXmlNode text,
            XlsbRichTextFontTable fonts, string sheetName, XlsbComment? original) {
            byte[] guid = original == null ? new byte[16] : WriteOriginalIdentity(output, original.Records);
            if (original == null && XlsbThreadedCommentParts.FindRevisionId(comment) is Guid revision) {
                XlsbRecordWriter.Write(output, Reader.BrtACBegin, RevisionProduct);
                XlsbRecordWriter.Write(output, BrtUid, revision.ToByteArray());
                XlsbRecordWriter.Write(output, Reader.BrtACEnd);
            }
            using (var begin = new MemoryStream(36)) {
                XlsbPayloadWriter.WriteInt32(begin, authorIndex);
                XlsbPayloadWriter.WriteRfX(begin, row, column, row, column);
                // The GUID (MS-DTYP 2.3.4, the little-endian layout Guid.ToByteArray produces) matters only to shared workbooks.
                if (comment.Attribute("guid") is string guidText) {
                    if (!System.Guid.TryParse(guidText, out Guid parsed)) {
                        throw new NotSupportedException($"Native XLSB generation found the invalid comment GUID '{guidText}' on worksheet '{sheetName}'.");
                    }
                    guid = parsed.ToByteArray();
                }
                begin.Write(guid, 0, guid.Length);
                XlsbRecordWriter.Write(output, Reader.BrtBeginComment, begin.ToArray());
            }

            // BrtCommentText: RichStr with fRichStr = 1 and fExtStr = 0; dwSizeStrRun is 0 when no run has its own font.
            string value = XlsbWorksheetCommentModel.GetText(text);
            // Plain text (a single <t> without runs) has no formatting runs to encode.
            var sourceRuns = text.Children(Spreadsheet, "r");
            XlsbTextRun[]? runs = sourceRuns.First().IsNone
                ? null
                : fonts.CreateRuns(sourceRuns, 0, value, $"the comment text on {sheetName}!{comment.Attribute("ref")}");
            using (var payload = new MemoryStream()) {
                payload.WriteByte(0x01);
                XlsbPayloadWriter.WriteWideString(payload, value);
                XlsbPayloadWriter.WriteUInt32(payload, (uint)(runs?.Length ?? 0));
                foreach (XlsbTextRun run in runs ?? Array.Empty<XlsbTextRun>()) {
                    XlsbPayloadWriter.WriteUInt16(payload, run.Start);
                    XlsbPayloadWriter.WriteUInt16(payload, run.Font);
                }
                XlsbRecordWriter.Write(output, Reader.BrtCommentText, payload.ToArray());
            }
            XlsbRecordWriter.Write(output, Reader.BrtEndComment);
        }

        private static byte[] WriteOriginalIdentity(Stream output, byte[] records) {
            using var input = new MemoryStream(records, writable: false);
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(input)) {
                if (record.Type == Reader.BrtBeginComment) {
                    var guid = new byte[16];
                    Buffer.BlockCopy(record.Data, 20, guid, 0, guid.Length);
                    return guid;
                }
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            throw new InvalidDataException("A retained native note has no BrtBeginComment record.");
        }

        private static void WriteNativeComment(Stream output, byte[] records, int authorIndex) {
            using var input = new MemoryStream(records, writable: false);
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(input)) {
                byte[] payload = record.Data;
                if (record.Type == Reader.BrtBeginComment) {
                    payload = (byte[])payload.Clone();
                    for (int index = 0; index < 4; index++) payload[index] = (byte)(authorIndex >> (8 * index));
                }
                XlsbRecordWriter.Write(output, record.Type, payload);
            }
        }
    }
}
