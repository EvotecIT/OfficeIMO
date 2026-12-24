namespace OfficeIMO.IWork.Internal;

internal sealed class IWorkProjectionBudget {
    private readonly IWorkLoadOptions _options;
    private int _tableCount;
    private int _imageCount;
    private int _drawableReferenceCount;
    private int _tableCatalogEntryCount;
    private int _tableDimensionEntryCount;
    private int _tableBorderEntryCount;
    private int _textItemCount;
    private int _textBoundaryCount;
    private long _textCharacterCount;
    private long _decodedImageByteCount;
    private long _projectedImageByteCount;
    private long _formulaRenderingOperations;
    private readonly HashSet<ulong> _tableModels = new();
    private long _repeatedTableBytes;

    // Each table owns its model in published files. A model that many tables share is read again for each of them.
    private const long MaximumRepeatedTableBytes = 16L * 1024 * 1024;
    private const int MinimumTableModelBytes = 16 * 1024;

    internal IWorkProjectionBudget(IWorkLoadOptions options) {
        _options = options;
    }

    internal int MaxProtobufFieldCount => _options.MaxProtobufFieldCount;

    internal int RemainingTableCatalogEntries =>
        _options.MaxTableCatalogEntries - _tableCatalogEntryCount;

    internal void AddTableCatalogEntries(int count) {
        if (count < 0 || _tableCatalogEntryCount > _options.MaxTableCatalogEntries - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTableCatalogEntries", _options.MaxTableCatalogEntries,
                message: $"iWork table catalog entries exceed the configured source-wide limit of {_options.MaxTableCatalogEntries}.");
        }
        _tableCatalogEntryCount += count;
    }

    internal int RemainingTableDimensionEntries =>
        _options.MaxTableDimensionEntries - _tableDimensionEntryCount;

    internal void AddTableDimensionEntries(int count) {
        if (count < 0 || _tableDimensionEntryCount > _options.MaxTableDimensionEntries - count)
            throw IWorkProtobuf.LimitException(nameof(IWorkLoadOptions.MaxTableDimensionEntries), _options.MaxTableDimensionEntries,
                $"iWork table dimension entries exceed the configured source-wide limit of {_options.MaxTableDimensionEntries}.");
        _tableDimensionEntryCount += count;
    }

    internal void AddTable() {
        if (_tableCount >= _options.MaxProjectedTables) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTables", _options.MaxProjectedTables,
                message: $"iWork table count exceeds the configured projection limit of {_options.MaxProjectedTables}.");
        }
        _tableCount++;
    }

    /// <summary>Records one read of a table model and returns whether an earlier table already used it.</summary>
    internal bool AddTableModelUse(IWorkArchiveRecord model) {
        if (_tableModels.Add(model.Identifier)) return false;
        AddRepeatedTableBytes(Math.Max(MinimumTableModelBytes, model.Payload.Length));
        return true;
    }

    /// <summary>Bounds the stored bytes that repeated reads of shared table models decode again.</summary>
    internal void AddRepeatedTableBytes(int count) {
        _repeatedTableBytes += count;
        if (_repeatedTableBytes > MaximumRepeatedTableBytes)
            throw new InvalidDataException("Too many iWork tables share the same table model.");
    }

    internal void AddTableBorderEntries(int count) {
        if (count < 0 || _tableBorderEntryCount > _options.MaxTableBorderEntries - count)
            throw IWorkProtobuf.LimitException(nameof(IWorkLoadOptions.MaxTableBorderEntries), _options.MaxTableBorderEntries,
                $"iWork table stroke declarations exceed the configured source-wide limit of {_options.MaxTableBorderEntries}.");
        _tableBorderEntryCount += count;
    }

    internal void AddImage() {
        if (_imageCount >= _options.MaxProjectedImages) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedImages", _options.MaxProjectedImages,
                message: $"iWork image count exceeds the configured projection limit of {_options.MaxProjectedImages}.");
        }
        _imageCount++;
    }

    internal void AddDrawableReferences(int count) {
        long maximum = Math.Min(int.MaxValue, (long)_options.MaxProjectedTables
            + _options.MaxProjectedImages + _options.MaxProjectedTextItems);
        if (count < 0 || _drawableReferenceCount > maximum - count) {
            throw IWorkProtobuf.LimitException(nameof(IWorkLoadOptions.MaxProjectedTextItems), maximum,
                $"iWork drawable references exceed the configured combined projection limit of {maximum}.");
        }
        _drawableReferenceCount += count;
    }

    internal long RemainingDecodedImageBytes =>
        _options.MaxDecodedImageBytes - _decodedImageByteCount;

    internal void AddDecodedImageBytes(long count) {
        if (count < 0 || _decodedImageByteCount > _options.MaxDecodedImageBytes - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxDecodedImageBytes", _options.MaxDecodedImageBytes,
                message: $"Decoded image data exceeds the configured image limit of {_options.MaxDecodedImageBytes} bytes.");
        }
        _decodedImageByteCount += count;
    }

    internal void AddProjectedImageBytes(long count) {
        if (count < 0 || _projectedImageByteCount > _options.MaxProjectedImageBytes - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedImageBytes", _options.MaxProjectedImageBytes,
                message: $"Projected destination image data exceeds the configured limit of {_options.MaxProjectedImageBytes} bytes.");
        }
        _projectedImageByteCount += count;
    }

    internal void AddTextItem() {
        AddTextItems(1);
    }

    internal void AddTextItems(int count) {
        if (count < 0 || _textItemCount > _options.MaxProjectedTextItems - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTextItems", _options.MaxProjectedTextItems,
                message: $"Text item count exceeds the configured projection limit of {_options.MaxProjectedTextItems}.");
        }
        _textItemCount += count;
    }

    internal void AddTextBoundaries(int count) {
        if (count < 0 || _textBoundaryCount > _options.MaxProjectedTextItems - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTextItems", _options.MaxProjectedTextItems,
                message: $"Text attribute count exceeds the configured projection limit of {_options.MaxProjectedTextItems}.");
        }
        _textBoundaryCount += count;
    }

    internal void AddTextCharacters(int count) {
        if (count < 0 || _textCharacterCount > _options.MaxProjectedTextCharacters - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTextCharacters", _options.MaxProjectedTextCharacters,
                message: $"Text character count exceeds the configured projection limit of {_options.MaxProjectedTextCharacters}.");
        }
        _textCharacterCount += count;
    }

    internal void AddFormulaRenderingOperations(long count) {
        if (count < 0
            || _formulaRenderingOperations > _options.MaxFormulaRenderingOperations - count) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxFormulaRenderingOperations", _options.MaxFormulaRenderingOperations,
                message: $"Formula rendering work exceeds the configured source-wide limit of {_options.MaxFormulaRenderingOperations} operations.");
        }
        _formulaRenderingOperations += count;
    }

    internal void AddTextContentUse(IWorkTextContent content, bool includeCharacters = false) {
        long count = content.Paragraphs.Count;
        long characterCount = 0;
        foreach (IWorkTextParagraph paragraph in content.Paragraphs) {
            count += paragraph.Style.TabStops?.Count ?? 0;
            foreach (IWorkTextRun run in paragraph.Runs) {
                count++;
                if (includeCharacters) {
                    characterCount += run.Text.Length;
                    characterCount += run.Style.FontFamily?.Length ?? 0;
                    characterCount += run.Hyperlink?.Length ?? 0;
                }
                foreach (char character in run.Text) {
                    if (character == '\n') count++;
                }
            }
            if (includeCharacters) {
                characterCount += paragraph.ListLabel?.Length ?? 0;
                characterCount += paragraph.ListFontFamily?.Length ?? 0;
            }
        }
        if (count > int.MaxValue) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTextItems", _options.MaxProjectedTextItems,
                message: $"Text item count exceeds the configured projection limit of {_options.MaxProjectedTextItems}.");
        }
        AddTextItems((int)count);
        if (includeCharacters) {
            if (characterCount > int.MaxValue) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedTextCharacters", _options.MaxProjectedTextCharacters,
                    message: $"Text character count exceeds the configured projection limit of {_options.MaxProjectedTextCharacters}.");
            }
            AddTextCharacters((int)characterCount);
        }
    }

    internal int MaxTextStyleInheritanceDepth => _options.MaxTextStyleInheritanceDepth;
}
