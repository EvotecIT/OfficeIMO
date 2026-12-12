using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    // Save core implementation for VisioDocument.
    public partial class VisioDocument {
        /// <summary>
        /// Core save routine that writes the VSdx structure.
        /// </summary>
        /// <param name="filePath">Target path.</param>
        private void SaveInternalCore(string filePath) {
            OfficeFileCommit.WriteAllBytes(filePath, CreatePackageBytes());
        }

        /// <summary>
        /// Core save routine that writes the VSDX structure to a stream.
        /// </summary>
        /// <param name="destination">Target stream.</param>
        private void SaveInternalCore(Stream destination) {
            using MemoryStream packageStream = CreatePackageStream();
            OfficeStreamWriter.Write(destination, output => packageStream.CopyTo(output));
        }

        private byte[] CreatePackageBytes() {
            using MemoryStream packageStream = CreatePackageStream();
            return packageStream.ToArray();
        }

        private MemoryStream CreatePackageStream() {
            using VisioPackage package = CreatePackage();
            var packageStream = new MemoryStream();
            package.Save(packageStream);
            packageStream.Position = 0;
            return packageStream;
        }

        private VisioPackage CreatePackage() {
            ApplySignatureMutationPolicy();
            bool includeTheme = PackageTheme != null;
            List<VisioPage> pagesToSave = _pages.Count > 0
                ? _pages
                : IsStencil
                    ? new List<VisioPage>()
                    : new List<VisioPage> { new VisioPage("Page-1") { Id = 0 } };
            bool includeComments = pagesToSave.Any(page => page.Comments.Count > 0);
            PrepareTextFontFaceNames(pagesToSave);
            ValidatePagesForSave(pagesToSave);
            if (includeComments) {
                ValidateCommentsForSave(pagesToSave, BuildEffectivePageMastersForSave(pagesToSave));
            }


            VisioPackage package = VisioPackage.Create();
            try {
                AddImageContentTypeDefaults(package);
                WritePackage(package, includeTheme, includeComments, pagesToSave);
                return package;
            } catch {
                package.Dispose();
                throw;
            }
        }

        private static void AddImageContentTypeDefaults(VisioPackage package) {
            Add("emf", OfficeImageFormat.Emf);
            Add("png", OfficeImageFormat.Png);
            Add("jpg", OfficeImageFormat.Jpeg);
            Add("jpeg", OfficeImageFormat.Jpeg);
            Add("gif", OfficeImageFormat.Gif);
            Add("svg", OfficeImageFormat.Svg);
            Add("tif", OfficeImageFormat.Tiff);
            Add("tiff", OfficeImageFormat.Tiff);

            void Add(string extension, OfficeImageFormat format) => package.AddDefaultContentType(extension, OfficeImageInfo.GetMimeType(format));
        }

        private void WritePackage(
            VisioPackage package,
            bool includeTheme,
            bool includeComments,
            List<VisioPage> pagesToSave) {
            VisioPackagePart documentPart = package.CreatePart("/visio/document.xml",
                VisioPackageFormat.GetContentType(_packageType));
            // Package-relative targets let independent readers locate the document stream directly.
            package.CreateRelationship(null, DocumentRelationshipType, "visio/document.xml", "rId1");

                // An empty property is left out, as a package without it reads back the same.
                package.WriteCoreProperties(string.IsNullOrEmpty(Properties.Title) ? null : Properties.Title,
                    string.IsNullOrEmpty(Properties.Author) ? null : Properties.Author);

                VisioPackagePart appPart = package.CreatePart("/docProps/app.xml", OfficeOpcContentTypes.ExtendedProperties);
                package.CreateRelationship(null, OfficeOpcRelationshipTypes.ExtendedProperties, appPart.Name, "rId3");

                VisioPackagePart customPart = package.CreatePart("/docProps/custom.xml", OfficeOpcContentTypes.CustomProperties);
                package.CreateRelationship(null, OfficeOpcRelationshipTypes.CustomProperties, customPart.Name, "rId4");

                VisioPackagePart pagesPart = package.CreatePart("/visio/pages/pages.xml", PagesContentType);
                documentPart.CreateRelationship(PagesRelationshipType, "pages/pages.xml", "rId1");

                VisioPackagePart windowsPart = package.CreatePart("/visio/windows.xml", WindowsContentType);
                documentPart.CreateRelationship(WindowsRelationshipType, "windows.xml", "rId2");

                int nextDocumentRelationshipId = 3;
                if (_vbaProjectBytes != null && _vbaProjectBytes.Length > 0) {
                    if (!VisioPackageFormat.IsMacroEnabled(_packageType)) {
                        throw new InvalidOperationException(
                            "A preserved VBA project requires a macro-enabled Visio package type.");
                    }
                    WriteVbaSubtree(package);
                    documentPart.CreateRelationship(VbaProjectRelationshipType,
                        OfficeOpcPartNames.GetRelativeTarget(documentPart.Name, _vbaProjectPartName),
                        $"rId{nextDocumentRelationshipId++}");
                }
                VisioPackagePart? themePart = null;
                if (includeTheme) {
                    themePart = package.CreatePart("/visio/theme/theme1.xml", ThemeContentType);
                    documentPart.CreateRelationship(ThemeRelationshipType, "theme/theme1.xml", $"rId{nextDocumentRelationshipId++}");
                }

                VisioPackagePart? commentsPart = null;
                if (includeComments) {
                    commentsPart = package.CreatePart("/visio/comments.xml", CommentsContentType);
                    documentPart.CreateRelationship(CommentsRelationshipType, "comments.xml", $"rId{nextDocumentRelationshipId++}");
                }

                List<(VisioPage Page, VisioPackagePart Part, string RelationshipId)> pageParts = new();
                for (int i = 0; i < pagesToSave.Count; i++) {
                    VisioPage currentPage = pagesToSave[i];
                    VisioPackagePart pagePart = package.CreatePart($"/visio/pages/page{i + 1}.xml", PageContentType);
                    string relationshipId = pagesPart.CreateRelationship(PageRelationshipType, $"page{i + 1}.xml", $"rId{i + 1}");
                    pageParts.Add((currentPage, pagePart, relationshipId));
                }

                XmlWriterSettings settings = new() {
                    Encoding = new UTF8Encoding(false),
                    CloseOutput = true,
                    Indent = false,
                };
                const string ns = VisioNamespace;

                if (themePart != null && PackageTheme != null) {
                    if (PackageTheme.TemplateXml != null) {
                        XDocument themeXml = new(PackageTheme.TemplateXml);
                        if (themeXml.Root != null) {
                            themeXml.Root.SetAttributeValue("name", PackageTheme.Name);
                        }

                        using Stream s = themePart.OpenWrite();
                        using StreamWriter sw = new(s, new UTF8Encoding(false));
                        sw.Write(themeXml.Declaration + Environment.NewLine + themeXml.ToString(SaveOptions.DisableFormatting));
                    } else {
                        using (XmlWriter writer = XmlWriter.Create(themePart.OpenWrite(), settings)) {
                            writer.WriteStartDocument();
                            writer.WriteStartElement("a", "theme", "http://schemas.openxmlformats.org/drawingml/2006/main");
                            if (!string.IsNullOrEmpty(PackageTheme.Name)) {
                                writer.WriteAttributeString("name", PackageTheme.Name);
                            }
                            writer.WriteEndElement();
                            writer.WriteEndDocument();
                        }
                    }
                }

                // Complete document XML after shape parts assign their native identities.
                XDocument documentXml = CreateVisioDocumentXml(
                    _requestRecalcOnOpen,
                    PreservedDocumentAttributes,
                    PreservedDocumentElements,
                    PreservedDocumentSettingsAttributes,
                    PreservedDocumentSettingsElements,
                    PreservedColorsAttributes,
                    PreservedColorsElements,
                    PreservedFaceNamesAttributes,
                    PreservedFaceNamesElements,
                    PreservedStyleSheetsAttributes,
                    PreservedStyleSheetsElements,
                    PreservedGeneratedStyleSheets,
                    PreservedAdditionalStyleSheets);

                WritePackageMetadata(appPart, customPart, windowsPart, pagesToSave);

                Dictionary<VisioPage, Dictionary<string, VisioMaster>> effectivePageMasters = new();
                List<VisioMaster> masterCandidates = new();
                if (IsStencil || IsTemplate) masterCandidates.AddRange(_registeredMasters);
                foreach (VisioPage page in pagesToSave) {
                    Dictionary<string, VisioMaster> pageMasters = BuildEffectiveShapeMasterMap(page);
                    effectivePageMasters[page] = pageMasters;
                    AddMastersInShapeOrder(page.Shapes, pageMasters, masterCandidates);

                    foreach (VisioConnector connector in page.Connectors) {
                        VisioMaster? master = ResolveEffectiveMaster(connector);
                        if (master != null) masterCandidates.Add(master);
                    }
                }

                List<PackageMasterEntry> masters = CreatePackageMasterEntries(masterCandidates);

                VisioPackagePart? mastersPart = null;
                if (masters.Count > 0) {
                    mastersPart = package.CreatePart("/visio/masters/masters.xml", "application/vnd.ms-visio.masters+xml");
                    documentPart.CreateRelationship(MastersRelationshipType, "masters/masters.xml", $"rId{nextDocumentRelationshipId++}");

                    for (int i = 0; i < masters.Count; i++) {
                        PackageMasterEntry entry = masters[i];
                        VisioMaster master = entry.Master;
                        VisioPackagePart masterPart = package.CreatePart($"/visio/masters/master{entry.PartNumber}.xml", "application/vnd.ms-visio.master+xml");
                        mastersPart.CreateRelationship(MasterRelationshipType, $"master{entry.PartNumber}.xml", $"rId{entry.PartNumber}");
                        foreach ((_, VisioPackagePart part, _) in pageParts) {
                            part.CreateRelationship(MasterRelationshipType, $"../masters/master{entry.PartNumber}.xml", $"rId{entry.PartNumber}");
                        }

                        var foreignResources = master.ForeignResources.Concat(ShapeForeignResources(new[] { master.Shape })).ToList();
                        if ((foreignResources.Count > 0 && master.LoadedModelShapeXml == null) ||
                            (master.RawMasterContentXml == null && RequiresCompleteMasterShape(master.Shape))) {
                            WriteModeledMasterContent(masterPart, master, ns, settings);
                            WriteForeignResources(masterPart, foreignResources);
                            continue;
                        }
                        if (master.RawMasterContentXml != null) {
                            WriteLoadedMasterContent(masterPart, master);
                            WriteRawMasterRelationships(package, masterPart, master, entry.PartNumber);
                            WriteForeignResources(masterPart, foreignResources);
                            continue;
                        }

                        WriteSimpleMasterContent(masterPart, master, ns, settings);
                    }

                    // Write masters list (masters.xml)
                    using (XmlWriter writer = XmlWriter.Create(mastersPart.OpenWrite(), settings)) {
                        writer.WriteStartDocument();
                        writer.WriteStartElement("Masters", ns);
                        writer.WriteAttributeString("xmlns", "r", null, "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        VisioMaster mastersRootMetadataSource = GetMastersRootMetadataSource(masters);
                        WritePreservedAttributes(writer, mastersRootMetadataSource.PreservedMastersRootAttributes);
                        WritePreservedElements(writer, mastersRootMetadataSource.PreservedMastersRootElements);
                        for (int i = 0; i < masters.Count; i++) {
                            PackageMasterEntry entry = masters[i];
                            VisioMaster m = entry.Master;
                            TryGetBuiltinMasterDefinition(m.NameU, out var masterDefinition);
                            writer.WriteStartElement("Master", ns);
                            WriteMasterCatalogAttributes(writer, m, entry.PackageId, masterDefinition);
                            WriteMasterPageSheet(writer, ns, m, masterDefinition);
                            WritePreservedElements(writer, m.PreservedMasterElements);
                            writer.WriteStartElement("Rel", ns);
                            writer.WriteAttributeString("r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", $"rId{entry.PartNumber}");
                            writer.WriteEndElement();
                            writer.WriteEndElement();
                        }
                        writer.WriteEndElement();
                        writer.WriteEndDocument();
                    }
                }

                if (commentsPart != null) {
                    WriteCommentsPart(commentsPart, pagesToSave, effectivePageMasters);
                }

                using (XmlWriter writer = XmlWriter.Create(pagesPart.OpenWrite(), settings)) {
                    writer.WriteStartDocument();
                    writer.WriteStartElement("Pages", ns);
                    writer.WriteAttributeString("xmlns", "r", null, "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                    writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    for (int i = 0; i < pageParts.Count; i++) {
                        (VisioPage page, _, string relationshipId) = pageParts[i];
                        writer.WriteStartElement("Page", ns);
                        writer.WriteAttributeString("ID", XmlConvert.ToString(page.Id));
                        writer.WriteAttributeString("Name", page.Name);
                        writer.WriteAttributeString("NameU", page.NameU ?? page.Name);
                        if (page.IsBackground) {
                            writer.WriteAttributeString("Background", "1");
                        }

                        int? backgroundPageId = page.BackgroundPage?.Id ?? page.BackgroundPageId;
                        if (backgroundPageId.HasValue) {
                            writer.WriteAttributeString("BackPage", XmlConvert.ToString(backgroundPageId.Value));
                        }

                        double viewScale = page.ViewScale;
                        if (double.IsNaN(viewScale) || double.IsInfinity(viewScale) || viewScale <= 0) {
                            viewScale = 1;
                        }
                        writer.WriteAttributeString("ViewScale", OfficeIMO.Core.Internal.OfficeRoundTripText.FormatXmlDouble(viewScale));
                        writer.WriteAttributeString("ViewCenterX", OfficeIMO.Core.Internal.OfficeRoundTripText.FormatXmlDouble(page.ViewCenterX));
                        writer.WriteAttributeString("ViewCenterY", OfficeIMO.Core.Internal.OfficeRoundTripText.FormatXmlDouble(page.ViewCenterY));
                        foreach (XAttribute preservedAttribute in page.PreservedPageAttributes) {
                            writer.WriteAttributeString(
                                preservedAttribute.Name.LocalName,
                                preservedAttribute.Name.NamespaceName.Length == 0 ? null : preservedAttribute.Name.NamespaceName,
                                preservedAttribute.Value);
                        }

                        WritePageSheet(writer, ns, page);
                        writer.WriteStartElement("Rel", ns);
                        writer.WriteAttributeString("r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", relationshipId);
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                    writer.WriteEndDocument();
                }

                foreach ((VisioPage page, VisioPackagePart pagePart, _) in pageParts) {
                    using (XmlWriter writer = XmlWriter.Create(pagePart.OpenWrite(), settings)) {
                        Dictionary<string, VisioMaster> pageMasters = effectivePageMasters[page];
                        Dictionary<string, string> persistedIds = BuildPersistedIdMap(page, pageMasters);
                        writer.WriteStartDocument();
                        writer.WriteStartElement("PageContents", ns);
                        writer.WriteAttributeString("xmlns", "r", null, "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        writer.WriteAttributeString("xml", "space", null, "preserve");
                        WritePreservedAttributes(writer, page.PreservedPageContentAttributes);
                        WritePreservedElements(writer, page.PreservedPageContentElements);
                        Dictionary<string, int> layerIndexes = BuildLayerIndexMap(page, out _);
                        bool writeShapesContainer = page.Shapes.Count > 0 ||
                                                    page.Connectors.Count > 0 ||
                                                    page.PreservedShapesContainerAttributes.Count > 0 ||
                                                    page.PreservedShapesContainerElements.Count > 0 ||
                                                    page.PreservedShapesChildren.Count > 0;
                        if (writeShapesContainer) {
                            writer.WriteStartElement("Shapes", ns);
                            WritePreservedAttributes(writer, page.PreservedShapesContainerAttributes);
                            HashSet<VisioShape> emittedShapes = new();
                            HashSet<VisioConnector> emittedConnectors = new();
                            List<VisioShape> currentShapes = page.Shapes.ToList();
                            List<VisioConnector> currentConnectors = page.Connectors.ToList();
                            int nextShapeIndex = 0;
                            int nextConnectorIndex = 0;
                            if (page.PreservedShapesChildren.Count > 0) {
                                foreach (VisioPage.PreservedShapeChildEntry entry in page.PreservedShapesChildren) {
                                    if (entry.RawElement != null) {
                                        entry.RawElement.WriteTo(writer);
                                        continue;
                                    }

                                    if (entry.Shape != null &&
                                        TryGetNextUnemittedShape(currentShapes, emittedShapes, ref nextShapeIndex, out VisioShape? shapeToEmit) &&
                                        shapeToEmit != null) {
                                        WriteShapeElement(writer, ns, shapeToEmit, persistedIds, pageMasters, masters, layerIndexes);
                                        emittedShapes.Add(shapeToEmit);
                                        continue;
                                    }

                                    if (entry.Connector != null &&
                                        TryGetNextUnemittedConnector(currentConnectors, emittedConnectors, ref nextConnectorIndex, out VisioConnector? connectorToEmit) &&
                                        connectorToEmit != null) {
                                        WriteConnectorShapeElement(writer, ns, connectorToEmit, persistedIds, masters, layerIndexes);
                                        emittedConnectors.Add(connectorToEmit);
                                    }
                                }
                            } else {
                                WritePreservedElements(writer, page.PreservedShapesContainerElements);
                            }

                            foreach (VisioShape shape in page.Shapes) {
                                if (emittedShapes.Add(shape)) {
                                    WriteShapeElement(writer, ns, shape, persistedIds, pageMasters, masters, layerIndexes);
                                }
                            }

                            foreach (VisioConnector connector in page.Connectors) {
                                if (emittedConnectors.Add(connector)) {
                                    WriteConnectorShapeElement(writer, ns, connector, persistedIds, masters, layerIndexes);
                                }
                            }

                            writer.WriteEndElement(); // Shapes

                        }

                        bool writeConnectsContainer = page.Connectors.Count > 0 ||
                                                      page.PreservedConnectsAttributes.Count > 0 ||
                                                      page.PreservedConnectsElements.Count > 0 ||
                                                      page.PreservedConnectRows.Count > 0;
                        if (writeConnectsContainer) {
                            writer.WriteStartElement("Connects", ns);
                            WritePreservedAttributes(writer, page.PreservedConnectsAttributes);
                            HashSet<(VisioConnector Connector, VisioConnectorEndpointScope Endpoint)> emittedConnectRows = new();
                            if (page.PreservedConnectChildren.Count > 0) {
                                foreach (VisioPage.PreservedConnectChildEntry entry in page.PreservedConnectChildren) {
                                    if (entry.RawElement != null) {
                                        entry.RawElement.WriteTo(writer);
                                        continue;
                                    }

                                    if (entry.Connector == null ||
                                        !page.Connectors.Contains(entry.Connector) ||
                                        entry.EndpointScope is not VisioConnectorEndpointScope.Start and not VisioConnectorEndpointScope.End) {
                                        continue;
                                    }

                                    WriteConnectElement(writer, ns, persistedIds, entry.Connector, entry.EndpointScope.Value);
                                    emittedConnectRows.Add((entry.Connector, entry.EndpointScope.Value));
                                }
                            } else if (page.PreservedConnectRows.Count > 0) {
                                WritePreservedElements(writer, page.PreservedConnectsElements);
                                foreach (VisioPage.PreservedConnectRowEntry entry in page.PreservedConnectRows) {
                                    if (entry.RawElement != null) {
                                        entry.RawElement.WriteTo(writer);
                                        continue;
                                    }

                                    if (entry.Connector == null ||
                                        !page.Connectors.Contains(entry.Connector) ||
                                        entry.EndpointScope is not VisioConnectorEndpointScope.Start and not VisioConnectorEndpointScope.End) {
                                        continue;
                                    }

                                    WriteConnectElement(writer, ns, persistedIds, entry.Connector, entry.EndpointScope.Value);
                                    emittedConnectRows.Add((entry.Connector, entry.EndpointScope.Value));
                                }
                            } else {
                                WritePreservedElements(writer, page.PreservedConnectsElements);
                            }

                            foreach (VisioConnector connector in page.Connectors) {
                                if (!emittedConnectRows.Contains((connector, VisioConnectorEndpointScope.Start))) {
                                    WriteConnectElement(writer, ns, persistedIds, connector, VisioConnectorEndpointScope.Start);
                                }

                                if (!emittedConnectRows.Contains((connector, VisioConnectorEndpointScope.End))) {
                                    WriteConnectElement(writer, ns, persistedIds, connector, VisioConnectorEndpointScope.End);
                                }
                            }
                            writer.WriteEndElement(); // Connects
                        }

                        writer.WriteEndElement(); // PageContents
                        writer.WriteEndDocument();
                    }
                    WriteForeignResources(pagePart, page.ForeignResources.Concat(ShapeForeignResources(page.Shapes)).Concat(page.Connectors.SelectMany(connector => connector.ForeignResources)));
                }
                CollectNativeCellMetadata(documentXml, package, pageParts, masters, pagesPart, mastersPart);
                WriteNativeFontNames(documentXml, package, pageParts, masters, pagesPart, mastersPart);
                using (Stream stream = documentPart.OpenWrite())
                using (StreamWriter writer = new(stream, new UTF8Encoding(false)))
                    writer.Write(documentXml.Declaration + Environment.NewLine + documentXml.ToString(SaveOptions.DisableFormatting));
        }

        private void WriteVbaSubtree(VisioPackage package) {
            IEnumerable<PreservedVbaPart> sourceParts =
                _preservedVbaParts.Count > 0
                    ? _preservedVbaParts.Values
                    : new[] {
                        new PreservedVbaPart(_vbaProjectPartName,
                            string.IsNullOrWhiteSpace(_vbaProjectContentType)
                                ? VbaProjectContentType
                                : _vbaProjectContentType!,
                            _vbaProjectBytes!,
                            Array.Empty<PreservedVbaRelationship>())
                    };
            PreservedVbaPart[] parts = sourceParts.ToArray();
            foreach (PreservedVbaPart source in parts) {
                if (package.PartExists(source.Name)) {
                    throw new InvalidOperationException(
                        $"The preserved VBA subtree conflicts with generated package part '{source.Name}'.");
                }
                VisioPackagePart target = package.CreatePart(source.Name,
                    source.ContentType);
                using Stream stream = target.OpenWrite();
                stream.Write(source.Data, 0, source.Data.Length);
            }
            foreach (PreservedVbaPart source in parts) {
                VisioPackagePart target = package.GetPart(source.Name);
                foreach (PreservedVbaRelationship relationship in
                         source.Relationships) {
                    target.CreateRelationship(relationship.Type, relationship.Target,
                        relationship.Id, relationship.IsExternal);
                }
            }
        }

    }
}
