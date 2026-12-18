using OfficeIMO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class RowEditsProbe {
        private static AccessRowValues Order(byte id, int contact) => new AccessRowValues {
            ["ContactId"] = contact,
            ["Region"] = "Area " + id,
            ["Balance"] = id * 15.125m,
            ["Notes"] = string.Concat(Enumerable.Repeat("order", 1100)) + id,
            ["Payload"] = Enumerable.Repeat(id, 5100).ToArray()
        };

        internal static void SaveCopies(string inputDirectory, string outputDirectory) {
            string inputRoot = Path.GetFullPath(inputDirectory);
            string outputRoot = Path.GetFullPath(outputDirectory);
            if (Directory.Exists(outputRoot) || File.Exists(outputRoot)) {
                throw new IOException("Row edit verification requires a fresh output directory.");
            }

            Directory.CreateDirectory(outputRoot);
            var results = new List<object>();
            foreach (string file in new[] { "objects-jet4.mdb", "objects-ace12.accdb" }) {
                string input = Path.Combine(inputRoot, file);
                string output = Path.Combine(outputRoot, file);
                string inputHash = Hash(input);
                using AccessDocument document = AccessDocument.Load(input, new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadWrite });
                int insertedId = document.Profile == AccessFormatProfile.Ace12 ? 400 : 40;
                using (var scope = document.BeginUpdate()) {
                    document.Tables["A06Orders"].Columns.Add("Region", AccessDataType.ShortText, 40);
                    var indexes = document.Tables["A06Orders"].Indexes;
                    indexes.Add("ToDrop", "Region");
                    indexes.AddUnique("ByRegion", "Region");
                    indexes.Remove("ToDrop");
                    document.Tables["A06Orders"].EditRows(new[] {
                        AccessRowEdit.Update(1, Order(1, insertedId)),
                        AccessRowEdit.Insert(2, Order(2, 10))
                    });
                    document.Tables["A06Contacts"].EditRows(new[] {
                        AccessRowEdit.Update(10, new AccessRowValues { ["DisplayName"] = "UpdatedByOfficeIMO", ["RankValue"] = -17 }),
                        AccessRowEdit.Delete(20),
                        AccessRowEdit.Insert(insertedId, new AccessRowValues { ["DisplayName"] = "InsertedByOfficeIMO", ["RankValue"] = 42 })
                    });
                    scope.Commit();
                }
                document.Tables["A06Orders"].Columns["Region"].AllowZeroLength = true;
                document.Tables["A06Orders"].Columns["Region"].IsRequired = true;
                document.Save(output);

                if (Hash(input) != inputHash) {
                    throw new InvalidDataException("The row edit changed the source: " + file);
                }

                results.Add(new {
                    file,
                    profile = document.Profile.ToString(),
                    inputSha256 = inputHash,
                    outputSha256 = Hash(output)
                });
            }

            var evidence = new {
                runtime = RuntimeInformation.FrameworkDescription,
                assemblySha256 = Hash(typeof(AccessDocument).Assembly.Location),
                files = results
            };
            File.WriteAllText(Path.Combine(outputRoot, "row-edits.json"), JsonSerializer.Serialize(evidence, new JsonSerializerOptions { WriteIndented = true }));
        }

        internal static void SaveIndexedCopy(string input, string output) {
            string inputHash = Hash(input);
            using AccessDocument document = AccessDocument.Load(input, new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadWrite });
            document.Tables["LegacyItems"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Label"] = "Edited" })
            });
            document.Tables["SimpleItems"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Label"] = "Edited" })
            });
            document.Tables["A06Contacts"].EditRows(new[] {
                AccessRowEdit.Update(10, new AccessRowValues {
                    ["Label"] = "OfficeIMO updated",
                    ["Amount"] = int.MaxValue,
                    ["Tiny"] = byte.MaxValue,
                    ["Small"] = short.MinValue,
                    ["Balance"] = -123.4567m,
                    ["Occurred"] = new DateTime(2024, 2, 29, 12, 34, 56, 123),
                    ["Flag"] = true,
                    ["Token"] = Guid.Parse("01234567-89ab-cdef-0123-456789abcdef"),
                    ["SingleValue"] = -0.125f,
                    ["DoubleValue"] = 1.234567890123d
                }),
                AccessRowEdit.Update(20, new AccessRowValues {
                    ["Label"] = null,
                    ["Amount"] = null,
                    ["Flag"] = false
                })
            });
            document.Save(output);

            if (Hash(input) != inputHash) {
                throw new InvalidDataException("The indexed row edit changed the source.");
            }

            Console.WriteLine(JsonSerializer.Serialize(new {
                profile = document.Profile.ToString(),
                inputSha256 = inputHash,
                outputSha256 = Hash(output)
            }));
        }

        internal static void VerifyActiveWriterRejection(string source, string destination) {
            using AccessDocument document = AccessDocument.Load(source, new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadWrite });
            Console.WriteLine("source-loaded");
            Console.Out.Flush();
            if (Console.ReadLine() != "check-lock") {
                throw new InvalidOperationException("The DAO writer was not opened by the oracle.");
            }

            try {
                document.Tables["A06Contacts"].EditRows(new[] { AccessRowEdit.Delete(30) });
                document.Save(destination);
            } catch (IOException exception) when (!File.Exists(destination)) {
                Console.WriteLine(exception.Message);
                return;
            }

            throw new InvalidOperationException("The row edit was accepted while the source was open for writing in DAO.");
        }

        private static string Hash(string path) {
            using FileStream stream = File.OpenRead(path);
            return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
        }
    }
}
