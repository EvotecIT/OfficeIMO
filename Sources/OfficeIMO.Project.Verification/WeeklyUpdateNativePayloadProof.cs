using System.Buffers.Binary;
using System.Text.Json;
using OfficeIMO.Core.Internal;
using OfficeIMO.Project;

/// <summary>Compares every compound payload with the source plus independently produced cache values.</summary>
internal static class WeeklyUpdateNativePayloadProof {
    private static readonly ProjectNativeProfile Profile = ProjectNativeProfile.Mpp14;

    internal static int Run(string nativeBefore, string producerAfter, string officeimoAfter) {
        var source = ReadMpp14(nativeBefore);
        var producer = ReadMpp14(producerAfter);
        var output = ReadMpp14(officeimoAfter);
        var sourceProperties = ProjectNativeProperties.Read(source.Streams[Profile.Properties], default);
        var producerProperties = ProjectNativeProperties.Read(producer.Streams[Profile.Properties], default);
        var expectedChanges = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        int scalarSlots = 0;

        var dependencies = TablePair("Cons", 0x18);
        var sourceLink = dependencies.Before.Records.Single();
        int linkUid = RequiredInteger(sourceLink, 0x0e400000);
        int targetUid = RequiredInteger(sourceLink, 0x0e400005);
        PatchRow("Cons", dependencies, 0x0e400000, linkUid, 0x0e400009);

        var tasks = TablePair("Task", 0x14);
        PatchRow("Task", tasks, 0x0b400056, 0, 0x0b40001d, 0x0b40001f, 0x0b400024, 0x0b400026, 0x0b400028);
        PatchRow("Task", tasks, 0x0b400056, targetUid,
            0x0b400023, 0x0b400024, 0x0b400025, 0x0b400026, 0x0b400027, 0x0b400028, 0x0b400183, 0x0b4004e7);

        var assignments = TablePair("Assn", 0x17);
        var placeholder = assignments.Before.Records.Single(record => record.Integer(0x0f400001) == targetUid && record.Integer(0x0f400002) == -65535);
        PatchRow("Assn", assignments, 0x0f400000, RequiredInteger(placeholder, 0x0f400000),
            0x0f400014, 0x0f400015, 0x0f400018, 0x0f400108);

        const uint finishProperty = 0x02400003;
        var properties = source.Streams[Profile.Properties];
        var producerFinish = producerProperties[finishProperty].Copy();
        if (sourceProperties[finishProperty].Length != 4 || producerFinish.Length != 4)
            throw new InvalidDataException("A native project-finish property must contain one four-byte date.");
        Patch(Profile.Properties, FindPropertyValueOffset(properties, finishProperty), producerFinish, finishProperty);

        if (output.Streams.Count != source.Streams.Count)
            throw new InvalidDataException("The update changed the compound stream inventory.");
        foreach (var stream in source.Streams) {
            byte[] expected = expectedChanges.TryGetValue(stream.Key, out var changed) ? changed : stream.Value;
            if (!output.Streams.TryGetValue(stream.Key, out var actual) || !actual.AsSpan().SequenceEqual(expected))
                throw new InvalidDataException("The updated compound payload differs from the native source and producer reference: " + stream.Key);
        }

        int payloadBytes = 0;
        foreach (var stream in expectedChanges) {
            byte[] original = source.Streams[stream.Key];
            for (int i = 0; i < original.Length; i++)
                if (original[i] != stream.Value[i]) payloadBytes++;
        }
        Console.WriteLine(JsonSerializer.Serialize(new {
            scalarSlots,
            streams = source.Streams.Count,
            changedStreams = expectedChanges.Keys.OrderBy(path => path, StringComparer.Ordinal),
            changedPayloadBytes = payloadBytes
        }));
        return 0;

        (ProjectNativeTable Before, ProjectNativeTable After) TablePair(string name, uint id) =>
            (ReadTable(source, sourceProperties, name, id), ReadTable(producer, producerProperties, name, id));

        void PatchRow(string name, (ProjectNativeTable Before, ProjectNativeTable After) tables, uint uidField, int uid, params uint[] slots) {
            var before = tables.Before.Records.Single(record => record.Integer(uidField) == uid);
            var after = tables.After.Records.Single(record => record.Integer(uidField) == uid);
            string prefix = Profile.DataRoot + "/TBknd" + name + "/";
            foreach (uint slot in slots) {
                var field = tables.Before.Fields[slot];
                byte[]? revised = after.Value(slot)?.Copy();
                if (field.Source != 10 || before.Value(slot)?.Length != field.Size || revised?.Length != field.Size)
                    throw new InvalidDataException("Both native producer files must contain the fixed value " + slot.ToString("X8"));
                string suffix = field.Secondary ? "Fixed2" : "Fixed";
                int stride = field.Secondary ? tables.Before.SecondaryMetadataWidth : tables.Before.MetadataWidth;
                int metadataOffset = checked(16 + before.MetadataIndex * stride + 4);
                int rowOffset = BinaryPrimitives.ReadInt32LittleEndian(source.Streams[prefix + suffix + "Meta"].AsSpan(metadataOffset));
                Patch(prefix + suffix + "Data", checked(rowOffset + field.Offset), revised!, slot);
            }
        }

        void Patch(string stream, int offset, byte[] bytes, uint slot) {
            if (!expectedChanges.TryGetValue(stream, out var expected))
                expectedChanges.Add(stream, expected = (byte[])source.Streams[stream].Clone());
            var value = expected.AsSpan(offset, bytes.Length);
            if (value.SequenceEqual(bytes))
                throw new InvalidDataException("The Project producer reference did not change slot " + slot.ToString("X8"));
            bytes.AsSpan().CopyTo(value);
            scalarSlots++;
        }
    }

    private static OfficeCompoundFile ReadMpp14(string path) {
        byte[] bytes = File.ReadAllBytes(path);
        if (!OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error) || file == null)
            throw new InvalidDataException("Cannot read the compound project at " + path + ". " + error);
        if (new ProjectNativeInfo(null, file) is not { IsTemplate: false, Generation: "MPP14" })
            throw new InvalidDataException("An MPP14 project is required at " + path);
        return file;
    }

    private static ProjectNativeTable ReadTable(OfficeCompoundFile file, Dictionary<uint, ProjectNativeValue> properties, string name, uint id) =>
        new ProjectNativeTable(file, "TBknd" + name, properties[0x03000000 | id],
            properties.TryGetValue(0x00020000 | id, out var mapping) ? mapping : null, 1000, default, Profile);

    private static int RequiredInteger(ProjectNativeRecord record, uint id) =>
        record.Integer(id) ?? throw new InvalidDataException("A native record is missing field " + id.ToString("X8"));

    private static int FindPropertyValueOffset(byte[] stream, uint id) {
        // The property reader has already validated each envelope and entry.
        int count = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(12));
        int offset = 16;
        while (count-- > 0) {
            int length = BinaryPrimitives.ReadInt32LittleEndian(stream.AsSpan(offset));
            if (BinaryPrimitives.ReadUInt32LittleEndian(stream.AsSpan(offset + 4)) == id) return offset + 12;
            offset += 12 + length + (length & 1);
        }
        throw new InvalidDataException("A source project is missing property " + id.ToString("X8"));
    }
}
