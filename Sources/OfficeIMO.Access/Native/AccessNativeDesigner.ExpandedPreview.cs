namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // Desktop ACE stores expanded properties on the templates as well as the controls.
        // Qualify these records only for display. Compact editing has different storage rules.
        private static bool IsExpandedPreviewForm(AccessDesigner host, AccessDesignerNode root) {
            if (root.ExtendedCompact || host.HasPendingDelta || host.Streams.Count != 3 ||
                !host.Streams.Any(s => s.Path == host.StoragePath + "TypeInfo" && s.Payload.Length == 0) ||
                !host.Streams.Any(s => s.Path == host.StoragePath + "Blob" && s.Payload.Length > 0) ||
                root.DescendantsAndSelf().Any(n => n.EventBindings.Count != 0) ||
                host.DefaultView != AccessFormView.Single)
                return false;

            var detail = DesktopSections(root).Single();
            return MatchesPreviewProperties(root, (20,314), (28,373), (48,147), (61,309), (66,318), (98,42),
                       (99,150), (101,161), (103,158), (106,129), (107,12), (160,319), (206,364), (208,376),
                       (220,156), (221,17), (231,160), (305,452), (400,583)) &&
                MatchesPreviewProperties(root.Children[0], (50,29), (56,243), (100,35), (157,8), (158,204), (222,34)) &&
                MatchesPreviewProperties(root.Children[1], (17,358), (60,243), (61,11), (98,150), (103,52),
                    (105,35), (157,8), (159,204), (232,34), (259,446)) &&
                MatchesPreviewProperties(root.Children[2], (58,243), (59,11), (101,150), (106,52), (108,35),
                    (158,8), (160,204), (234,34)) &&
                MatchesPreviewProperties(detail, (96,44), (223,20), (231,376));
        }

        private static bool MatchesPreviewProperties(AccessDesignerNode node, params (uint, ushort)[] expected) =>
            node.Properties.Select(p => (p.NativeId, p.NativeCode)).SequenceEqual(expected);

        private static uint ExpandedPreviewGeometryId(AccessDesignerNode control) {
            bool supported = control.NativeKind switch {
                100 => MatchesPreviewProperties(control, (53,159), (96,54), (97,141), (98,150), (99,44),
                    (220,20), (221,17), (234,376)),
                109 => MatchesPreviewProperties(control, (55,159), (70,379), (96,54), (97,141), (98,150),
                    (99,44), (220,20), (221,27), (250,376), (299,0)),
                111 => MatchesPreviewProperties(control, (53,159), (68,379), (99,54), (100,141), (101,150),
                    (102,44), (110,261), (188,346), (190,376), (220,20), (221,27), (222,93), (223,91), (306,0)),
                _ => false
            };
            if (!supported || control.Children.Count != 0 || string.IsNullOrEmpty(control.Name))
                throw new NotSupportedException("Unrecognized desktop ACE control.");
            if (control.NativeKind != 100) {
                var tail = control.Properties.Last();
                if (tail.NativeType != 3 || tail.NativeDefaultWidth != 4 || tail.Payload.Length != 4 ||
                    tail.Payload.GetBytes().Any(b => b != 0xff))
                    throw new NotSupportedException("Unrecognized desktop ACE field metadata.");
            }
            return control.NativeKind == 111 ? 99U : 96U;
        }
    }
}
