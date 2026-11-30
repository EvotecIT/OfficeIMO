using OfficeIMO.OpenXml.Internal;
using System.Xml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsAutoFilterDateGroupRange {
        internal static bool TryCreate(OfficeXmlNode item, out DateTime start, out DateTime end) {
            start = default;
            end = default;

            if (!SupportsMetadata(item) || item.Attribute("dateTimeGrouping") is not string grouping) {
                return false;
            }

            try {
                if (grouping == "year") {
                    if (!TryGetUInt16(item, "year", out int year)) {
                        return false;
                    }

                    start = new DateTime(year, 1, 1);
                    end = start.AddYears(1);
                    return true;
                }

                if (grouping == "month") {
                    if (!TryGetUInt16(item, "year", out int year) || !TryGetUInt16(item, "month", out int month)) {
                        return false;
                    }

                    start = new DateTime(year, month, 1);
                    end = start.AddMonths(1);
                    return true;
                }

                if (grouping == "day") {
                    if (!TryGetUInt16(item, "year", out int year) || !TryGetUInt16(item, "month", out int month) || !TryGetUInt16(item, "day", out int day)) {
                        return false;
                    }

                    start = new DateTime(year, month, day);
                    end = start.AddDays(1);
                    return true;
                }

                if (grouping == "hour") {
                    if (!TryGetDate(item, out DateTime date) || !TryGetUInt16(item, "hour", out int hour)) {
                        return false;
                    }

                    start = date.AddHours(hour);
                    end = start.AddHours(1);
                    return true;
                }

                if (grouping == "minute") {
                    if (!TryGetDate(item, out DateTime date) || !TryGetUInt16(item, "hour", out int hour) || !TryGetUInt16(item, "minute", out int minute)) {
                        return false;
                    }

                    start = date.AddHours(hour).AddMinutes(minute);
                    end = start.AddMinutes(1);
                    return true;
                }

                if (grouping == "second") {
                    if (!TryGetDate(item, out DateTime date)
                        || !TryGetUInt16(item, "hour", out int hour)
                        || !TryGetUInt16(item, "minute", out int minute)
                        || !TryGetUInt16(item, "second", out int second)) {
                        return false;
                    }

                    start = date.AddHours(hour).AddMinutes(minute).AddSeconds(second);
                    end = start.AddSeconds(1);
                    return true;
                }
            } catch (ArgumentOutOfRangeException) {
                return false;
            }

            return false;
        }

        private static bool SupportsMetadata(OfficeXmlNode item) {
            if (item.FirstChild.Exists) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in item.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "year":
                    case "month":
                    case "day":
                    case "hour":
                    case "minute":
                    case "second":
                    case "dateTimeGrouping":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool TryGetDate(OfficeXmlNode item, out DateTime date) {
            date = default;
            if (!TryGetUInt16(item, "year", out int year) || !TryGetUInt16(item, "month", out int month) || !TryGetUInt16(item, "day", out int day)) {
                return false;
            }

            try {
                date = new DateTime(year, month, day);
                return true;
            } catch (ArgumentOutOfRangeException) {
                return false;
            }
        }

        private static bool TryGetUInt16(OfficeXmlNode item, string name, out int value) {
            value = 0;
            if (item.Attribute(name) is not string source) return false;
            value = XmlConvert.ToUInt16(source);
            return true;
        }
    }
}
