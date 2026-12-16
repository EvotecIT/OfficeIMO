namespace OfficeIMO.Visio {
    public sealed partial class VisioConnector {
        internal VisioPage? OwnerPage { get; set; }

        /// <summary>Removes this connector from its page.</summary>
        /// <returns><see langword="true"/> when the connector was on a page.</returns>
        public bool Remove() => OwnerPage != null && OwnerPage.ConnectorList.Remove(this);
    }
}
