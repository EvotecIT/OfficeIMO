using System.Collections.ObjectModel;

namespace OfficeIMO.Core.Internal {
    /// <summary>A list on an options object that refuses changes once the options are in use.</summary>
    internal sealed class OfficeOptionList<T> : Collection<T> where T : class {
        private readonly Func<bool> _isReadOnly;
        private readonly string _readOnlyMessage;

        public OfficeOptionList(Func<bool> isReadOnly, string readOnlyMessage, IEnumerable<T>? items = null) {
            _isReadOnly = isReadOnly;
            _readOnlyMessage = readOnlyMessage;
            if (items != null) {
                foreach (T item in items) Items.Add(item);
            }
        }

        protected override void InsertItem(int index, T item) {
            CheckWritable();
            if (item is null) throw new ArgumentNullException(nameof(item));
            base.InsertItem(index, item);
        }

        protected override void SetItem(int index, T item) {
            CheckWritable();
            if (item is null) throw new ArgumentNullException(nameof(item));
            base.SetItem(index, item);
        }

        protected override void RemoveItem(int index) {
            CheckWritable();
            base.RemoveItem(index);
        }

        protected override void ClearItems() {
            CheckWritable();
            base.ClearItems();
        }

        private void CheckWritable() {
            if (_isReadOnly()) throw new InvalidOperationException(_readOnlyMessage);
        }
    }
}
