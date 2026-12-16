namespace OfficeIMO.Visio {
    public partial class VisioPage {
        /// <summary>
        /// Lays out the members of a container as a grid and, by default, refits the container around them.
        /// </summary>
        /// <param name="container">Container shape whose members are laid out.</param>
        /// <param name="layoutOptions">Grid layout settings, or null for the defaults.</param>
        /// <param name="refitContainer">Whether the container is resized around its members afterwards.</param>
        /// <param name="refitOptions">Refit settings, or null for the container's own settings.</param>
        public VisioPage RelayoutContainerMembers(
            VisioShape container,
            VisioSelectionLayoutOptions? layoutOptions = null,
            bool refitContainer = true,
            VisioContainerOptions? refitOptions = null) {
            ArgumentNullException.ThrowIfNull(container);
            VisioShapeSelection members = new(this.GetContainerMembers(container), this);
            members.RelayoutAsGrid(layoutOptions);

            if (refitContainer) {
                this.RefitContainer(container, refitOptions);
            }

            return this;
        }
    }
}
