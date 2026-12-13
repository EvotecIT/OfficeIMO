namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        /// <summary>Creates or replaces code-behind for this existing native form or report. Call Save to persist it.</summary>
        /// <remarks>The native class identity remains bound to this object. New class names must be ASCII VBA identifiers of at most 31 characters including Form_ or Report_. Designer and event properties are preserved; source is never executed or compiled. The supplied limits apply to reading the existing project and writing its replacement.</remarks>
        [PowerForge.Fluent.FluentMutator]
        internal void SetCodeBehind(string source, OfficeVbaWriteOptions? options = null, CancellationToken cancellationToken = default) {
            EnsureAttached();
            Document.SetCodeBehind(this, source, options, cancellationToken);
        }

        /// <summary>Sets 1 to 32 inert embedded actions on a label's Click event in a qualified ACE 14 form.</summary>
        public void SetClickMacro(string controlName, params AccessMacroAction[] actions) {
            EnsureAttached();
            Document.SetClickMacro(this, controlName, actions);
        }

        /// <summary>Bind an event to a decoded standalone macro in the same document without executing it.</summary>
        /// <remarks>Use SetEventBinding with null to remove the binding. Startup macros cannot be targets.</remarks>
        public void BindMacro(AccessEventKind eventKind, AccessMacro macro, string? controlName = null,
            CancellationToken cancellationToken = default) {
            EnsureAttached();
            if (macro == null) throw new ArgumentNullException(nameof(macro));
            if (macro.Document != Document) throw new ArgumentException("Choose a macro in this document.", nameof(macro));
            macro.EnsureAttached();
            if (Document.Macros.ResolveBinding(macro.Name) != macro)
                throw new NotSupportedException("Choose a unique, decoded, non-startup macro with a simple name.");
            SetEventBinding(eventKind, macro.Name, controlName, cancellationToken: cancellationToken);
        }

        /// <summary>Bind an event to a matching private procedure in this designer's existing class.</summary>
        /// <remarks>Requires the supported layout-editing subset of VBA. Checks the receiver and full declaration
        /// without compiling, rewriting or running the class. Use SetEventBinding with null to remove a binding.</remarks>
        public void BindProcedure(AccessEventKind eventKind, string? controlName = null,
            OfficeVbaWriteOptions? options = null, CancellationToken cancellationToken = default) {
            EnsureAttached();
            Document.SetEventBinding(this, eventKind, "[Event Procedure]", controlName, options, cancellationToken, verifyProcedure: true);
        }

        /// <summary>Sets or clears an inert event binding on this existing native form, report or named control.</summary>
        /// <remarks>Null or empty clears the binding. Use BindProcedure to verify a declaration. The raw [Event Procedure] marker only requires existing code-behind; expressions and macro names remain inert. Replacing Click removes its associated embedded macro. New embedded macro definitions are outside this operation.</remarks>
        public void SetEventBinding(AccessEventKind eventKind, string? expression, string? controlName = null,
            OfficeVbaWriteOptions? options = null, CancellationToken cancellationToken = default) {
            EnsureAttached(); Document.SetEventBinding(this, eventKind, expression, controlName, options, cancellationToken);
        }
    }

    /// <summary>Qualified inert form/report and control events.</summary>
    public enum AccessEventKind {
        /// <summary>Form or report Open.</summary>
        Open,
        /// <summary>Named control Click.</summary>
        Click,
        /// <summary>Form or named control AfterUpdate.</summary>
        AfterUpdate,
        /// <summary>Form or report Load.</summary>
        Load,
        /// <summary>Form or report Close.</summary>
        Close,
        /// <summary>Form or report Current.</summary>
        Current,
        /// <summary>Form or report Activate.</summary>
        Activate,
        /// <summary>Form or report Deactivate.</summary>
        Deactivate,
        /// <summary>Form or named control BeforeUpdate.</summary>
        BeforeUpdate,
        /// <summary>Named control double click.</summary>
        DoubleClick,
        /// <summary>Named control Enter.</summary>
        Enter,
        /// <summary>Named control Exit.</summary>
        Exit,
        /// <summary>Named control GotFocus.</summary>
        GotFocus,
        /// <summary>Named control LostFocus.</summary>
        LostFocus,
        /// <summary>Text box Change.</summary>
        Change,
        /// <summary>Key pressed down on a form, report or focusable control.</summary>
        KeyDown,
        /// <summary>Key released on a form, report or focusable control.</summary>
        KeyUp,
        /// <summary>Character input on a form, report or focusable control.</summary>
        KeyPress,
        /// <summary>Mouse button pressed.</summary>
        MouseDown,
        /// <summary>Mouse button released.</summary>
        MouseUp,
        /// <summary>Pointer moved over the host or control.</summary>
        MouseMove,
        /// <summary>Form or report resized.</summary>
        Resize,
        /// <summary>Form or report data error.</summary>
        Error,
        /// <summary>Form record insertion started.</summary>
        BeforeInsert,
        /// <summary>Form record deletion.</summary>
        Delete,
        /// <summary>Expanded form or report unloading.</summary>
        Unload,
        /// <summary>Expanded form record inserted.</summary>
        AfterInsert,
        /// <summary>Expanded form or report filter definition.</summary>
        Filter,
        /// <summary>Expanded form or report filter application.</summary>
        ApplyFilter,
        /// <summary>Expanded form or text box modification.</summary>
        Dirty,
        /// <summary>Expanded form or text box undo.</summary>
        Undo,
        /// <summary>Expanded report with no records.</summary>
        NoData,
        /// <summary>Expanded report page.</summary>
        Page
    }
}
