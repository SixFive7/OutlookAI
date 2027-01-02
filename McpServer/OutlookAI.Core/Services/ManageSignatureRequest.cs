// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>One in-place text edit: every occurrence of <see cref="Find"/> becomes <see cref="Replace"/>, in every rendition that has it.</summary>
    public sealed class SignatureTextEdit
    {
        /// <summary>The visible text to find, exactly as it reads (not as the file spells it).</summary>
        public string Find { get; set; } = string.Empty;

        /// <summary>The text to put in its place (empty removes it).</summary>
        public string Replace { get; set; } = string.Empty;
    }

    /// <summary>One change to the signature's picture folder (<see cref="SignaturePictureFolder"/>).</summary>
    public sealed class SignaturePictureChange
    {
        /// <summary>The file name in the picture folder, e.g. <c>image001.png</c> or <c>logo.png</c>.</summary>
        public string File { get; set; } = string.Empty;

        /// <summary>An absolute path to copy in: adds the file, or replaces it when it exists. Null with <see cref="Remove"/>.</summary>
        public string? Path { get; set; }

        /// <summary>True to delete the file from the picture folder.</summary>
        public bool Remove { get; set; }
    }

    /// <summary>What manage_signature is asked to do.</summary>
    public sealed class ManageSignatureRequest
    {
        /// <summary>"create" | "update" | "delete" | "set_default" | "clear_default" (case-insensitive).</summary>
        public string Action { get; set; } = string.Empty;

        /// <summary>Signature name (file base name, what Outlook's pickers show). For clear_default: the default being cleared.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>
        /// The plain-text rendition. Create: written, or made from another one when left out. Update: the new .txt,
        /// sent with every other rendition the signature has.
        /// </summary>
        public string? BodyText { get; set; }

        /// <summary>
        /// The HTML rendition, a fragment or a whole document. Create: written, or made from the plain text when left
        /// out. Update: the new .htm, sent with every other rendition the signature has.
        /// </summary>
        public string? BodyHtml { get; set; }

        /// <summary>
        /// The RTF rendition, with <c>[[picture:N]]</c> and <c>[[picture-file:...]]</c> for pictures. Create: written,
        /// or made from another one when left out. Update: the new .rtf, sent with every other rendition the signature
        /// has.
        /// </summary>
        public string? BodyRtf { get; set; }

        /// <summary>In-place text edits applied to every rendition (update only).</summary>
        public IReadOnlyList<SignatureTextEdit>? Replace { get; set; }

        /// <summary>Picture folder changes (create: adds only; update: add, replace, remove).</summary>
        public IReadOnlyList<SignaturePictureChange>? Pictures { get; set; }

        /// <summary>The Outlook profile whose account default is set or cleared. It is never guessed.</summary>
        public string? DefaultForProfile { get; set; }

        /// <summary>SMTP address of the account whose default is set or cleared.</summary>
        public string? DefaultForAccount { get; set; }

        /// <summary>"new" | "reply" | "both" - which default(s).</summary>
        public string? DefaultForScope { get; set; }
    }
}
