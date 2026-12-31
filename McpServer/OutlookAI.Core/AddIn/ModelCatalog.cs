// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a picker entry means once it is chosen.</summary>
    public enum ModelChoiceKind
    {
        /// <summary>Store nothing, ask for <see cref="ClaudeCommand.DefaultModel"/>: the newest Opus.</summary>
        Default,

        /// <summary>Store <see cref="ClaudeCommand.ClaudeCodeDecides"/>, send no <c>--model</c>.</summary>
        ClaudeCodeDecides,

        /// <summary>Store <see cref="ModelChoice.Alias"/> and send it as <c>--model</c>.</summary>
        Alias,

        /// <summary>Store whatever the free-text box holds, once it is a usable model id.</summary>
        Custom,
    }

    /// <summary>
    /// One entry in the model picker: what it stores, and what the user reads. Its
    /// <see cref="ToString"/> is the label, because a combo box shows exactly that and holding
    /// the object as the item is what lets the picker hand back a choice rather than a string it
    /// then has to match back to one.
    /// </summary>
    public sealed class ModelChoice
    {
        public ModelChoice(ModelChoiceKind kind, string? alias, string label)
        {
            Kind = kind;
            Alias = alias;
            Label = label;
        }

        public ModelChoiceKind Kind { get; private set; }

        /// <summary>
        /// The value that goes in the registry and on the command line. Null for
        /// <see cref="ModelChoiceKind.Default"/> and <see cref="ModelChoiceKind.Custom"/>:
        /// neither of those has a value of its own, one stores nothing and one stores what was
        /// typed.
        /// </summary>
        public string? Alias { get; private set; }

        public string Label { get; private set; }

        public override string ToString()
        {
            return Label;
        }
    }

    /// <summary>
    /// Everything OutlookAI claims to know about Claude models, in one place.
    ///
    /// TWO DECISIONS SHAPE IT:
    ///
    ///  1. THE PICKER OFFERS ALIASES, NOT MODEL IDS. <c>opus</c>, <c>sonnet</c> and the rest are
    ///     stable names that Claude Code resolves to the newest model of that family, so this
    ///     list does not go stale when a model ships. A list of dated ids would - and a shipped
    ///     list of dated ids goes stale on every installed copy at once. Anybody who does want a
    ///     specific build types it into the custom box instead.
    ///
    ///  2. THE ONLY THING WE CLAIM ABOUT A MODEL IS WHETHER WE RECOGNISE IT. There is no
    ///     capability matrix here, because there is no way to maintain one: Claude Code exposes
    ///     no way to list models or report capabilities, and the API that does needs a key this
    ///     product deliberately does not have. So <see cref="IsKnownFamily"/> answers one
    ///     question - "have we heard of this family" - and the note it drives says exactly that
    ///     and nothing more.
    /// </summary>
    public static class ModelCatalog
    {
        /// <summary>
        /// The first entry, and the shipped default since 2026-12-26: the newest Opus, asked for by its
        /// alias and stored as nothing, so a later OutlookAI can move it.
        /// </summary>
        public const string DefaultLabel = "Newest Opus - best for most mail (recommended)";

        /// <summary>
        /// The second entry, the default before that. Deliberately NOT the <c>default</c> alias: sending
        /// no model lets Claude Code apply the user's own <c>model</c> setting first, whereas
        /// <c>--model "default"</c> would override that setting with the account default.
        /// </summary>
        public const string ClaudeCodeDecidesLabel = "Let Claude Code decide - the model set in that program";

        /// <summary>The last entry: enables the free-text box, and stores what it holds.</summary>
        public const string CustomLabel = "Custom - a model whose exact name you type...";

        /// <summary>
        /// Shown when a hand-typed model id is not one of <see cref="KnownFamilies"/>. Worded as
        /// an admission rather than a limitation on purpose: the model may well be perfectly
        /// capable, we simply cannot say, and claiming otherwise would be inventing a fact.
        /// </summary>
        public const string UnverifiedModelNote =
            "OutlookAI does not know this model, so check the spelling. Claude Code gets it exactly as typed. "
            + "If it does not accept it, a request ends with its message; if another model answers, OutlookAI tells you.";

        /// <summary>Shown for text that could not be a model id at all, so nothing is stored.</summary>
        public const string MalformedModelNote =
            "Not saved. A model id can only contain letters, digits, dots, dashes, underscores "
            + "and square brackets.";

        /// <summary>
        /// The stable aliases, in the order the picker shows them. Each one tracks the newest
        /// model of its family, so what a user picks today keeps meaning the same thing after a
        /// model release without anybody editing this file.
        ///
        /// Those of Claude Code's aliases that would change nothing here are left out (<see cref="EntryFor"/>). Its documentation
        /// says too that a request to Fable can cost usage credits, and that Claude Code does not ask first when a program starts it.
        /// </summary>
        private static readonly ModelChoice[] Aliases =
        {
            new ModelChoice(ModelChoiceKind.Alias, "fable",
                "Fable - the most capable, but some plans pay extra for it"),
            new ModelChoice(ModelChoiceKind.Alias, "sonnet",
                "Sonnet - quicker, but less thorough than Opus"),
            new ModelChoice(ModelChoiceKind.Alias, "haiku",
                "Haiku - the quickest, for short edits"),
        };

        /// <summary>
        /// THE ONE PLACE THE MODEL FAMILIES ARE NAMED. Matched as id prefixes, so a dated build
        /// (claude-opus-4-5-20251101) is recognised by its family, and an alias with more behind it (opus[1m]) by its own.
        ///
        /// LAST CHECKED: 2026-12-26, against the models Claude Code 2.1.358 resolves its aliases to.
        ///
        /// Updating it is one edit and it is never urgent: a family missing from here only means
        /// a user who typed that id sees <see cref="UnverifiedModelNote"/> saying OutlookAI
        /// cannot vouch for it. Nothing is blocked, nothing is refused, and no capability is
        /// claimed either way - which is why this list is allowed to be a little behind without
        /// ever being wrong.
        /// </summary>
        private static readonly string[] KnownFamilies =
        {
            "claude-fable-5",
            "claude-opus-5",
            "claude-opus-4-8",
            "claude-opus-4-7",
            "claude-opus-4-6",
            "claude-opus-4-5",
            "claude-sonnet-5",
            "claude-sonnet-4-6",
            "claude-sonnet-4-5",
            "claude-haiku-5",
            "claude-haiku-4-5",
            "fable",
            "opus",
            "sonnet",
            "haiku",
            "best",
        };

        /// <summary>
        /// Every picker entry, in order: the default, Claude Code's own choice, the aliases, then Custom.
        /// Built fresh each call so the caller owns the list it fills a combo box from.
        /// </summary>
        public static IList<ModelChoice> BuildChoices()
        {
            var choices = new List<ModelChoice>(Aliases.Length + 3);
            choices.Add(new ModelChoice(ModelChoiceKind.Default, null, DefaultLabel));
            choices.Add(new ModelChoice(ModelChoiceKind.ClaudeCodeDecides, ClaudeCommand.ClaudeCodeDecides, ClaudeCodeDecidesLabel));
            foreach (ModelChoice alias in Aliases)
                choices.Add(alias);
            choices.Add(new ModelChoice(ModelChoiceKind.Custom, null, CustomLabel));
            return choices;
        }

        /// <summary>
        /// Which entry of <see cref="BuildChoices"/> shows a stored value: its own; Custom for a model id; and for an alias that
        /// is not in the list the one that gives the same model. What is stored stays, and is what is asked for.
        ///
        /// By Claude Code's documentation of 2026-12-29 (code.claude.com/docs/en/model-config): <c>best</c> is the same model as
        /// <c>opus</c>, since version 2.1.321; <c>[1m]</c> does nothing for the models of today; and <c>opusplan</c> is Sonnet
        /// outside plan mode, where the sidebar never is.
        /// </summary>
        public static int EntryFor(string? stored)
        {
            string? shown = stored;
            switch (stored?.ToLowerInvariant())
            {
                case "opus":
                case "best":
                case "opus[1m]":
                    shown = null;
                    break;
                case "sonnet[1m]":
                case "opusplan":
                    shown = "sonnet";
                    break;
            }

            // Ordinal-ignore-case: the aliases are lower case and a hand-edited registry value need not be.
            IList<ModelChoice> choices = BuildChoices();
            for (int i = 0; i < choices.Count; i++)
            {
                if (string.Equals(choices[i].Alias, shown, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return choices.Count - 1;
        }

        /// <summary>
        /// Whether <paramref name="value"/> could be a model name at all: letters, digits, dots,
        /// dashes, underscores and square brackets, and nothing else.
        ///
        /// This is a COMMAND-LINE guard before it is a spelling guard. The value ends up inside a
        /// quoted <c>--model "..."</c> argument, so a stray quote in a hand-typed id or a
        /// hand-edited registry value would not produce a bad model - it would produce a
        /// different command. Square brackets are allowed because the extended-context aliases
        /// (opus[1m], sonnet[1m]) contain them and they mean nothing to CreateProcess.
        /// </summary>
        public static bool IsWellFormedModelId(string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return false;
            foreach (char c in value!.Trim())
            {
                if (!char.IsLetterOrDigit(c) && c != '.' && c != '-' && c != '_'
                    && c != '[' && c != ']')
                    return false;
            }
            return true;
        }

        /// <summary>
        /// Whether this is a model family OutlookAI has heard of. Answers nothing about what the
        /// model can do - see the class comment. Only the free-text box is checked against this.
        /// </summary>
        public static bool IsKnownFamily(string? modelId)
        {
            if (string.IsNullOrWhiteSpace(modelId))
                return false;
            string trimmed = modelId!.Trim();
            foreach (string family in KnownFamilies)
            {
                if (trimmed.StartsWith(family, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }
    }
}
