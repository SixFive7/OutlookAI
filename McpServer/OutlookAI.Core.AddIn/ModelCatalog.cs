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
    /// One entry of the model list: what it stores and what the person reads. <see cref="ToString"/> is the label,
    /// because that is what a combo box shows.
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
        /// The value that is stored; null for <see cref="ModelChoiceKind.Default"/>, which stores nothing, and for
        /// <see cref="ModelChoiceKind.Custom"/>, which stores what was typed.
        /// </summary>
        public string? Alias { get; private set; }

        public string Label { get; private set; }

        public override string ToString()
        {
            return Label;
        }
    }

    /// <summary>
    /// Which Claude models Settings offers, and which ones OutlookAI knows by name.
    /// <para>
    /// The list has aliases, not the names of versions: Claude Code turns <c>opus</c> or <c>sonnet</c> into the newest
    /// model of that family, so the list stays right when a new one comes. A person who wants one version types its
    /// name.
    /// </para>
    /// <para>
    /// It says nothing of what a model can do. Claude Code has no way to list models, and the API that has one asks for
    /// a key that OutlookAI does not have.
    /// </para>
    /// </summary>
    public static class ModelCatalog
    {
        /// <summary>
        /// The first entry and the default: the newest Opus, asked for by its alias. It stores nothing, so that a later
        /// OutlookAI can choose another default.
        /// </summary>
        public const string DefaultLabel = "Newest Opus - best for most mail (recommended)";

        /// <summary>
        /// The second entry. It sends no model, so that Claude Code uses the <c>model</c> of the person's own settings;
        /// <c>--model "default"</c> would go over that with the account's default.
        /// </summary>
        public const string ClaudeCodeDecidesLabel = "Let Claude Code decide - the model set in that program";

        /// <summary>The last entry: enables the free-text box, and stores what it holds.</summary>
        public const string CustomLabel = "Custom - a model whose exact name you type...";

        /// <summary>
        /// For a typed name that is none of <see cref="KnownFamilies"/>. The model may be a good one; OutlookAI only
        /// does not know it.
        /// </summary>
        public const string UnverifiedModelNote =
            "OutlookAI does not know this model, so check the spelling. Claude Code gets it exactly as typed. "
            + "If it does not accept it, a request ends with its message; if another model answers, OutlookAI tells you.";

        /// <summary>Shown for text that could not be a model id at all, so nothing is stored.</summary>
        public const string MalformedModelNote =
            "Not saved. A model id can only contain letters, digits, dots, dashes, underscores "
            + "and square brackets.";

        /// <summary>
        /// The aliases, in the order of the list. Claude Code's others would change nothing here
        /// (<see cref="EntryFor"/>). By its documentation a request to Fable can cost usage credits, and Claude Code
        /// does not ask first when a program starts it.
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
        /// The model families OutlookAI knows, each as the start of a name, so that a dated version
        /// (claude-opus-4-5-20251101) and an alias with more behind it (opus[1m]) count too. Checked against Claude
        /// Code 2.1.358. For one that is missing the person sees <see cref="UnverifiedModelNote"/>; nothing is refused.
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

        /// <summary>Every entry in order, in a new list that is the caller's.</summary>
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
        /// Which entry of <see cref="BuildChoices"/> shows a stored value: its own; Custom for a model's name; and for
        /// an alias that is not in the list the one that gives the same model. What is stored stays, and is what is
        /// asked for.
        /// <para>
        /// By Claude Code's documentation (code.claude.com/docs/en/model-config) <c>best</c> is the same model as
        /// <c>opus</c> from version 2.1.321 on, <c>[1m]</c> does nothing for the newest models, and <c>opusplan</c> is
        /// Sonnet outside plan mode, where the pane never is.
        /// </para>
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

            // A registry value edited by hand can be in another case.
            IList<ModelChoice> choices = BuildChoices();
            for (int i = 0; i < choices.Count; i++)
            {
                if (string.Equals(choices[i].Alias, shown, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return choices.Count - 1;
        }

        /// <summary>
        /// Whether this could be a model's name: letters, digits, dots, dashes, underscores and square brackets, and
        /// nothing else. It guards the command line: the value stands in a quoted <c>--model "..."</c>, and a quote in
        /// it would make another command of it. The brackets are for opus[1m] and sonnet[1m], and mean nothing to
        /// CreateProcess.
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
        /// Whether this is a model family OutlookAI knows; that says nothing of what the model can do. Only a typed
        /// name is asked about.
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
