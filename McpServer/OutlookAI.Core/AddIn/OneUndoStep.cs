using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Runs one change of a Word document as one undo step, so that one Ctrl+Z takes the whole change back: a write into a
    /// draft is a row of steps to Word, one for the text, one for each paragraph's style, one for the signature's marker.
    /// Late-bound, like <see cref="ComposeDocument"/>.
    /// <para>
    /// Measured in Outlook's compose window on 2026-12-26: a rewrite of a draft with a picture and a table was 11 undo steps
    /// by itself, and one inside a custom undo record, after which that one step brought back the text, the picture, the
    /// table and the signature's marker.
    /// </para>
    /// </summary>
    public static class OneUndoStep
    {
        /// <summary>
        /// Runs <paramref name="change"/> on <paramref name="document"/> and hands on what it returns or throws.
        /// <paramref name="name"/> is what Word shows behind "Undo". Where Word gives no undo record the change is made all
        /// the same, as the steps it takes by itself.
        /// </summary>
        public static T Run<T>(object document, string name, Func<T> change)
        {
            if (change == null)
            {
                throw new ArgumentNullException(nameof(change));
            }

            bool recording = OnRecord(document, record => ((dynamic)record).StartCustomRecord(name));
            try
            {
                return change();
            }
            finally
            {
                // Left open, it would take what the person types next into the same step.
                if (recording)
                {
                    _ = OnRecord(document, record => ((dynamic)record).EndCustomRecord());
                }
            }
        }

        private static bool OnRecord(object document, Action<object> act)
        {
            dynamic doc = document;
            object? application = null;
            object? record = null;
            try
            {
                application = doc.Application;
                record = ((dynamic)application!).UndoRecord;
                act(record!);
                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(record);
                ComObjects.Release(application);
            }
        }
    }
}
