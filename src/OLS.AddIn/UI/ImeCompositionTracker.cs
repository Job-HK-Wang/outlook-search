using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;

namespace OLS.AddIn
{
    internal enum SearchEditKind { Typing, Bulk, Paste, ImeCommit, Selection }

    internal sealed class ImeCompositionTracker : IDisposable
    {
        private readonly TextBox editor;
        private readonly Action<long, SearchEditKind> edited;
        private readonly Action starting;
        private readonly Action canceled;
        private readonly InputLanguageManager languageManager;
        private TextComposition composition;
        private string before;
        private bool observed;
        private bool bulkDuringComposition;
        private bool checkingEmptyUpdate;
        private long epoch;
        private DispatcherOperation completion;
        private DispatcherOperation pasteReset;

        internal ImeCompositionTracker(TextBox editor, Action<long, SearchEditKind> edited,
            Action starting = null, Action canceled = null)
        {
            this.editor = editor;
            this.edited = edited;
            this.starting = starting;
            this.canceled = canceled;
            languageManager = InputLanguageManager.Current;
            editor.TextChanged += TextChanged;
            editor.LostKeyboardFocus += LostFocus;
            editor.Unloaded += Unloaded;
            editor.PreviewKeyDown += KeyDown;
            DataObject.AddPastingHandler(editor, Pasting);
            languageManager.InputLanguageChanged += LanguageChanged;
            TextCompositionManager.AddPreviewTextInputStartHandler(editor, Started);
            TextCompositionManager.AddPreviewTextInputUpdateHandler(editor, Updated);
            TextCompositionManager.AddPreviewTextInputHandler(editor, Committed);
        }

        internal bool DefersChanges => composition != null || completion != null;

        private void TextChanged(object sender, TextChangedEventArgs args)
        {
            bool bulk = IsBulkEdit(args);
            if (DefersChanges)
                bulkDuringComposition |= bulk;
            else
                edited(Stopwatch.GetTimestamp(), TakeEditKind(false, bulk));
        }

        private bool IsBulkEdit(TextChangedEventArgs args)
        {
            bool hasChange = false;
            foreach (var change in args.Changes)
            {
                if (hasChange || change.RemovedLength > 1 || change.AddedLength > 2)
                    return true;
                if (change.AddedLength == 2)
                {
                    string text = editor.Text;
                    if (change.Offset >= text.Length - 1 || !char.IsSurrogatePair(text, change.Offset))
                        return true;
                }
                hasChange = true;
            }
            return false;
        }

        private void Pasting(object sender, DataObjectPastingEventArgs args)
        {
            pasteReset?.Abort();
            // WPF raises Pasting before the synchronous TextChanged. If the paste is
            // cancelled or changes nothing, clear its marker before the next input.
            pasteReset = editor.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => pasteReset = null));
        }

        private SearchEditKind TakeEditKind(bool ime, bool bulk)
        {
            var kind = ime ? SearchEditKind.ImeCommit : pasteReset != null ? SearchEditKind.Paste :
                bulk ? SearchEditKind.Bulk : SearchEditKind.Typing;
            pasteReset?.Abort();
            pasteReset = null;
            return kind;
        }

        private void Started(object sender, TextCompositionEventArgs args)
        {
            if (!DefersChanges)
            {
                before = editor.Text;
                bulkDuringComposition = false;
            }
            InvalidateCompletion();
            composition = args.TextComposition;
            observed = false;
            ObservePreedit();
        }

        private void ObservePreedit()
        {
            if (observed || string.IsNullOrEmpty(composition.CompositionText))
                return;
            observed = true;
            starting?.Invoke();
        }

        private void Updated(object sender, TextCompositionEventArgs args)
        {
            if (!ReferenceEquals(composition, args.TextComposition))
                return;
            if (observed && string.IsNullOrEmpty(composition.CompositionText))
                CompleteAfterInput(true);
            else
            {
                if (checkingEmptyUpdate)
                    InvalidateCompletion();
                ObservePreedit();
            }
        }

        private void Committed(object sender, TextCompositionEventArgs args)
        {
            if (ReferenceEquals(composition, args.TextComposition))
                CompleteAfterInput();
        }

        private void CompleteAfterInput(bool emptyUpdate = false)
        {
            long tick = Stopwatch.GetTimestamp();
            InvalidateCompletion();
            checkingEmptyUpdate = emptyUpdate;
            long version = epoch;
            completion = editor.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
            {
                if (version != epoch)
                    return;
                completion = null;
                checkingEmptyUpdate = false;
                bool changed = !string.Equals(before, editor.Text, StringComparison.Ordinal);
                bool ime = observed;
                bool bulk = bulkDuringComposition;
                composition = null;
                before = null;
                observed = false;
                bulkDuringComposition = false;
                if (changed)
                    edited(tick, TakeEditKind(ime, bulk));
                else if (ime)
                    canceled?.Invoke();
            }));
        }

        private void KeyDown(object sender, KeyEventArgs args)
        {
            Key key = args.Key == Key.ImeProcessed ? args.ImeProcessedKey : args.Key;
            if (key != Key.Escape || composition == null)
                return;
            // Esc can close the IME candidate window without ending preedit.
            // Let WPF process the key, and finish only if preedit actually ended.
            var current = composition;
            long version = epoch;
            editor.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
            {
                if (epoch == version && ReferenceEquals(composition, current) &&
                    string.IsNullOrEmpty(current.CompositionText))
                    CompleteAfterInput();
            }));
        }

        private void LostFocus(object sender, KeyboardFocusChangedEventArgs args)
        {
            if (DefersChanges)
                CompleteAfterInput();
        }

        private void LanguageChanged(object sender, InputLanguageEventArgs args)
        {
            if (DefersChanges)
                CompleteAfterInput();
        }

        private void Unloaded(object sender, RoutedEventArgs args) => Reset();

        private void InvalidateCompletion()
        {
            epoch++;
            completion?.Abort();
            completion = null;
            checkingEmptyUpdate = false;
        }

        internal void Reset()
        {
            InvalidateCompletion();
            pasteReset?.Abort();
            pasteReset = null;
            composition = null;
            before = null;
            observed = false;
            bulkDuringComposition = false;
        }

        public void Dispose()
        {
            Reset();
            editor.TextChanged -= TextChanged;
            editor.LostKeyboardFocus -= LostFocus;
            editor.Unloaded -= Unloaded;
            editor.PreviewKeyDown -= KeyDown;
            DataObject.RemovePastingHandler(editor, Pasting);
            languageManager.InputLanguageChanged -= LanguageChanged;
            TextCompositionManager.RemovePreviewTextInputStartHandler(editor, Started);
            TextCompositionManager.RemovePreviewTextInputUpdateHandler(editor, Updated);
            TextCompositionManager.RemovePreviewTextInputHandler(editor, Committed);
        }
    }
}
