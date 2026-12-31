using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>One thing that can be taken back. Undo returns false when the cells have changed since.</summary>
    internal sealed class UndoStep
    {
        public string Name;
        public Func<bool> Undo;
        /// <summary>The old look is in the scratch workbook, which holds only the latest one.</summary>
        public bool UsesScratch;
    }

    /// <summary>
    /// Keeps Ctrl+Z working. Excel empties its undo list when an add-in changes a sheet, so the steps the
    /// add-in knows how to take back are kept here, and Excel's list then gets one entry that runs them in turn.
    /// </summary>
    internal static class UndoHistory
    {
        private const int UndoList = 128, RedoList = 129; // the arrows next to the Undo and Redo buttons
        private const int MaxSteps = 100;

        /// <summary>Steps behind the add-in's own entry in Excel's list.</summary>
        private static readonly List<UndoStep> _own = new List<UndoStep>();
        /// <summary>Typing that is still in Excel's list, without a gap up to the newest entry.</summary>
        private static readonly List<UndoStep> _typed = new List<UndoStep>();
        /// <summary>Length of Excel's list when last looked at, and the part of it older than _typed.</summary>
        private static int _length = -1, _older;

        /// <summary>True when changing the sheet now loses nothing: every step in Excel's list is known here.</summary>
        public static bool IsComplete => _older <= OwnEntries;

        private static int OwnEntries => _own.Count > 0 ? 1 : 0;

        /// <summary>Notes what the user typed. Returns false when the cells changed because of Undo or Redo.</summary>
        public static bool Typed(Excel.Application app, List<UndoStep> steps, bool otherChanges)
        {
            if (Count(app, RedoList) > 0)
            {
                _typed.Clear();
                _length = -1;
                return false;
            }
            int length = Count(app, UndoList);
            if (otherChanges || length != _length + steps.Count)
            {
                _typed.Clear();
                _older = length - steps.Count;
                if (_older < OwnEntries) _own.Clear(); // another add-in or macro has emptied Excel's list
            }
            _typed.AddRange(steps);
            _length = length;
            return true;
        }

        /// <summary>Whether Excel can undo something. After a change by a macro its list is empty.</summary>
        public static bool CanUndo(Excel.Application app) => Count(app, UndoList) > 0;

        /// <summary>Call after changing the size through Excel's own commands, which add to its list.</summary>
        public static void SizedByExcel(Excel.Application app) => _length = Count(app, UndoList);

        /// <summary>Call before the add-in changes the sheet itself: takes over the steps Excel is about to forget.</summary>
        public static void TakeOver(Excel.Application app)
        {
            bool known = Count(app, UndoList) == _length;
            if (!known || !IsComplete) _own.Clear();
            if (known) _own.AddRange(_typed);
            _typed.Clear();
        }

        /// <summary>Call after the last change to the sheet. Without a step, only the older ones can be undone.</summary>
        public static void Commit(Excel.Application app, UndoStep step = null)
        {
            if (step != null)
            {
                _own.Add(step);
            }
            if (_own.Count > MaxSteps) _own.RemoveRange(0, _own.Count - MaxSteps);
            Register(app);
        }

        /// <summary>Call before the scratch workbook is used again: what it held can no longer be brought back.</summary>
        public static void DropScratch() => _own.RemoveRange(0, _own.FindLastIndex(s => s.UsesScratch) + 1);

        /// <summary>Changes the sheet as one step that can be undone. Returns a message when Excel refuses.</summary>
        public static string Do(Excel.Application app, string name, Action change, Action undo, bool scratch = false)
        {
            return Formatter.Quietly(app, () =>
            {
                TakeOver(app);
                try
                {
                    change();
                }
                catch
                {
                    try { undo(); }
                    finally { Commit(app); }
                    throw;
                }
                Commit(app, new UndoStep { Name = name, UsesScratch = scratch, Undo = () => { undo(); return true; } });
                return null;
            });
        }

        /// <summary>Takes back the newest step. Excel runs this for the add-in's entry in its list.</summary>
        public static void Undo(Excel.Application app)
        {
            if (_own.Count == 0) return;
            var step = _own[_own.Count - 1];
            _own.RemoveAt(_own.Count - 1);
            bool undone = false;
            Formatter.Quietly(app, () => { undone = step.Undo(); return null; });
            if (!undone) _own.Clear();
            _typed.Clear();
            _length = _older = OwnEntries;
            // Excel empties its list once more after this command, so add the next entry afterwards.
            if (_own.Count > 0) ExcelAsyncUtil.QueueAsMacro(() => { if (_own.Count > 0) Register(app); });
        }

        public static void Clear()
        {
            _own.Clear();
            _typed.Clear();
            _length = -1;
        }

        private static void Register(Excel.Application app)
        {
            if (_own.Count > 0) app.OnUndo(_own[_own.Count - 1].Name, "AutomaticFormatting.Undo");
            _length = _older = OwnEntries;
        }

        private static int Count(Excel.Application app, int id)
        {
            try
            {
                object list = app.CommandBars.FindControl(Type.Missing, id, Type.Missing, Type.Missing);
                return list == null ? 0 : (int)list.GetType().InvokeMember("ListCount", BindingFlags.GetProperty, null, list, null);
            }
            catch (Exception e) when (e is COMException || e is TargetInvocationException) { return 0; } // an empty list is disabled
        }
    }
}
