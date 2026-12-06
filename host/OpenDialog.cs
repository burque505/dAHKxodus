// File > Open's dialog: Windows' own (IFileOpenDialog, what WinForms' OpenFileDialog shows too), here so that the host
// hears which file is selected before Open is pressed (OnSelectionChange). The engine starts opening a large document
// then (EngineHost.BeginEarly), while the user is still in the dialog: on an i5-3470 the engine's OpenSession took
// 1.2 s of a 440-page document's open. Anything that fails here falls back to WinForms' dialog, without the head start.
// Loaded by dAHKxodus.cs (#load).
using System.Runtime.InteropServices;
using System.Windows.Forms;

public static class OpenDialog {
    /// The file chosen, or null when the user cancelled. selected: each file selected while the dialog is up (a path;
    /// on the dialog's thread, which is the caller's), a little after the selection settles.
    public static string? Show(IWin32Window owner, string filter, string initialDirectory, Action<string> selected) {
        IFileOpenDialog dialog;
        try { dialog = (IFileOpenDialog)new FileOpenDialogCoClass(); }
        catch (Exception ex) { MainForm.Log("open dialog: Windows' dialog not available: " + ex.Message); return Fallback(owner, filter, initialDirectory); }
        using var settle = new System.Windows.Forms.Timer { Interval = 150 };
        string? pending = null;
        settle.Tick += (_, _) => {
            settle.Stop();
            if (pending != null) try { selected(pending); } catch (Exception ex) { MainForm.Log("open dialog: " + ex.Message); }
        };
        var told = false;
        var events = new Events(() => {
            try {
                // (nothing selected yet, as the dialog opens, or a folder: no file to open early)
                if (dialog.GetCurrentSelection(out var item) != 0 || item == null) return;
                if (item.GetDisplayName(SIGDN_FILESYSPATH, out var path) != 0 || string.IsNullOrEmpty(path)) return;
                pending = path;
                settle.Stop();
                settle.Start();
            } catch (Exception ex) {
                if (!told) { told = true; MainForm.Log("open dialog: selection not read: " + ex.Message); }
            }
        });
        uint cookie = 0;
        bool advised = false;
        try {
            var parts = filter.Split('|');
            var specs = new FilterSpec[parts.Length / 2];
            for (int i = 0; i < specs.Length; i++) specs[i] = new FilterSpec { Name = parts[2 * i], Spec = parts[2 * i + 1] };
            if (specs.Length > 0) { dialog.SetFileTypes((uint)specs.Length, specs); dialog.SetFileTypeIndex(1); }
            dialog.GetOptions(out var options);
            dialog.SetOptions(options | FOS_FORCEFILESYSTEM | FOS_PATHMUSTEXIST | FOS_FILEMUSTEXIST);
            if (initialDirectory != "" && Directory.Exists(initialDirectory)) {
                var iid = typeof(IShellItem).GUID;
                if (SHCreateItemFromParsingName(initialDirectory, IntPtr.Zero, ref iid, out var folder) == 0) dialog.SetFolder(folder);
            }
            var advise = dialog.Advise(events, out cookie);
            advised = advise == 0;
            if (!advised) MainForm.Log($"open dialog: no selection events (Advise 0x{advise:X8})");
            var hr = dialog.Show(owner.Handle);
            if (hr == ERROR_CANCELLED) return null;
            if (hr != 0) Marshal.ThrowExceptionForHR(hr);
            if (dialog.GetResult(out var result) != 0 || result == null) return null;
            return result.GetDisplayName(SIGDN_FILESYSPATH, out var chosen) == 0 ? chosen : null;
        } catch (Exception ex) {
            MainForm.Log("open dialog: Windows' dialog failed, WinForms' instead: " + ex.Message);
            return Fallback(owner, filter, initialDirectory);
        } finally {
            settle.Stop();
            if (advised) try { dialog.Unadvise(cookie); } catch { }
            Marshal.FinalReleaseComObject(dialog);
        }
    }

    static string? Fallback(IWin32Window owner, string filter, string initialDirectory) {
        using var dlg = new OpenFileDialog { Filter = filter, InitialDirectory = initialDirectory };
        return dlg.ShowDialog(owner) == DialogResult.OK ? dlg.FileName : null;
    }

    const uint FOS_FORCEFILESYSTEM = 0x40, FOS_PATHMUSTEXIST = 0x800, FOS_FILEMUSTEXIST = 0x1000;
    const uint SIGDN_FILESYSPATH = 0x80058000;
    const int ERROR_CANCELLED = unchecked((int)0x800704C7);

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    static extern int SHCreateItemFromParsingName(string path, IntPtr bindContext, ref Guid riid, out IShellItem item);

    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
    class FileOpenDialogCoClass { }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct FilterSpec {
        [MarshalAs(UnmanagedType.LPWStr)] public string Name;
        [MarshalAs(UnmanagedType.LPWStr)] public string Spec;
    }

    // (IModalWindow, IFileDialog, then IFileOpenDialog's own: in vtable order)
    [ComImport, Guid("d57c7288-d4ad-4768-be02-9d969532d960"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IFileOpenDialog {
        [PreserveSig] int Show(IntPtr owner);
        [PreserveSig] int SetFileTypes(uint count, [In, MarshalAs(UnmanagedType.LPArray)] FilterSpec[] specs);
        [PreserveSig] int SetFileTypeIndex(uint index);
        [PreserveSig] int GetFileTypeIndex(out uint index);
        [PreserveSig] int Advise(IFileDialogEvents events, out uint cookie);
        [PreserveSig] int Unadvise(uint cookie);
        [PreserveSig] int SetOptions(uint options);
        [PreserveSig] int GetOptions(out uint options);
        [PreserveSig] int SetDefaultFolder(IShellItem item);
        [PreserveSig] int SetFolder(IShellItem item);
        [PreserveSig] int GetFolder(out IShellItem item);
        [PreserveSig] int GetCurrentSelection(out IShellItem item);
        [PreserveSig] int SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
        [PreserveSig] int GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
        [PreserveSig] int SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
        [PreserveSig] int SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
        [PreserveSig] int SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
        [PreserveSig] int GetResult(out IShellItem item);
        [PreserveSig] int AddPlace(IShellItem item, int where);
        [PreserveSig] int SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string extension);
        [PreserveSig] int Close(int hr);
        [PreserveSig] int SetClientGuid(ref Guid guid);
        [PreserveSig] int ClearClientData();
        [PreserveSig] int SetFilter(IntPtr filter);
        [PreserveSig] int GetResults(out IntPtr items);
        [PreserveSig] int GetSelectedItems(out IntPtr items);
    }

    [ComImport, Guid("973510db-7d7f-452b-8975-74a85828d354"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IFileDialogEvents {
        [PreserveSig] int OnFileOk(IntPtr dialog);
        [PreserveSig] int OnFolderChanging(IntPtr dialog, IntPtr folder);
        [PreserveSig] int OnFolderChange(IntPtr dialog);
        [PreserveSig] int OnSelectionChange(IntPtr dialog);
        [PreserveSig] int OnShareViolation(IntPtr dialog, IntPtr item, out int response);
        [PreserveSig] int OnTypeChange(IntPtr dialog);
        [PreserveSig] int OnOverwrite(IntPtr dialog, IntPtr item, out int response);
    }

    [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItem {
        [PreserveSig] int BindToHandler(IntPtr bindContext, ref Guid handler, ref Guid riid, out IntPtr result);
        [PreserveSig] int GetParent(out IShellItem parent);
        [PreserveSig] int GetDisplayName(uint sigdn, [MarshalAs(UnmanagedType.LPWStr)] out string name);
        [PreserveSig] int GetAttributes(uint mask, out uint attributes);
        [PreserveSig] int Compare(IShellItem other, uint hint, out int order);
    }

    // The events' dialog pointer is the dialog the sink was advised on; the selection is read through the dialog object
    // the caller holds (the same object), so no pointer is turned back into an interface here.
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class Events : IFileDialogEvents {
        readonly Action onSelection;
        public Events(Action onSelection) { this.onSelection = onSelection; }
        public int OnFileOk(IntPtr dialog) => 0;
        public int OnFolderChanging(IntPtr dialog, IntPtr folder) => 0;
        public int OnFolderChange(IntPtr dialog) => 0;
        public int OnSelectionChange(IntPtr dialog) { onSelection(); return 0; }
        public int OnShareViolation(IntPtr dialog, IntPtr item, out int response) { response = 0; return 0; }
        public int OnTypeChange(IntPtr dialog) => 0;
        public int OnOverwrite(IntPtr dialog, IntPtr item, out int response) { response = 0; return 0; }
    }
}
