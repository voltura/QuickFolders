sealed class FolderMenuItem : CustomToolStripMenuItem
{
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal string FolderPath { get; set; }

    public FolderMenuItem(string text, string folderPath) : base(text)
    {
        FolderPath = folderPath;
    }
}
