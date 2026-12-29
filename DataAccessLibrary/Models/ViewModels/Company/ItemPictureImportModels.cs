using System;

namespace DataAccessLibrary.Models.ViewModels.Company
{
    public class ItemPictureExistingStatus
    {
        public string ItemID { get; set; } = string.Empty;
        public bool HasExistingPicture { get; set; }
    }

    public class ItemPictureUploadResult
    {
        public bool Success { get; set; }
        /// <summary>1 = Success, 2 = Failure/NotFound/Invalid, 3 = Skipped</summary>
        public byte Status { get; set; }
        public string Message { get; set; } = string.Empty;
    }

    public class PictureImportHistoryRow
    {
        public int EntryID { get; set; }
        public string ItemID { get; set; } = string.Empty;
        public byte Status { get; set; }
        public DateTime? DTEntry { get; set; }
        public string Path { get; set; } = string.Empty;
    }
}
