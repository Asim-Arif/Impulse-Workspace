namespace DataAccessLibrary.Models.ViewModels.Company
{
    public class SecuritySettingItem
    {
        public int EntryID { get; set; }
        public string SettingName { get; set; } = string.Empty;
        public string RawPassword { get; set; } = string.Empty;
        public bool PasswordEncrypted { get; set; }
        public string DecryptedPassword { get; set; } = string.Empty;
    }
}
