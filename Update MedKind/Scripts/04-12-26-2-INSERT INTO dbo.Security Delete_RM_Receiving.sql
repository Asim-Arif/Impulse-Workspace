IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'Delete_RM_Receiving')
BEGIN
    INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
    VALUES ('Delete_RM_Receiving', '1234', 0);
END

