namespace WordUpdater
{
    public partial class Connect
    {
        public void OnCheckForUpdates(object control)
        {
            ShowUpdateCheck();
        }

        public IPictureDisp GetImage_btnUpdateCheck(object control)
        {
            return GetButtonImageCore("btnUpdateCheck");
        }
    }
}
