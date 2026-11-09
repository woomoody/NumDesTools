namespace NumDesTools;

public partial class NumDesAddIn
{
    private void StartRolePreview(Application app)
    {
        if (_cellSelectChangePro is null)
        {
            _cellSelectChangePro = new CellSelectChangePro();
            _cellSelectChangePro.AutomaticallyDisabled += SaveRolePreviewIntent;
        }
        _cellSelectChangePro.Enable(app);
    }

    private static void SaveRolePreviewIntent() =>
        GlobalValue.SaveValue("LabelTextRoleDataPreview", LabelTextRoleDataPreview);

    private void RestoreOptionalInteractionControllers(Application app)
    {
        if (_unloading || !_authorized)
            return;
        ShutdownCleanup.Run(
            (
                "restore magnifier",
                () =>
                {
                    if (LabelText == "放大镜：开启")
                        CellSelectChangeTip.Enable(app);
                    else
                        CellSelectChangeTip.Disable();
                }
            ),
            (
                "restore spotlight",
                () =>
                {
                    if (FocusLabelText == "聚光灯：开启")
                        CrosslightController.Enable(app);
                    else
                        CrosslightController.Disable();
                }
            ),
            (
                "restore role preview",
                () =>
                {
                    if (LabelTextRoleDataPreview == "角色数据预览：开启")
                    {
                        StartRolePreview(app);
                    }
                    else
                        _cellSelectChangePro?.Disable();
                }
            )
        );
    }
}
