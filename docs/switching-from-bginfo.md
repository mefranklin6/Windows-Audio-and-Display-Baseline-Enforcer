# Switching from BGInfo to Wallpaper Overlay

This guide only applies if you have already deployed BGInfo to PCs with this system. If you haven't, you don't need it: turn on **Install Wallpaper Overlay** and deploy as described in the [Wallpaper Overlay section](../README.md#wallpaper-overlay-installer) of the main README.

PCs that already have BGInfo switch over with one deployment. You don't need to uninstall anything first, and your saved audio and display settings are kept.

## Before you start

BGInfo `.bgi` files aren't converted. Open the Wallpaper designer in the app (**Settings**, then the designer button next to **Wallpaper overlay folder**), build a layout that shows the information you want, and save it.

## Make the switch

1. In the app, turn on **Install Wallpaper Overlay** and select your saved layout folder. This turns off **Install BGInfo**, since only one of the two can be deployed.
2. If audio and display are already set up on the PCs, you can leave **Audio recall** and **Display recall** off. `Cleanup.ps1` always runs and keeps the existing recall steps.
3. Deploy to the PCs that have BGInfo.
4. Use the **Missing Wallpaper Overlay Deployment** monitoring filter to find any PCs that still need the switch, and retry them.

Users see the new wallpaper at their next login.

## What changes on each PC

The Wallpaper Overlay installer performs the following:

1. Removes the BGInfo startup launcher `cts_bginfo_startup.bat`.
2. Removes `Bginfo64.exe` and the `.bgi` file from `C:\ProgramData\CTS`.
3. Removes the background image that the `.bgi` file uses from `C:\ProgramData\CTS`. If the image name can't be read from the `.bgi`, the image is left in place and a warning is logged. No other files are removed.
4. Installs Wallpaper Overlay, and `Cleanup.ps1` runs it in BGInfo's place at login, after display and audio recall.

Each user's old `BGInfo.bmp` in their temp folder is left alone. It's harmless and is no longer used once Wallpaper Overlay sets their wallpaper.

## Going back to BGInfo

Turn on **Install BGInfo**, select your BGInfo folder, and deploy again. `Cleanup.ps1` runs BGInfo in Wallpaper Overlay's place at login.
