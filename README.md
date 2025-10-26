# ProjectName — NGO Document Tracker

A concise, well-structured Windows Forms (WinForms) application written in Visual Basic .NET. This repository contains the full source, resources, and documentation for building, running, and maintaining the desktop application.

---

## Quick Preview

Main form (runtime)
![Main Form](assets/screenshots/main-form.png)

Settings and preferences
![Settings Form](assets/screenshots/settings-form.png)

Architecture overview
![Architecture Diagram](docs/architecture.png)

---

## Features
- Clean, responsive WinForms UI built with VB.NET
- MVVM-like separation with clear folders for Forms, Models, and Services
- Configurable settings with persistent storage
- Basic logging and error handling

---

## Prerequisites
- Windows 10/11
- .NET Framework 4.8 (or target framework specified in the project)
- Visual Studio 2019/2022 with VB.NET/Windows Forms workload

---

## Build and Run
1. Open the solution (.sln) in Visual Studio.
2. Restore NuGet packages if prompted.
3. Set the startup project to the WinForms project.
4. Build (Build → Build Solution).
5. Run (Debug → Start Debugging or Ctrl+F5).

Command-line (MSBuild)
```ps1
msbuild /p:Configuration=Release ProjectName.sln