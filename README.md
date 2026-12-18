# GCSync - Scheduler to Google Calendar Sync

A Windows desktop tool that publishes appointments stored in a SQL Server database to a Google Calendar. It shows the appointments in a DevExpress scheduler, runs in the system tray, and periodically pushes the database appointments to a target Google Calendar.

## Features

- Scheduler view (day, week, month and other DevExpress scheduler views) bound to the `Appointments` table of the `dossierMarcher` SQL Server database
- Google sign-in with OAuth 2.0 (Google Calendar API scope); the token is cached in the user's profile under `.credentials/GoogleSchedulerSync.json`
- One-way sync: the events of the target Google Calendar are cleared, then the appointments are reloaded from the database and synchronized with the DevExpress `GCSyncComponent`
- Conflict handling between Google events and scheduler appointments
- Automatic sync shortly after startup and then every 4 hours
- Connectivity check before syncing (ping to Google and a test connection to SQL Server), with an auto-closing message when the network is unavailable
- Runs in the background: registers itself to start with Windows, starts minimized to the system tray, and minimizes to the tray instead of closing; double-click the tray icon to restore the window
- Ribbon with "Sync" and "delete" buttons (delete removes all events from the target Google Calendar) and a skin gallery

## Tech Stack

- C# / Windows Forms, .NET Framework 4.6.1
- DevExpress WinForms 20.1 (XtraScheduler, XtraScheduler Google Calendar sync, Ribbon)
- Google.Apis.Calendar.v3 1.51.0 and Google.Apis.Auth 1.51.0
- Newtonsoft.Json 12.0.3, NodaTime 1.3.1, System.Management 5.0.0
- Microsoft SQL Server (typed DataSet `dossierMarcherDataSet` over the `Appointments` table)

## Project Structure

```
GCSync.sln
GCSync/
  Program.cs                      Entry point
  Form1.cs                        Main ribbon form: scheduler, Google auth, sync logic, tray behaviour
  dossierMarcherDataSet.xsd       Typed DataSet for the Appointments table
  app.config                      App settings (connection string read from connectionStrings.config)
  credentials.example.json        Shape of the Google OAuth client file (the real credentials.json is not committed)
  connectionStrings.example.config  Template for the SQL Server connection string
  packages.config                 NuGet packages
  Images/                         Ribbon icons
```

## Getting Started

### Prerequisites

- Windows with Visual Studio
- .NET Framework 4.6.1
- DevExpress WinForms 20.1
- A SQL Server database named `dossierMarcher` with a DevExpress-compatible `Appointments` table
- A Google Cloud project with the Google Calendar API enabled and an OAuth client of type "Desktop app"

### Setup

1. Download the OAuth client file from the Google Cloud console and save it as `GCSync/credentials.json` (it is copied next to the executable at build time and ignored by git).
2. Copy `GCSync/connectionStrings.example.config` to `GCSync/connectionStrings.config` and put your own SQL Server server, database and credentials in it. Both the data views and the connectivity check in `testcn()` read it, and the file is ignored by git.
3. Set the ID of the Google Calendar to synchronize in `Form1.cs` (it is used by the sync, delete and timer handlers).
4. Open `GCSync.sln` in Visual Studio, restore the NuGet packages and run the project.

## Usage

- On first launch, a browser window opens to authorize access to Google Calendar.
- The application starts minimized in the system tray. Double-click the tray icon to open the scheduler.
- Click **Sync** to push the current database appointments to the Google Calendar, or let the timer do it automatically.
- Click **delete** to remove all events from the target Google Calendar.

Note: the application adds itself to the Windows startup entries (`HKCU\...\CurrentVersion\Run`) when the main form loads.
