# Task Manager — iOS App

A clean, native iOS task manager built with SwiftUI and following the MVVM architecture pattern.

## Features

- **Add tasks** — title, description, priority (Low/Medium/High), and optional due date
- **View & edit tasks** — tap any task to view details or update it
- **Complete tasks** — tap the circle to toggle completion; swipe to delete
- **Filter tasks** — All / Active / Completed / Overdue
- **Sort tasks** — by Date Created, Due Date, Priority, or Title
- **Search** — full-text search across title and description
- **Stats bar** — live count of active, completed, and overdue tasks
- **Persistence** — tasks are saved to UserDefaults (survives app restarts)
- **Sample data** — pre-loaded on first launch

## Requirements

| Requirement | Version |
|---|---|
| iOS | 17.0+ |
| Xcode | 15.0+ |
| Swift | 5.9+ |

## Project Structure

```
TaskManager/
├── TaskManager.xcodeproj/
├── TaskManager/
│   ├── TaskManagerApp.swift       # App entry point
│   ├── ContentView.swift          # Root view
│   ├── Info.plist
│   ├── Assets.xcassets/
│   ├── Models/
│   │   └── Task.swift             # Task model + Priority enum
│   ├── ViewModels/
│   │   └── TaskViewModel.swift    # ObservableObject; CRUD + filter/sort logic
│   └── Views/
│       ├── TaskListView.swift     # Main list with stats bar, filters, search
│       ├── AddTaskView.swift      # Sheet for creating a new task
│       └── TaskDetailView.swift   # Detail + inline editing
```

## Getting Started

1. Open `TaskManager.xcodeproj` in Xcode
2. Select a simulator (iPhone 15 or later recommended)
3. Press **Run** (`Cmd+R`)

No third-party dependencies — uses only SwiftUI and Foundation.
