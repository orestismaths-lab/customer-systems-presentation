import Foundation
import Combine

enum FilterOption: String, CaseIterable {
    case all = "All"
    case active = "Active"
    case completed = "Completed"
    case overdue = "Overdue"
}

enum SortOption: String, CaseIterable {
    case createdDate = "Date Created"
    case dueDate = "Due Date"
    case priority = "Priority"
    case title = "Title"
}

class TaskViewModel: ObservableObject {
    @Published var tasks: [Task] = []
    @Published var filterOption: FilterOption = .all
    @Published var sortOption: SortOption = .createdDate
    @Published var searchText: String = ""

    private let saveKey = "TaskManager_Tasks"

    init() {
        loadTasks()
    }

    // MARK: - Computed Properties

    var filteredTasks: [Task] {
        var result = tasks

        // Apply search filter
        if !searchText.isEmpty {
            result = result.filter {
                $0.title.localizedCaseInsensitiveContains(searchText) ||
                $0.description.localizedCaseInsensitiveContains(searchText)
            }
        }

        // Apply status filter
        switch filterOption {
        case .all:
            break
        case .active:
            result = result.filter { !$0.isCompleted }
        case .completed:
            result = result.filter { $0.isCompleted }
        case .overdue:
            result = result.filter { $0.isOverdue }
        }

        // Apply sort
        switch sortOption {
        case .createdDate:
            result.sort { $0.createdAt > $1.createdAt }
        case .dueDate:
            result.sort {
                switch ($0.dueDate, $1.dueDate) {
                case (let a?, let b?): return a < b
                case (nil, _?): return false
                case (_?, nil): return true
                case (nil, nil): return $0.createdAt > $1.createdAt
                }
            }
        case .priority:
            let order: [Priority: Int] = [.high: 0, .medium: 1, .low: 2]
            result.sort { (order[$0.priority] ?? 1) < (order[$1.priority] ?? 1) }
        case .title:
            result.sort { $0.title.localizedCaseInsensitiveCompare($1.title) == .orderedAscending }
        }

        return result
    }

    var completedCount: Int { tasks.filter { $0.isCompleted }.count }
    var activeCount: Int { tasks.filter { !$0.isCompleted }.count }
    var overdueCount: Int { tasks.filter { $0.isOverdue }.count }

    // MARK: - CRUD

    func addTask(_ task: Task) {
        tasks.append(task)
        saveTasks()
    }

    func updateTask(_ task: Task) {
        guard let index = tasks.firstIndex(where: { $0.id == task.id }) else { return }
        tasks[index] = task
        saveTasks()
    }

    func deleteTask(_ task: Task) {
        tasks.removeAll { $0.id == task.id }
        saveTasks()
    }

    func deleteTasks(at offsets: IndexSet, in list: [Task]) {
        let idsToDelete = offsets.map { list[$0].id }
        tasks.removeAll { idsToDelete.contains($0.id) }
        saveTasks()
    }

    func toggleCompletion(_ task: Task) {
        guard let index = tasks.firstIndex(where: { $0.id == task.id }) else { return }
        tasks[index].isCompleted.toggle()
        saveTasks()
    }

    func clearCompleted() {
        tasks.removeAll { $0.isCompleted }
        saveTasks()
    }

    // MARK: - Persistence

    private func saveTasks() {
        if let encoded = try? JSONEncoder().encode(tasks) {
            UserDefaults.standard.set(encoded, forKey: saveKey)
        }
    }

    private func loadTasks() {
        guard let data = UserDefaults.standard.data(forKey: saveKey),
              let decoded = try? JSONDecoder().decode([Task].self, from: data) else {
            loadSampleTasks()
            return
        }
        tasks = decoded
    }

    private func loadSampleTasks() {
        let calendar = Calendar.current
        tasks = [
            Task(
                title: "Design app wireframes",
                description: "Create mockups for all main screens including list, detail, and add task views.",
                dueDate: calendar.date(byAdding: .day, value: 2, to: Date()),
                priority: .high
            ),
            Task(
                title: "Buy groceries",
                description: "Milk, eggs, bread, and fresh vegetables.",
                dueDate: calendar.date(byAdding: .day, value: 1, to: Date()),
                priority: .medium
            ),
            Task(
                title: "Read Swift documentation",
                description: "Review the latest SwiftUI updates and concurrency APIs.",
                dueDate: calendar.date(byAdding: .day, value: 7, to: Date()),
                priority: .low
            ),
            Task(
                title: "Team standup meeting",
                description: "Daily sync with the development team.",
                dueDate: calendar.date(byAdding: .hour, value: -2, to: Date()),
                priority: .high,
                isCompleted: true
            ),
            Task(
                title: "Write unit tests",
                description: "Add test coverage for the ViewModel layer.",
                dueDate: calendar.date(byAdding: .day, value: 5, to: Date()),
                priority: .medium
            ),
        ]
        saveTasks()
    }
}
