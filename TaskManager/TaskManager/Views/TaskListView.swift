import SwiftUI

struct TaskListView: View {
    @EnvironmentObject var viewModel: TaskViewModel
    @State private var showingAddTask = false
    @State private var showingClearAlert = false
    @State private var selectedTask: Task?

    var body: some View {
        NavigationStack {
            VStack(spacing: 0) {
                StatsBarView()

                filterAndSortBar

                Group {
                    if viewModel.filteredTasks.isEmpty {
                        emptyStateView
                    } else {
                        taskList
                    }
                }
            }
            .navigationTitle("My Tasks")
            .navigationBarTitleDisplayMode(.large)
            .searchable(text: $viewModel.searchText, prompt: "Search tasks...")
            .toolbar {
                ToolbarItem(placement: .navigationBarLeading) {
                    if viewModel.completedCount > 0 {
                        Button("Clear Done") {
                            showingClearAlert = true
                        }
                        .foregroundColor(.secondary)
                    }
                }
                ToolbarItem(placement: .navigationBarTrailing) {
                    Button {
                        showingAddTask = true
                    } label: {
                        Image(systemName: "plus.circle.fill")
                            .font(.title2)
                    }
                }
            }
            .sheet(isPresented: $showingAddTask) {
                AddTaskView()
            }
            .sheet(item: $selectedTask) { task in
                TaskDetailView(task: task)
            }
            .alert("Clear Completed", isPresented: $showingClearAlert) {
                Button("Cancel", role: .cancel) {}
                Button("Clear", role: .destructive) {
                    withAnimation {
                        viewModel.clearCompleted()
                    }
                }
            } message: {
                Text("Remove all \(viewModel.completedCount) completed task(s)?")
            }
        }
    }

    // MARK: - Subviews

    private var filterAndSortBar: some View {
        ScrollView(.horizontal, showsIndicators: false) {
            HStack(spacing: 8) {
                ForEach(FilterOption.allCases, id: \.self) { option in
                    FilterChip(
                        title: option.rawValue,
                        isSelected: viewModel.filterOption == option
                    ) {
                        withAnimation(.easeInOut(duration: 0.2)) {
                            viewModel.filterOption = option
                        }
                    }
                }

                Divider()
                    .frame(height: 20)
                    .padding(.horizontal, 4)

                Menu {
                    ForEach(SortOption.allCases, id: \.self) { option in
                        Button {
                            viewModel.sortOption = option
                        } label: {
                            if viewModel.sortOption == option {
                                Label(option.rawValue, systemImage: "checkmark")
                            } else {
                                Text(option.rawValue)
                            }
                        }
                    }
                } label: {
                    HStack(spacing: 4) {
                        Image(systemName: "arrow.up.arrow.down")
                            .font(.caption)
                        Text(viewModel.sortOption.rawValue)
                            .font(.subheadline)
                    }
                    .padding(.horizontal, 12)
                    .padding(.vertical, 6)
                    .background(Color(.secondarySystemBackground))
                    .cornerRadius(16)
                }
            }
            .padding(.horizontal)
            .padding(.vertical, 8)
        }
    }

    private var taskList: some View {
        List {
            ForEach(viewModel.filteredTasks) { task in
                TaskRowView(task: task)
                    .contentShape(Rectangle())
                    .onTapGesture {
                        selectedTask = task
                    }
                    .listRowInsets(EdgeInsets(top: 6, leading: 16, bottom: 6, trailing: 16))
                    .listRowSeparator(.hidden)
                    .listRowBackground(Color.clear)
            }
            .onDelete { offsets in
                withAnimation {
                    viewModel.deleteTasks(at: offsets, in: viewModel.filteredTasks)
                }
            }
        }
        .listStyle(.plain)
    }

    private var emptyStateView: some View {
        VStack(spacing: 16) {
            Spacer()
            Image(systemName: viewModel.searchText.isEmpty ? "checkmark.circle" : "magnifyingglass")
                .font(.system(size: 64))
                .foregroundColor(.secondary.opacity(0.5))

            Text(viewModel.searchText.isEmpty ? emptyMessage : "No results found")
                .font(.headline)
                .foregroundColor(.secondary)

            if viewModel.searchText.isEmpty && viewModel.filterOption == .all {
                Button {
                    showingAddTask = true
                } label: {
                    Label("Add Your First Task", systemImage: "plus")
                        .font(.subheadline)
                        .padding(.horizontal, 20)
                        .padding(.vertical, 10)
                        .background(Color.accentColor)
                        .foregroundColor(.white)
                        .cornerRadius(20)
                }
            }
            Spacer()
        }
        .frame(maxWidth: .infinity)
    }

    private var emptyMessage: String {
        switch viewModel.filterOption {
        case .all: return "No tasks yet"
        case .active: return "No active tasks"
        case .completed: return "No completed tasks"
        case .overdue: return "No overdue tasks"
        }
    }
}

// MARK: - Stats Bar

struct StatsBarView: View {
    @EnvironmentObject var viewModel: TaskViewModel

    var body: some View {
        HStack(spacing: 0) {
            StatItem(value: viewModel.activeCount, label: "Active", color: .blue)
            Divider().frame(height: 30)
            StatItem(value: viewModel.completedCount, label: "Done", color: .green)
            Divider().frame(height: 30)
            StatItem(value: viewModel.overdueCount, label: "Overdue", color: .red)
        }
        .padding(.vertical, 10)
        .background(Color(.secondarySystemBackground))
    }
}

struct StatItem: View {
    let value: Int
    let label: String
    let color: Color

    var body: some View {
        VStack(spacing: 2) {
            Text("\(value)")
                .font(.title2.bold())
                .foregroundColor(color)
            Text(label)
                .font(.caption2)
                .foregroundColor(.secondary)
        }
        .frame(maxWidth: .infinity)
    }
}

// MARK: - Filter Chip

struct FilterChip: View {
    let title: String
    let isSelected: Bool
    let action: () -> Void

    var body: some View {
        Button(action: action) {
            Text(title)
                .font(.subheadline)
                .padding(.horizontal, 12)
                .padding(.vertical, 6)
                .background(isSelected ? Color.accentColor : Color(.secondarySystemBackground))
                .foregroundColor(isSelected ? .white : .primary)
                .cornerRadius(16)
        }
    }
}

// MARK: - Task Row

struct TaskRowView: View {
    let task: Task
    @EnvironmentObject var viewModel: TaskViewModel

    var body: some View {
        HStack(spacing: 12) {
            Button {
                withAnimation(.spring(response: 0.3)) {
                    viewModel.toggleCompletion(task)
                }
            } label: {
                Image(systemName: task.isCompleted ? "checkmark.circle.fill" : "circle")
                    .font(.title2)
                    .foregroundColor(task.isCompleted ? .green : .secondary)
            }
            .buttonStyle(.plain)

            VStack(alignment: .leading, spacing: 4) {
                Text(task.title)
                    .font(.body.weight(.medium))
                    .strikethrough(task.isCompleted)
                    .foregroundColor(task.isCompleted ? .secondary : .primary)
                    .lineLimit(2)

                if !task.description.isEmpty {
                    Text(task.description)
                        .font(.caption)
                        .foregroundColor(.secondary)
                        .lineLimit(1)
                }

                HStack(spacing: 8) {
                    PriorityBadge(priority: task.priority)

                    if let dueDate = task.dueDate {
                        HStack(spacing: 3) {
                            Image(systemName: task.isOverdue ? "exclamationmark.clock" : "clock")
                                .font(.caption2)
                            Text(dueDate.formatted(date: .abbreviated, time: .omitted))
                                .font(.caption2)
                        }
                        .foregroundColor(task.isOverdue ? .red : .secondary)
                    }
                }
            }

            Spacer()

            Image(systemName: "chevron.right")
                .font(.caption)
                .foregroundColor(.secondary.opacity(0.5))
        }
        .padding(12)
        .background(
            RoundedRectangle(cornerRadius: 12)
                .fill(Color(.systemBackground))
                .shadow(color: .black.opacity(0.06), radius: 4, x: 0, y: 2)
        )
        .opacity(task.isCompleted ? 0.7 : 1.0)
    }
}

// MARK: - Priority Badge

struct PriorityBadge: View {
    let priority: Priority

    var body: some View {
        HStack(spacing: 3) {
            Image(systemName: priority.icon)
                .font(.caption2)
            Text(priority.rawValue)
                .font(.caption2.weight(.medium))
        }
        .padding(.horizontal, 6)
        .padding(.vertical, 2)
        .background(badgeColor.opacity(0.15))
        .foregroundColor(badgeColor)
        .cornerRadius(6)
    }

    private var badgeColor: Color {
        switch priority {
        case .low: return .green
        case .medium: return .orange
        case .high: return .red
        }
    }
}

#Preview {
    TaskListView()
        .environmentObject(TaskViewModel())
}
