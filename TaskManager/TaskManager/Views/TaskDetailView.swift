import SwiftUI

struct TaskDetailView: View {
    @EnvironmentObject var viewModel: TaskViewModel
    @Environment(\.dismiss) private var dismiss

    let task: Task

    @State private var isEditing = false
    @State private var editedTitle = ""
    @State private var editedDescription = ""
    @State private var editedPriority: Priority = .medium
    @State private var editedHasDueDate = false
    @State private var editedDueDate = Date()
    @State private var showingDeleteAlert = false

    var body: some View {
        NavigationStack {
            ScrollView {
                VStack(alignment: .leading, spacing: 20) {
                    if isEditing {
                        editForm
                    } else {
                        detailView
                    }
                }
                .padding()
            }
            .navigationTitle(isEditing ? "Edit Task" : "Task Detail")
            .navigationBarTitleDisplayMode(.inline)
            .toolbar {
                ToolbarItem(placement: .cancellationAction) {
                    Button(isEditing ? "Cancel" : "Done") {
                        if isEditing {
                            isEditing = false
                        } else {
                            dismiss()
                        }
                    }
                }

                ToolbarItem(placement: .primaryAction) {
                    if isEditing {
                        Button("Save") {
                            saveChanges()
                            isEditing = false
                        }
                        .fontWeight(.semibold)
                        .disabled(editedTitle.trimmingCharacters(in: .whitespaces).isEmpty)
                    } else {
                        Menu {
                            Button {
                                prepareEdit()
                                isEditing = true
                            } label: {
                                Label("Edit", systemImage: "pencil")
                            }

                            Button {
                                withAnimation {
                                    viewModel.toggleCompletion(task)
                                }
                                dismiss()
                            } label: {
                                Label(
                                    task.isCompleted ? "Mark as Active" : "Mark as Completed",
                                    systemImage: task.isCompleted ? "arrow.uturn.backward.circle" : "checkmark.circle"
                                )
                            }

                            Divider()

                            Button(role: .destructive) {
                                showingDeleteAlert = true
                            } label: {
                                Label("Delete Task", systemImage: "trash")
                            }
                        } label: {
                            Image(systemName: "ellipsis.circle")
                        }
                    }
                }
            }
            .alert("Delete Task", isPresented: $showingDeleteAlert) {
                Button("Cancel", role: .cancel) {}
                Button("Delete", role: .destructive) {
                    viewModel.deleteTask(task)
                    dismiss()
                }
            } message: {
                Text("Are you sure you want to delete \"\(task.title)\"? This action cannot be undone.")
            }
        }
    }

    // MARK: - Detail View

    private var detailView: some View {
        VStack(alignment: .leading, spacing: 20) {
            // Completion status + title
            HStack(alignment: .top, spacing: 12) {
                Button {
                    withAnimation {
                        viewModel.toggleCompletion(task)
                    }
                    dismiss()
                } label: {
                    Image(systemName: task.isCompleted ? "checkmark.circle.fill" : "circle")
                        .font(.title)
                        .foregroundColor(task.isCompleted ? .green : .secondary)
                }
                .buttonStyle(.plain)

                Text(task.title)
                    .font(.title3.weight(.semibold))
                    .strikethrough(task.isCompleted)
                    .foregroundColor(task.isCompleted ? .secondary : .primary)
            }

            // Status badges
            HStack(spacing: 10) {
                PriorityBadge(priority: task.priority)

                if task.isCompleted {
                    Label("Completed", systemImage: "checkmark.circle.fill")
                        .font(.caption2.weight(.medium))
                        .padding(.horizontal, 6)
                        .padding(.vertical, 2)
                        .background(Color.green.opacity(0.15))
                        .foregroundColor(.green)
                        .cornerRadius(6)
                } else if task.isOverdue {
                    Label("Overdue", systemImage: "exclamationmark.triangle.fill")
                        .font(.caption2.weight(.medium))
                        .padding(.horizontal, 6)
                        .padding(.vertical, 2)
                        .background(Color.red.opacity(0.15))
                        .foregroundColor(.red)
                        .cornerRadius(6)
                }
            }

            Divider()

            // Description
            if !task.description.isEmpty {
                VStack(alignment: .leading, spacing: 6) {
                    Label("Description", systemImage: "text.alignleft")
                        .font(.subheadline.weight(.semibold))
                        .foregroundColor(.secondary)

                    Text(task.description)
                        .font(.body)
                }
            }

            // Dates
            VStack(alignment: .leading, spacing: 12) {
                Label("Dates", systemImage: "calendar")
                    .font(.subheadline.weight(.semibold))
                    .foregroundColor(.secondary)

                DetailRow(icon: "clock", label: "Created", value: task.createdAt.formatted(date: .long, time: .shortened))

                if let dueDate = task.dueDate {
                    DetailRow(
                        icon: task.isOverdue ? "exclamationmark.clock.fill" : "calendar.badge.clock",
                        label: "Due",
                        value: dueDate.formatted(date: .long, time: .shortened),
                        color: task.isOverdue ? .red : .primary
                    )
                } else {
                    DetailRow(icon: "calendar.badge.minus", label: "Due", value: "No due date")
                }
            }
        }
    }

    // MARK: - Edit Form

    private var editForm: some View {
        VStack(alignment: .leading, spacing: 20) {
            VStack(alignment: .leading, spacing: 8) {
                Text("Title")
                    .font(.subheadline.weight(.semibold))
                    .foregroundColor(.secondary)
                TextField("Task title", text: $editedTitle)
                    .textFieldStyle(.roundedBorder)
            }

            VStack(alignment: .leading, spacing: 8) {
                Text("Description")
                    .font(.subheadline.weight(.semibold))
                    .foregroundColor(.secondary)
                TextField("Add a description...", text: $editedDescription, axis: .vertical)
                    .textFieldStyle(.roundedBorder)
                    .lineLimit(3...6)
            }

            VStack(alignment: .leading, spacing: 8) {
                Text("Priority")
                    .font(.subheadline.weight(.semibold))
                    .foregroundColor(.secondary)
                Picker("Priority", selection: $editedPriority) {
                    ForEach(Priority.allCases, id: \.self) { p in
                        Label(p.rawValue, systemImage: p.icon).tag(p)
                    }
                }
                .pickerStyle(.segmented)
            }

            VStack(alignment: .leading, spacing: 8) {
                Toggle("Has due date", isOn: $editedHasDueDate.animation())
                if editedHasDueDate {
                    DatePicker("Due date", selection: $editedDueDate, displayedComponents: [.date, .hourAndMinute])
                        .datePickerStyle(.graphical)
                }
            }
        }
    }

    // MARK: - Helpers

    private func prepareEdit() {
        editedTitle = task.title
        editedDescription = task.description
        editedPriority = task.priority
        editedHasDueDate = task.dueDate != nil
        editedDueDate = task.dueDate ?? Calendar.current.date(byAdding: .day, value: 1, to: Date()) ?? Date()
    }

    private func saveChanges() {
        var updated = task
        updated.title = editedTitle.trimmingCharacters(in: .whitespaces)
        updated.description = editedDescription.trimmingCharacters(in: .whitespaces)
        updated.priority = editedPriority
        updated.dueDate = editedHasDueDate ? editedDueDate : nil
        viewModel.updateTask(updated)
    }
}

struct DetailRow: View {
    let icon: String
    let label: String
    let value: String
    var color: Color = .primary

    var body: some View {
        HStack(alignment: .top, spacing: 10) {
            Image(systemName: icon)
                .font(.subheadline)
                .foregroundColor(.secondary)
                .frame(width: 20)

            VStack(alignment: .leading, spacing: 2) {
                Text(label)
                    .font(.caption)
                    .foregroundColor(.secondary)
                Text(value)
                    .font(.subheadline)
                    .foregroundColor(color)
            }
        }
    }
}

#Preview {
    TaskDetailView(task: Task(
        title: "Design app wireframes",
        description: "Create mockups for all main screens.",
        dueDate: Calendar.current.date(byAdding: .day, value: 2, to: Date()),
        priority: .high
    ))
    .environmentObject(TaskViewModel())
}
