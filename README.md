# Internal Operations Portal

A comprehensive internal operations portal for company management, including employee directory, leave management, and task tracking functionalities.

## Features

- **Employee Directory**: Manage employee information and organizational structure
- **Leave Management**: Handle employee leave requests and approvals
- **Task Tracker**: Track and manage tasks across teams
- **Announcements**: Share company-wide announcements and updates

## Prerequisites

- .NET 6.0 or later
- SQL Server (for database)
- Visual Studio 2022 or VS Code (recommended)

## Getting Started

1. Clone the repository
   ```
   git clone [your-repo-url]
   ```
2. Open the solution in Visual Studio or your preferred IDE
3. Restore NuGet packages
4. Update the connection strings in `appsettings.json`
5. Run database migrations (if applicable)
6. Build and run the solution

## Project Structure

- `/Announcements` - Announcement management module
- `/EmployeeDirectory` - Employee information and directory
- `/LeaveManagementManager` - Leave request and approval system
- `/TaskTracker` - Task management and tracking

## Contributing

1. Fork the repository
2. Create your feature branch (`git checkout -b feature/AmazingFeature`)
3. Commit your changes (`git commit -m 'Add some AmazingFeature'`)
4. Push to the branch (`git push origin feature/AmazingFeature`)
5. Open a Pull Request

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details
