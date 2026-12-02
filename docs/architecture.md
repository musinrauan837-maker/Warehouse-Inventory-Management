
# Warehouse Inventory Management System
## Architecture Description — Laboratory Work №8

### 1. Project Overview

Warehouse Inventory Management System is a web-based application designed to manage warehouse equipment and inventory.

The system allows users to view equipment, monitor stock levels, register incoming and outgoing stock movements, and track operation history.

### 2. Technologies

- Python
- Flask
- SQLite
- HTML
- CSS
- JavaScript
- Bootstrap
- Chart.js
- Werkzeug Security

### 3. System Architecture

The application uses a three-layer architecture:

1. Presentation Layer
   - HTML templates
   - CSS styles
   - JavaScript
   - Bootstrap interface
   - Dashboard and charts

2. Application Layer
   - Flask routes
   - User authentication
   - Role-based access control
   - Equipment management
   - Stock movement processing
   - Input validation

3. Data Layer
   - SQLite database
   - Users table
   - Equipment table
   - Movements table

### 4. Database Structure

#### Users
Stores user accounts, password hashes and roles.

#### Equipment
Stores equipment names, categories, quantities, minimum stock levels, units and locations.

#### Movements
Stores incoming and outgoing stock operations, quantities, comments, usernames and timestamps.

### 5. Authentication and Security

- User authentication through login and password.
- Password hashing using Werkzeug.
- Session-based authentication.
- Two roles: Admin and User.
- Admin-only operations are protected on the server.
- Input validation for warehouse operations.
- Stock quantity cannot become negative.

### 6. Main System Functions

- User login and logout.
- Equipment management.
- Adding, editing and deleting equipment.
- Incoming stock operations.
- Outgoing stock operations.
- Stock movement history.
- Low-stock monitoring.
- Dashboard statistics.
- Search and Excel export.
- Russian and Kazakh language support.
- Light and dark themes.

### 7. Database Transactions

SQLite transactions are used when processing stock movements.

The application checks available quantity before completing an outgoing operation. If an operation fails, the database transaction must be rolled back to prevent inconsistent data.

### 8. Potential Failure Scenarios

1. Database connection failure:
   The application cannot retrieve or update inventory information.

2. Unauthorized access:
   An unauthenticated user attempts to access a protected page.

3. Insufficient stock:
   A user attempts to remove more equipment than is available.

4. Invalid input:
   A user submits missing or invalid equipment information.

5. Database transaction failure:
   An error occurs while processing a stock movement.

### 9. Integration Testing Plan

The following components will be tested:

- Flask application and SQLite database.
- Authentication and session management.
- Equipment management and database operations.
- Stock movement processing and transaction rollback.
- REST API and database integration.
- Role-based access control.

### 10. Conclusion

The system uses Flask and SQLite to provide warehouse inventory management.

Laboratory Work №8 will extend the existing application with REST API integration tests, database tests, load testing, security testing, automated pytest tests and GitHub Actions CI/CD.
