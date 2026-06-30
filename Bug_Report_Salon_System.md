# Bug Report: Salon Management System

This document outlines the bugs identified, tracked, and resolved during the core development sprints of the Salon Management System.

## Sprint 1: Core Architecture, Authentication & Basic APIs
**Focus Area**: System Setup, Database Initialization (SQLite), User Authentication (JWT/Bcrypt), and Role-Based User Management.

| Bug ID | Feature | Description | Severity | Status | Resolution / Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **BUG-101** | User Authentication | **JWT Signature Invalid**: Attempting to login intermittently fails with an invalid signature error. | High | **Closed** | Mismatched secret key across different environments. Consolidated `JWT_SECRET` parsing into a single centralized config loader. |
| **BUG-102** | Database Connectivity | **SQLite `SQLITE_BUSY` Error**: Seeding multiple services or bulk adding initial users concurrently throws database lock errors. | Medium | **Closed** | Implemented connection pooling/queuing to handle concurrent write operations sequentially in SQLite environment. |
| **BUG-103** | User Registration | **Missing Schema Validation**: API returns a `500 Internal Server Error` instead of `400 Bad Request` when a user attempts to register with an already existing email. | Medium | **Closed** | Added error handling to catch `SQLITE_CONSTRAINT_UNIQUE` errors on the email column and return appropriate JSON messages. |
| **BUG-104** | Role Management | **Admin Access Leak**: Users without the 'Admin' role could access the `GET /api/admin/system-logs` endpoint. | Critical | **Closed** | Added `verifyAdmin` middleware to all endpoints nested under the `/api/admin/*` route pattern. |
| **BUG-105** | UI/UX Integration | **Form Reset Failure**: On successful signup, the user registration form field values were not being cleared on the frontend. | Low | **Closed** | Added state reset `setFormData(initialState)` in the React component's success handler. |

---

## Sprint 2: Booking Engine, Dashboards & Localization
**Focus Area**: Dynamic Booking Engine, Role-based Dashboards (Admin/User/Stylist), Payment Flows, and Currency Localization (USD to INR).

| Bug ID | Feature | Description | Severity | Status | Resolution / Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **BUG-201** | Booking Engine | **Past Dates Selectable**: The frontend date picker allows users to select appointment dates in the past. | High | **Closed** | Added `minDate={new Date()}` prop to the calendar component and implemented a backend check to reject past Unix timestamps. |
| **BUG-202** | Currency Localization | **Inconsistent Currency Symbols**: Some views in the User Dashboard and Payment Flow display `$`, while the rest of the application displays `₹`. | Medium | **Closed** | Replaced all hardcoded string `$${price}` templates with a global currency formatter utility function `formatCurrency(amount, 'INR')`. |
| **BUG-203** | Booking Engine | **Concurrency Double Booking**: A race condition permits two users submitting an appointment query simultaneously to book the exact same timeslot for a limited-capacity service. | Critical | **Closed** | Wrapped booking insert in a database transaction checking `SELECT COUNT` for the time slot before inserting. |
| **BUG-204** | Dashboard View | **Orphaned Bookings Unhandled**: Admin dashboard crashes or shows broken rows when filtering bookings if the associated user account was deleted. | Medium | **Closed** | Updated SQL queries with `LEFT JOIN` on users and added fallback UI elements for deleted user profiles ("Unknown User"). |
| **BUG-205** | Frontend Navigation | **Stale Token Handling**: After JWT expiration, navigating protected routes displays blank components without redirecting to the login page. | Medium | **Closed** | Implemented Axios interceptors to catch `401 Unauthorized` responses and dispatch a global logout action, clearing localStorage. |
| **BUG-206** | UI/UX Integration | **Mobile View Overflow**: Service configuration table on the Admin Dashboard overflows off-screen on devices smaller than 480px. | Low | **Closed** | Converted the table container to `overflow-x-auto` to allow horizontal scrolling on mobile views. |

> Note: All high and critical severity bugs listed above were addressed and verified as resolved via regression testing before sprint sign-offs. The system currently passes all integrated tests.
