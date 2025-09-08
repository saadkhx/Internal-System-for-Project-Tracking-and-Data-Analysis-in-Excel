
=========================================================================
Project: Project Tracking System with User Permissions in Excel using VBA
========================================================


Project Description
This project aims to create a comprehensive project tracking system for a abaja contracting company_abha using Excel and VBA. The system features user permission management, where each user is granted specific permissions based on their role (e.g., Data Entry, FollowUp, GIS, View, Admin). Access to sheets and functionalities is controlled based on these permissions.




=========================================================================
Key Features
============

Secure Login Interface:

Requires users to enter a username and password to access the system.

Validates login credentials using the UsernameTbl table.

Permission Management:

Grants different permissions based on the user's role.

Shows or hides sheets and functionalities based on the granted permissions.

Project Tracking:

Allows tracking of projects through dedicated sheets (e.g., Main Page, UPDATED STATUS, GIS Report).

Users can view and update project statuses based on their permissions.

Logout Functionality:

Allows users to log out and hide all sheets except the login interface.

Automatically clears the username and password fields after logout.

Sheet Protection:

Sheets are password-protected to prevent unauthorized modifications.
Password:"abaja123"



=========================================================================
System Requirements
===================

Excel Software:

Microsoft Excel must be installed (preferably version 2010 or later).

Enable Macros:

Macros must be enabled to use the system.

To enable:

Go to File > Options > Trust Center > Trust Center Settings.

Select Macro Settings and choose Enable all macros.

User Table (UsernameTbl):

The file must contain a table named UsernameTbl with the following columns:

Username (first column).

Password (second column).

Permission (third column).



=========================================================================
Usage Instructions
==================


Open the File:

Open the Excel file and click Enable Content to enable macros.

Login:

Enter the username: "admin01"

Enter the password: "12345"


Click the "Login" button or use the designated login macro.

Access Sheets:

After logging in, the sheets permitted for the user will be displayed.

Logout:

Click the "Logout" button to hide all sheets and return to the login interface.



=========================================================================
File Structure
==============


Login Interface (LoginSheet):

Contains cells for entering the username (G10) and password (G12).

User Table (UsernameTbl):

Contains user data and permissions.

Main Page (Main Page):

The main sheet for users with Data Entry permissions.

Follow-Up sheet (Wo FollowUp):

A sheet for users with FollowUp permissions to track projects that inprogress.

GIS Reports (GIS Report):

GIS reports for users with GIS permissions.

Dashboard (Dashboard):

An overview of data for users with View permissions.

In-Progress Dashboard (InProgressDashboard):

Displays projects that are still in progress.

Completed Dashboard (ExcutedDashboard):

Displays completed projects.

Main Tables (Tables):

The main data tables.

Search Box (SearchBox):

A search functionality for data.

In-Progress Projects (InProgress):

A list of projects still in progress.

Completed Projects (Excuted):

A list of completed projects.

User Management (Username and Password):

User management for administrators (Admin).


=========================================================================
How to Modify the File
======================


Add Users:

Add new users to the UsernameTbl table with the appropriate permissions.

Modify Permissions:

Edit the third column in the UsernameTbl table to change user permissions.

Change Password:

Modify the value of the UNPROTECT_PASSWORD constant in the VBA code to update the password.


=========================================================================
Important Notes
===============


File Protection:

It is recommended to protect the file with a password to prevent unauthorized modifications.

To protect the file:

Go to File > Info > Protect Workbook > Encrypt with Password.

Backup:

It is recommended to save a backup of the file before making any modifications.




=========================================================================
Developer
=========


This project was developed by [saad khalid].
For inquiries or technical support, please contact: [saadibrahim_1995@hotmail.com].

