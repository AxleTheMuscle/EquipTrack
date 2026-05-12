Project Specification: EquipTrack Events & Mother Page
1. Overview
Implement a relational event tracking system that allows users to create "Events" (projects) with specific inventory needs. The system must cross-reference the main inventory, update item statuses to "Deployed" upon reservation, and generate dynamic tracking pages for each project.
2. Data Architecture (Google Sheets)
The system requires two new tabs to be created in the primary Google Sheet.
Tab: Events (The Project Registry)
Column
Type
Description
Event ID
String
Unique ID (e.g., EVT-1715412345)
Event Name
String
Name of the project
PIC
String
Person in Charge
Date
Date
Scheduled date of the event
Slug
String
URL-friendly name (e.g., annual-gala-2026)
Status
String
Active, Completed, or Archived
Export to Sheets
Tab: Event_Items (The Junction/Bridge)
Column
Type
Description
Event ID
String
Foreign Key linking to Events tab
Asset Tag
String
The specific ID from Main Inventory
Category
String
Item category (for quantity-based requests)
Qty
Number
Number of items requested
Status
String
Reserved, Loaded (Packed), or Returned
Export to Sheets

3. Core Logic Requirements
A. Inventory Cross-Referencing
	•	Real-time Conflict Check: When a user enters an Asset Tag during event creation, the system must check the Event_Items sheet. If that tag is already linked to an Active event, return a warning: ⚠ Item currently reserved for [Event Name].
	•	Hard Reservation: Upon saving an event, the Status column in the Main Inventory sheet for all specified Asset Tags must be updated to "Deployed".
B. The Mother Tracking Page (Dynamic Rendering)
The application must handle a URL parameter (e.g., ?event=slug-name).
	•	External View: If the slug exists, serve a dedicated, mobile-optimized checklist.
	•	Functionality: Users on this page can toggle the status of items from "Reserved" to "Loaded" (marking them as physically packed/on-site).

4. Frontend Requirements (equiptrack_V2_2.html)
Sidebar & Navigation
	•	Add an "Events" button to the sidebar.
	•	Clicking this button hides other panels and displays the Events Panel.
Events Panel
	•	Table View: List all events with columns: Name, PIC, Date, and a "Manage" button.
	•	Create Button: Opens a modal to define a new project.
Event Creation Modal
	•	Inputs for Event Name, PIC, and Date.
	•	Dynamic Item List: A UI section where users can add multiple rows. Each row allows input for an Asset Tag or Category.
	•	Live Validation: Trigger a background Apps Script function checkInventoryConflict(tag) on input change.

5. Script Functions (.gs file)
	1	createEvent(eventObj, itemsArray):
	◦	Appends to Events and Event_Items.
	◦	Updates Main Inventory status.
	2	getEventData(slug):
	◦	Retrieves event details and associated items for the "Mother Page" view.
	3	updateEventItemStatus(eventId, tag, newStatus):
	◦	Updates the status in Event_Items only (e.g., from "Reserved" to "Loaded").
	4	doGet(e) Update:
	◦	Modify the existing doGet to check for e.parameter.event and serve the appropriate HTML/Template.

6. Constraints & Safety
	•	Non-Destructive: The "Main Inventory" sheet must never have rows deleted or columns rearranged. Only the Status and Last Updated columns should be modified.
	•	Unique Slugs: Ensure slugs are unique by appending a short random string or timestamp.
