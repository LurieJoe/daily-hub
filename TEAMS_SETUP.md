# Setting Up Teams Integration for Daily Hub

Follow these steps to create an Azure app so Daily Hub can read and respond to your Teams chats.

---

## Step 1: Open Azure Portal

1. Open your web browser
2. Go to: **https://portal.azure.com**
3. Sign in with your Microsoft work account (same one you use for Teams)

---

## Step 2: Find App Registrations

1. In the search bar at the very top, type: **App registrations**
2. Click on **App registrations** in the results (it has a blue cube icon)

---

## Step 3: Create a New App

1. Click the **+ New registration** button at the top
2. You'll see a form. Fill it out:

   **Name:** `Agent Hub Teams Monitor`
   
   **Who can use this?** Select: **Accounts in this organizational directory only**
   
   **Redirect URI:** Leave this empty (don't touch it)

3. Click the blue **Register** button at the bottom

---

## Step 4: Copy Your App ID

You'll see a page with your new app's details.

1. Look for **Application (client) ID** — it looks like: `12345678-1234-1234-1234-123456789abc`
2. Click the **copy icon** next to it (two overlapping squares)
3. **Save this somewhere** — you'll need it later

---

## Step 5: Add Redirect URI (for Authorization Code Flow)

1. On the left sidebar, click **Authentication**
2. Click **+ Add a platform**
3. Choose **Web**
4. In the **Redirect URIs** box, enter: `http://localhost:8888/callback`
5. Click **Configure** at the bottom
6. Scroll down to **Advanced settings**
7. Find **Allow public client flows**
8. Toggle it to **Yes**
9. Click **Save** at the top

---

## Step 6: Add Permissions for Teams Chat

1. On the left sidebar, click **API permissions**
2. You'll see "User.Read" already there — that's fine
3. Click **+ Add a permission**
4. Click **Microsoft Graph** (the big tile)
5. Click **Delegated permissions**
6. In the search box, type: **Chat.Read**
7. Check the box next to **Chat.Read**
8. In the search box, type: **Chat.ReadWrite**
9. Check the box next to **Chat.ReadWrite**
10. Click **Add permissions** at the bottom

---

## Step 7: Request Admin Approval (If Needed)

1. You should see your permissions list now with "User.Read", "Chat.Read", and "Chat.ReadWrite"
2. If you see yellow warning triangles that say **"Not granted for..."**:
   - Click **Grant admin consent for [Your Company]** button
   - If you don't have that button, contact your IT admin and share:
     - App name: **Agent Hub Teams Monitor**
     - App ID: **[the ID you copied]**
     - Permissions needed: **Chat.Read, Chat.ReadWrite**
     - Why: "Personal desktop app to monitor and triage Teams messages"

---

## Step 8: Update Daily Hub

1. Open your `.env` file in the Daily Hub folder
2. Add this line (replace with YOUR app ID):

   ```
   TEAMS_CLIENT_ID=12345678-1234-1234-1234-123456789abc
   ```

3. Save the file

---

## Step 9: Enable Teams in Daily Hub

Come back and tell me when you've done steps 1-8, and I'll help you uncomment the Teams code and test it!

---

## What This Does

- **Chat.Read** = Daily Hub can see your Teams chats
- **Chat.ReadWrite** = Daily Hub can send replies (auto-triage feature)
- **Device code flow** = You'll login once by visiting a URL and entering a code
- **Public client** = No secrets needed (safe for desktop apps)

This is YOUR app in YOUR tenant, so it won't get blocked by Conditional Access like Microsoft's apps do.
