# Adoption Arcade

Adoption Arcade is a **Microsoft Teams application** designed to help
organizations discover, share, and adopt AI solutions such as prompts,
agents, and use cases.

The platform provides a collaborative hub where employees can:

-   Discover **AI prompts for Copilot**
-   Browse and launch **AI agents**
-   Share **real-world AI use cases**
-   Comment and collaborate on ideas
-   Identify **official curated content** from administrators

The application stores production data in **SharePoint lists and
document libraries**, accessed through **Microsoft Graph using app-only
authentication**.

<img width="1628" height="1037" alt="Screenshot 2026-03-06 at 12 20 49 PM" src="https://github.com/user-attachments/assets/3352225f-f745-4175-bbe5-7fd8dce55c0d" />


------------------------------------------------------------------------

# Architecture

Adoption Arcade uses a **three-layer architecture**:

    Teams Client (React + Fluent UI)
              │
              │ REST API
              ▼
    Node.js Backend (Express)
              │
              │ Microsoft Graph
              ▼
    SharePoint Lists + Document Library

## Frontend (Teams Tab)

Location:

    src/Tab/

Technologies:

-   React
-   Fluent UI
-   Microsoft Teams Toolkit

Responsibilities:

-   Rendering UI
-   Search & filtering
-   Form submissions
-   Calling backend APIs
-   Displaying prompts, agents, and use cases

------------------------------------------------------------------------

## Backend API

Location:

    src/server/

Responsibilities:

-   Microsoft Graph integration
-   SharePoint data access
-   authentication via Azure AD
-   attachments and screenshots upload
-   business logic

Key endpoints:

    /api/prompts
    /api/agents
    /api/usecases
    /api/usecases/:id/comments
    /api/config

------------------------------------------------------------------------

## SharePoint Data Layer

All persistent data is stored in SharePoint.

### Lists

  List              Purpose
  ----------------- ------------------------
  Prompts           Prompt library
  Agents            AI agent directory
  UseCases          Submitted AI use cases
  UseCaseComments   Comments on use cases
  AdminSettings     Configuration values

### Document Library

  Library       Purpose
  ------------- ---------------------------
  Attachments   Screenshots, icons, files

Folder structure:

    Attachments/
       Agents/
          {agentId}/
             icon.png
             Screenshots/
             Attachments/
       Prompts/
       UseCases/

------------------------------------------------------------------------

# SharePoint Provisioning

The repository includes an automated provisioning script.

Script:

    infra/sharepoint/provision.sh

This script creates:

-   SharePoint lists
-   required columns
-   attachments document library
-   default admin settings

Run provisioning:

    ./infra/sharepoint/provision.sh "<SITE_URL>"

Example:

    ./infra/sharepoint/provision.sh "https://contoso.sharepoint.com/sites/AdoptionArcade"

Provisioning is **safe to run multiple times**.

------------------------------------------------------------------------

# Azure Configuration

Create an **Azure App Registration**.

Required Microsoft Graph permissions:

    Sites.ReadWrite.All
    Files.ReadWrite.All

Grant **Admin Consent**.

------------------------------------------------------------------------

# Environment Variables

Create a `.env` file:

    TENANT_ID=<azure tenant id>
    CLIENT_ID=<app registration client id>
    CLIENT_SECRET=<client secret>

    SITE_URL=https://contoso.sharepoint.com/sites/AdoptionArcade

    DATA_PROVIDER=sharepoint
    PORT=3978

------------------------------------------------------------------------

# Running the Project

Install dependencies:

    npm install

Build:

    npm run build

Run server:

    npm start

Expected startup logs:

    [prompts] Data provider: sharepoint
    [agents] mounted
    [usecases] mounted
    Server listening on port 3978

Launch in Teams Toolkit:

    F5

------------------------------------------------------------------------

# API Endpoints

## Prompts

    GET    /api/prompts
    POST   /api/prompts
    PUT    /api/prompts/:id
    DELETE /api/prompts/:id

## Agents

    GET    /api/agents
    POST   /api/agents
    PUT    /api/agents/:id
    DELETE /api/agents/:id
    POST   /api/agents/:id/screenshots
    POST   /api/agents/:id/attachments

## Use Cases

    GET    /api/usecases
    POST   /api/usecases
    PUT    /api/usecases/:id
    DELETE /api/usecases/:id
    POST   /api/usecases/:id/vote

## Comments

    GET  /api/usecases/:id/comments
    POST /api/usecases/:id/comments

## Configuration

    GET /api/config

Response example:

    {
      "providerMode": "sharepoint",
      "dataProvider": "sharepoint"
    }

------------------------------------------------------------------------

# Attachments

Files are stored in the SharePoint **Attachments** library.

Examples:

    Attachments/Agents/1/icon.png
    Attachments/Agents/1/Screenshots/image1.png
    Attachments/Agents/1/Attachments/file.pdf

Metadata stored in SharePoint fields:

    IconUrl
    ScreenshotUrls
    AttachmentUrls

------------------------------------------------------------------------

# Official Content

Admins can mark content as **official**.

SharePoint field:

    IsOfficial

Used for:

-   recommended prompts
-   verified agents
-   curated use cases

------------------------------------------------------------------------

# Local vs SharePoint Mode

## Local mode

    DATA_PROVIDER=local

Uses in-memory storage for development.

## SharePoint mode

    DATA_PROVIDER=sharepoint

Uses SharePoint lists via Graph.

------------------------------------------------------------------------

# Troubleshooting

### Port already in use

    Error: EADDRINUSE :::3979

Find process:

    lsof -i :3979
    kill -9 <pid>

------------------------------------------------------------------------

### Token expired

    InvalidAuthenticationToken

Restart server or regenerate token.

------------------------------------------------------------------------

### Field not recognized

Re-run provisioning:

    ./infra/sharepoint/provision.sh "<SITE_URL>"

------------------------------------------------------------------------

### LinkTitle read-only error

SharePoint requires writing to:

    Title

Not:

    LinkTitle

------------------------------------------------------------------------

# Roadmap

Planned improvements:

-   AI usage analytics
-   prompt ranking
-   agent telemetry
-   admin moderation dashboard
-   semantic search

------------------------------------------------------------------------

# Maintainer

**Erik Montes**

Microsoft Teams AI Adoption Engineering
