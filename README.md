# SPFx List Form

## Summary

A SharePoint Framework (SPFx) web part that renders dynamic-style forms with bidirectional SharePoint integration. This solution parses JSON form definitions, displays them in SharePoint with a modern UI, and enables both creating new items and editing existing items in SharePoint lists.

**Technology Stack:**
- SPFx 1.21.1 (SharePoint Framework)
- React + TypeScript
- Fluent UI (Microsoft UI components)
- PnP JS library for SharePoint operations
- SCSS modules for styling

## Key Features

- ✅ **Multi-page form support** with navigation
- ✅ **Multiple field types**: text, number, date, choice, boolean, people picker, email, URL, and more
- ✅ **Bidirectional SharePoint integration**: Read existing items and write new/updated data
- ✅ **Client-side field validation** with error handling
- ✅ **Responsive layouts** with configurable columns
- ✅ **Read-only mode** for displaying data without editing
- ✅ **Fluent UI integration** for consistent SharePoint look and feel

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- SharePoint Online
- Microsoft Teams

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

- Node.js LTS version (v18 or v20 recommended)
- SharePoint Online tenant
- SharePoint Framework development environment set up
- Gulp CLI installed globally: `npm install -g gulp-cli`

## Solution Architecture

The project follows a clear separation of concerns with three main layers:

### 1. Services Layer ([`src/services/`](src/services/))
- **[`FormParserService.ts`](src/services/FormParserService.ts)**: Parses Lightning Forms JSON and fetches SharePoint items
- **[`FormSubmissionService.ts`](src/services/FormSubmissionService.ts)**: Handles form validation and SharePoint list submission

### 2. Components Layer ([`src/webparts/lightningFormViewer/components/`](src/webparts/lightningFormViewer/components/))
- **[`LightningFormViewer.tsx`](src/webparts/lightningFormViewer/components/LightningFormViewer/LightningFormViewer.tsx)**: Main form component with lifecycle management
- **[`FieldRenderer.tsx`](src/webparts/lightningFormViewer/components/FieldRenderer/FieldRenderer.tsx)**: Individual field rendering by type

### 3. Type Definitions
- **[`ILightningForm.ts`](src/webparts/lightningFormViewer/components/Types/ILightningForm.ts)**: TypeScript interfaces for all data structures

## WebPart Configuration Properties

Configure these properties through the SharePoint property pane:

### Form Configuration
| Property | Type | Description |
|----------|------|-------------|
| `formJson` | string | Lightning Forms JSON definition describing form structure, pages, sections, and fields |
| `readOnly` | boolean | Display form in read-only mode (view-only, no editing) |
| `showSubmit` | boolean | Control submit button visibility |

### Data Source Properties
| Property | Type | Description |
|----------|------|-------------|
| `sourceList` | string | SharePoint list name to read existing data from |
| `itemId` | number | Specific list item ID to load for editing existing items |
| `targetList` | string | SharePoint list name where submissions are saved |

**Example JSON Format:** See [`example-form.json`](example-form.json) for the required JSON structure.

## Minimal Path to Awesome

### 🚀 Quick Start (Development)

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd SPGenericForm_Mac
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Trust the development certificate** (first time only)
   ```bash
   gulp trust-dev-cert
   ```

4. **Start local development server**
   ```bash
   gulp serve
   ```
   This will open the SharePoint Workbench in your browser at `https://localhost:4321/temp/workbench.html`

5. **Add the web part to the page**
   - Click the "+" icon to add a web part
   - Search for "sp-lightning-form3"
   - Configure the properties in the property pane

### 📦 Build for Production

1. **Clean previous builds**
   ```bash
   gulp clean
   ```

2. **Bundle the solution**
   ```bash
   gulp bundle --ship
   ```

3. **Package the solution**
   ```bash
   gulp package-solution --ship
   ```
   
   This creates a `.sppkg` file in the `sharepoint/solution/` folder.

### 🚀 Deploy to SharePoint

1. **Upload the package**
   - Navigate to your SharePoint App Catalog (e.g., `https://yourtenant.sharepoint.com/sites/appcatalog`)
   - Go to "Apps for SharePoint"
   - Drag and drop the `.sppkg` file from `sharepoint/solution/`
   - Click "Deploy" in the confirmation dialog

2. **Add to a SharePoint site**
   - Navigate to your target SharePoint site
   - Go to "Site Contents" → "Add an app"
   - Find "sp-lightning-form-3" and click "Add"

3. **Add web part to a page**
   - Edit a page or create a new one
   - Click "+" to add a web part
   - Search for "sp-lightning-form3"
   - Configure the properties:
     - Add your Lightning Forms JSON in `formJson`
     - Set `targetList` to your destination list name
     - (Optional) Set `sourceList` and `itemId` to load existing data

### 🔧 Troubleshooting

**Common Issues:**
- **Certificate errors**: Run `gulp trust-dev-cert` again
- **Port conflicts**: Check if port 4321 is already in use
- **Build errors**: Delete `node_modules` and run `npm install` again
- **Permission errors**: Ensure you have site collection admin rights for deployment

### 📋 Development Commands

```bash
npm install          # Install dependencies
gulp serve          # Start dev server with live reload
gulp clean          # Clean build artifacts
gulp build          # Build the project
gulp bundle         # Bundle for development
gulp bundle --ship  # Bundle for production (minified)
gulp package-solution        # Package for development
gulp package-solution --ship # Package for production
gulp trust-dev-cert # Trust local SSL certificate
```

## Project Structure

```
SPGenericForm_Mac/
├── src/
│   ├── services/                    # Business logic layer
│   │   ├── FormParserService.ts     # Parse Lightning Forms JSON
│   │   └── FormSubmissionService.ts # Submit to SharePoint
│   └── webparts/
│       └── lightningFormViewer/
│           ├── components/          # React components
│           │   ├── LightningFormViewer/  # Main form component
│           │   ├── FieldRenderer/        # Field type renderer
│           │   └── Types/                # TypeScript interfaces
│           └── LightningFormViewerWebPart.ts  # Web part definition
├── config/                          # SPFx configuration
├── example-form.json               # Sample form JSON
└── PROJECT_STRUCTURE.md            # Detailed documentation
```

**📖 For detailed documentation**, see [`PROJECT_STRUCTURE.md`](PROJECT_STRUCTURE.md)

## Version History

| Version | Date | Comments |
|---------|------|----------|
| 1.0.0 | 2026 | Initial release with Lightning Forms support |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

## Blogpost
https://skywalker3171.wordpress.com/2026/04/03/building-a-configurable-generic-form-viewer-for-sharepoint

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft Teams](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/build-for-teams-overview)
- [PnP JS Documentation](https://pnp.github.io/pnpjs/)
- [Fluent UI React Components](https://developer.microsoft.com/en-us/fluentui)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp)

---

**💡 Pro Tip:** Always read [`PROJECT_STRUCTURE.md`](PROJECT_STRUCTURE.md) at the beginning of any development work to understand the full codebase architecture!
