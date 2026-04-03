# Project Structure Documentation

This is a SharePoint Framework (SPFx) web part project that renders dynamic Generic-style forms with the ability to load existing items from SharePoint lists. The solution provides a configurable form viewer that can parse Generic Forms JSON exports, display them in SharePoint, and submit data back to SharePoint lists.

## WebPart Properties

The Generic Form Viewer web part exposes the following properties through the SharePoint property pane. These properties can be configured by page editors to customize the form's behavior and data sources.

### Form Configuration

| Property | Type | Description |
|----------|------|-------------|
| `formJson` | `string` | The complete Generic Forms JSON definition that describes the form structure, pages, sections, and fields. This JSON export comes from Generic Forms and defines what the form will look like and how it behaves. |
| `readOnly` | `boolean` | Controls whether the form is displayed in read-only mode. When enabled, all fields are disabled and cannot be edited, useful for displaying existing data without allowing modifications. |
| `showSubmit` | `boolean` | Controls the visibility of the submit button. When disabled, the form can be viewed and edited but cannot be submitted, useful for draft or preview modes. |

For a better idea of the json format required in the webpart property, please refer to .\example-form.json

### Data Source Properties

| Property | Type | Description |
|----------|------|-------------|
| `sourceList` | `string` | The name of the SharePoint list to read existing data from. When combined with `itemId`, the form will load and display data from a specific list item. |
| `itemId` | `number` | The ID of a specific SharePoint list item to load into the form. This enables editing existing items rather than always creating new ones. When provided, the form fetches the item from `sourceList` and pre-populates all matching fields. |

### Data Submission Properties

| Property | Type | Description |
|----------|------|-------------|
| `targetList` | `string` | The name of the SharePoint list where form submissions will be saved. This is where new items are created or existing items (specified by `itemId`) are updated when the form is submitted. |

**Note:** All properties are defined in the [`IGenericFormViewerWebPartProps`](src/webparts/genericFormViewer/GenericFormViewerWebPart.ts:14) interface and configured through the property pane defined in [`GenericFormViewerWebPart.ts`](src/webparts/genericFormViewer/GenericFormViewerWebPart.ts:23).

## Core Entry Point

### [`src/index.ts`](src/index.ts)
Entry point file required by the TypeScript compiler in the root of the `/src` directory. This file is typically empty but must exist for SPFx projects to compile correctly.

## Services Layer

### [`src/services/FormParserService.ts`](src/services/FormParserService.ts)
Handles parsing of Generic Forms JSON exports and fetching SharePoint list items. Contains the [`FormParserService`](src/services/FormParserService.ts:4) class with methods: [`fetchItemById()`](src/services/FormParserService.ts:13) to retrieve SharePoint list items by ID, [`parseFormDefinition()`](src/services/FormParserService.ts:46) to convert Generic Forms JSON into the internal form structure, and private helper methods to parse pages, sections, and fields with field type normalization.

### [`src/services/FormSubmissionService.ts`](src/services/FormSubmissionService.ts)
Manages form submission to SharePoint lists and field validation. Implements the [`FormSubmissionService`](src/services/FormSubmissionService.ts:4) class featuring [`submitToSharePointList()`](src/services/FormSubmissionService.ts:6) to save form responses, [`mapFormDataToSharePointColumns()`](src/services/FormSubmissionService.ts:28) for intelligent field type mapping (text, number, date, person, choice, etc.), and [`validateField()`](src/services/FormSubmissionService.ts:126) for client-side field validation with email and number format checks.

## Web Part Definition

### [`src/webparts/genericFormViewer/GenericFormViewerWebPart.ts`](src/webparts/genericFormViewer/GenericFormViewerWebPart.ts)
Main web part class extending [`BaseClientSideWebPart`](src/webparts/genericFormViewer/GenericFormViewerWebPart.ts:23). Defines the [`IGenericFormViewerWebPartProps`](src/webparts/genericFormViewer/GenericFormViewerWebPart.ts:14) interface for web part properties (formJson, readOnly, targetList, sourceList, itemId). Initializes the PnPjs library, renders the React component, and configures the property pane with form settings and data source options for loading existing SharePoint items.

### [`src/webparts/genericFormViewer/GenericFormViewerWebPart.manifest.json`](src/webparts/genericFormViewer/GenericFormViewerWebPart.manifest.json)
SPFx web part manifest file defining the web part's unique ID (`b926fc7a-84d0-4cb5-b6f8-b4158ef5b098`), alias, supported hosts (SharePoint, Teams), theme variant support, and preconfigured entry with default title "sp-generic-form3" in the Advanced group.

## React Components

### [`src/webparts/genericFormViewer/components/IGenericForm.ts`](src/webparts/genericFormViewer/components/IGenericForm.ts)
TypeScript interfaces defining the form data structure. Includes [`IGenericFormDefinition`](src/webparts/genericFormViewer/components/IGenericForm.ts:1), [`IFormPage`](src/webparts/genericFormViewer/components/IGenericForm.ts:9), [`IFormSection`](src/webparts/genericFormViewer/components/IGenericForm.ts:15), [`IFormField`](src/webparts/genericFormViewer/components/IGenericForm.ts:22) with support for various field types, [`IFormResponse`](src/webparts/genericFormViewer/components/IGenericForm.ts:37) for submitted data, and props/state interfaces [`IGenericFormViewerProps`](src/webparts/genericFormViewer/components/IGenericForm.ts:41) and [`IGenericFormViewerState`](src/webparts/genericFormViewer/components/IGenericForm.ts:52) for the main component.

### [`src/webparts/genericFormViewer/components/GenericFormViewer.tsx`](src/webparts/genericFormViewer/components/GenericFormViewer.tsx)
Main React component class managing form rendering and user interactions. Implements lifecycle methods [`componentDidMount()`](src/webparts/genericFormViewer/components/GenericFormViewer.tsx:32) and [`componentDidUpdate()`](src/webparts/genericFormViewer/components/GenericFormViewer.tsx:36), handles form loading with [`loadForm()`](src/webparts/genericFormViewer/components/GenericFormViewer.tsx:44) including merging SharePoint data when itemId is provided, manages multi-page navigation, field validation, and form submission with loading states and error handling using Fluent UI components.

### [`src/webparts/genericFormViewer/components/FieldRenderer.tsx`](src/webparts/genericFormViewer/components/FieldRenderer.tsx)
React functional component rendering individual form fields based on type. Exports [`FieldRenderer`](src/webparts/genericFormViewer/components/FieldRenderer.tsx:20) component with props interface [`IFieldRendererProps`](src/webparts/genericFormViewer/components/FieldRenderer.tsx:11). Supports text, multiline, number, email, URL, choice, multichoice, boolean, date, and person (people picker) field types using Fluent UI controls and PnP SPFx controls, with error display and read-only mode support.

## Styling

### [`src/webparts/genericFormViewer/components/GenericFormViewer.module.scss`](src/webparts/genericFormViewer/components/GenericFormViewer.module.scss)
SCSS module providing component-specific styles for the Generic Form Viewer. Defines styles for the form container, titles, sections, field containers, and responsive layouts following SharePoint design patterns with proper spacing and visual hierarchy.

### [`src/webparts/genericFormViewer/components/GenericFormViewer.module.scss.ts`](src/webparts/genericFormViewer/components/GenericFormViewer.module.scss.ts)
TypeScript declaration file auto-generated from the SCSS module. Exports typed CSS class names as JavaScript constants for type-safe style references in React components, enabling IntelliSense support for style properties.

## Localization

### [`src/webparts/genericFormViewer/loc/en-us.js`](src/webparts/genericFormViewer/loc/en-us.js)
English (US) localization strings for the web part. Contains property pane labels and environment detection messages (SharePoint, Teams, Office, Outlook) used throughout the web part's configuration interface following SPFx localization patterns.

### [`src/webparts/genericFormViewer/loc/mystrings.d.ts`](src/webparts/genericFormViewer/loc/mystrings.d.ts)
TypeScript declaration file for localization strings. Defines the [`ISpGenericForm3WebPartStrings`](src/webparts/genericFormViewer/loc/mystrings.d.ts:1) interface specifying all available string properties and declares the module `'SpGenericForm3WebPartStrings'` for importing localized strings with type safety in TypeScript files.

## Project Architecture

The project follows a clear separation of concerns:
- **Services Layer**: Business logic for parsing forms and submitting data
- **Components Layer**: React UI components with proper state management
- **Type Definitions**: Strong typing for all data structures
- **Styling**: Modular SCSS with TypeScript integration
- **Localization**: Multi-language support infrastructure

Key features include multi-page form support, various field types, SharePoint list integration for both reading and writing data, field validation, responsive layouts with configurable columns, and read-only mode support.