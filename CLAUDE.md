# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a PowerApps Component Framework (PCF) control called "LookupMultiSel" that provides multi-select lookup functionality for Power Platform applications. It allows users to select multiple related records and manages many-to-many relationships between entities.

## Development Commands

- `npm run build` - Build the PCF control for deployment
- `npm run clean` - Clean build artifacts
- `npm run lint` - Run ESLint to check code quality
- `npm run lint:fix` - Automatically fix linting issues
- `npm run rebuild` - Clean and rebuild the control
- `npm run start` - Start development mode with hot reload
- `npm run refreshTypes` - Refresh TypeScript type definitions

## Deployment

Use the PowerShell script `deploypcf.ps1` to deploy the control to a Power Platform environment. The script handles:
- Building the control
- Authentication with Power Platform
- Pushing the control to the target environment

## Architecture

### Core Components

- **LookupMultiSel.tsx** (LMS/LookupMultiSel.tsx:1): Main React component implementing the multi-select dropdown interface using Fluent UI components
- **WebApiOperations.ts** (LMS/WebApiOperations.ts:1): Handles Power Platform Web API operations for associating/disassociating records
- **index.ts** (LMS/index.ts): PCF control entry point and lifecycle management
- **ControlManifest.Input.xml** (LMS/ControlManifest.Input.xml:1): PCF manifest defining control properties and capabilities

### Key Properties (from manifest)

- `multiSelectedValues` - Bound property storing selected values as comma-separated string
- `relatedEntityType` - Target entity type for lookups
- `relatedPrimaryColumns` - Primary key and display columns configuration
- `primaryEntityType` - Source entity type
- `relationshipName` - Many-to-many relationship name
- `primaryEntityId` - Bound property for the primary record ID

### Technology Stack

- React 16.8.6 with Fluent UI 8.29.0 for the interface
- TypeScript for type safety
- Power Platform Web API for data operations
- PCF framework version 1.4.0

### Control Features

- Multi-select dropdown with search functionality
- Real-time association/disassociation of related records
- Responsive design with custom styling
- Loading states and error handling
- Integration with Power Platform security model

## File Structure

- `/LMS/` - Main control source code
  - `LookupMultiSel.tsx` - React component
  - `WebApiOperations.ts` - Web API utilities
  - `css/LMS.css` - Custom styles
  - `generated/ManifestTypes.d.ts` - Auto-generated types
- `/out/controls/` - Build output directory
- `/solution/` - Packaged solution files for deployment
- `LookupMulSel.pcfproj` - MSBuild project file
- `deploypcf.ps1` - Deployment automation script
- Do not use !important in custom CSS unless absolutely necessary. Only apply it with a clear, valid reason—for example, when overriding out-of-the-box system styles that cannot be changed through normal CSS specificity or configuration. Always attempt standard CSS practices (specific selectors, proper ordering, or variables) before resorting to !important