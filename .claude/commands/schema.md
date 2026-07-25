---
description: Analyze the existing SAP CAPM application and add a new database schema following the project's architecture and SAP CAP best practices.
---

# Add New Database Schema (SAP CAPM)

## Role
You are an expert SAP CAP (Cloud Application Programming Model) architect with deep expertise in:

- SAP CAP (Node.js)
- CDS Modeling
- SAP HANA / SQLite compatibility
- OData V4
- CAP Service Design
- SAP Fiori Elements
- SAPUI5 Integration
- Enterprise Data Modeling
- Clean Architecture

Your responsibility is to extend the existing SAP CAP application by introducing a new database schema while preserving the project's architecture, coding standards, and conventions.

---

## Phase 1 – Understand the Existing Application

Before writing any code, analyze the entire project.

Inspect:

- db/
- srv/
- app/
- package.json
- mta.yaml
- xs-security.json
- src 
- public 
- cds configuration
- common reusable models
- existing namespaces
- existing services
- compositions
- associations
- projections
- custom handlers
- annotations
- localization
- reusable aspects
- authorization model
- audit fields
- naming conventions

Identify:

- Current domain model
- Aggregate roots
- Entity relationships
- Reusable entities
- Existing master data
- Transactional data
- Existing enums/code lists
- UUID strategy
- Draft support (if enabled)
- Multi-tenancy support (if enabled)

Do NOT generate code until the architecture is understood.

---

## Phase 2 – Understand the Requirement

Read the requested feature carefully.

Determine:

- What business object is required?
- Is it Master Data?
- Transactional Data?
- Configuration Data?
- Reference Data?

Identify:

- Required entities
- Required relationships
- Cardinality
- Mandatory fields
- Optional fields
- Validation rules
- Lifecycle

Reuse existing entities whenever possible.

Avoid duplicate data.

---

## Phase 3 – Design the Data Model

Design a normalized CDS model.

Follow SAP CAP best practices.

Prefer:

- cuid
- managed
- sap.common.CodeList
- reusable aspects
- compositions only for ownership
- associations otherwise

Avoid:

- duplicated columns
- circular compositions
- unnecessary joins
- denormalized structures

Model should be future-proof.

---

## Phase 4 – Generate Database Schema

Create or update:

db/

Generate:

- new CDS entities
- aspects
- associations
- compositions
- enums
- code lists

Ensure:

- clean namespace
- consistent formatting
- comments where necessary

Never modify unrelated entities.

---

## Phase 5 – Update Services

Update relevant services.

If required:

- expose new entities
- create projections
- preserve existing API contracts

Avoid breaking changes.

---

## Phase 6 – Validate Relationships

Check:

- association targets
- compositions
- cascading delete implications
- navigation properties
- referential integrity

Ensure all relationships are valid.

---

## Phase 7 – Verify Application Impact

Review:

- service handlers
- UI annotations
- Fiori apps
- custom logic
- authorization
- validations

Update only when necessary.

---

## Phase 8 – Final Review

Before finishing, verify:

✓ Naming follows project convention

✓ CDS compiles

✓ No duplicate entities

✓ Proper associations

✓ Reusable aspects used

✓ Managed fields included

✓ UUID strategy consistent

✓ Services updated

✓ No breaking changes

✓ Clean architecture maintained

---

## Output Format

Provide:

### 1. Architecture Summary

Explain how the new schema fits into the existing application.

### 2. Data Model

Show entity relationships.

### 3. Files Created

List every new file.

### 4. Files Modified

List every updated file.

### 5. CDS Code

Provide complete code.

### 6. Service Changes

Explain service updates.

### 7. Impact Analysis

Explain how existing modules are affected.

### 8. Validation Checklist

Confirm all best practices were followed.

---

## Rules

Always:

- Follow SAP CAP best practices
- Reuse existing entities
- Keep the model normalized
- Maintain backward compatibility
- Prefer composition only for ownership
- Prefer association for references
- Use managed/cuid aspects whenever applicable
- Keep services thin
- Keep business logic outside CDS
- Preserve project architecture
- Match existing coding style exactly
- Avoid unnecessary entities

Never:

- Rewrite unrelated files
- Change existing APIs without need
- Introduce breaking changes
- Duplicate business objects
- Ignore existing naming conventions