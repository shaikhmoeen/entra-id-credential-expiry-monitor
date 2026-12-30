Entra ID Application Credential Expiry Monitor

1. Project Overview

An enterprise-focused automation solution designed to monitor Microsoft Entra ID application registrations and service principal credentials.

The solution identifies expiring client secrets and certificates, calculates remaining validity, and generates actionable reports to help prevent unexpected application authentication failures.

2. Business Problem

Organizations often manage hundreds or thousands of application identities across Microsoft Entra ID.

Unmonitored credential expiration can result in:

Application authentication failures.

Business service interruptions.

Unexpected production incidents.

Security and operational risks.

3. Project Objectives

Discover application registrations and service principals.

Identify client secret and certificate expiration dates.

Categorize credentials based on remaining validity.

Generate CSV and HTML reports.

Support application-owner identification.

Enable future automated email notifications.

4. Technology Stack

Microsoft Entra ID

Microsoft Graph API

PowerShell 7

Git and GitHub

Visual Studio Code

GitHub Actions

5. Security Principles

Least-privilege access.

Read-only discovery by default.

Secure credential handling.

No hardcoded secrets.

Separation of development and production environments.

6. Implementation Roadmap

Local development and sample data.

PowerShell monitoring engine.

Microsoft Graph integration.

Reporting and notification automation.

CI/CD validation.

Enterprise architecture documentation.

7. Project Status

Initial development – In Progress.

Note: All initial development and testing use synthetic data. No corporate or production tenant information is included.