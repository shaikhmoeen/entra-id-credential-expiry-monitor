# Microsoft Entra ID Credential Expiry Monitor

An enterprise-focused PowerShell automation solution for discovering, monitoring and reporting Microsoft Entra ID application registration and service principal credentials.

The solution identifies expiring client secrets and certificates, calculates credential validity, resolves application ownership where available, and generates structured inventory reports.

## 1. Business Problem

Organizations manage hundreds or thousands of application identities across Microsoft Entra ID.

Unmonitored credential expiration can result in:

- Application authentication failures.
- Business service interruptions.
- Unexpected production incidents.
- Security and operational risks.
- Manual credential tracking and administrative overhead.

## 2. Project Objectives

- Discover Microsoft Entra ID application registrations.
- Discover service principals and associated credentials.
- Identify client secret and certificate expiration dates.
- Calculate remaining credential validity.
- Categorize credentials based on expiry thresholds.
- Identify application owners where available.
- Generate structured CSV and JSON inventory reports.
- Establish a foundation for automated owner notifications.

## 3. Technology Stack

- Microsoft Entra ID
- Microsoft Graph API
- Microsoft Graph PowerShell SDK
- Windows PowerShell 5.1
- Git and GitHub
- Visual Studio Code

## 4. Security Principles

- Least-privilege Microsoft Graph permissions.
- Read-only discovery by default.
- Secure authentication and credential handling.
- No hardcoded secrets.
- Separation of development and production environments.
- Synthetic data for development and testing.

## 5. Credential Expiry Classification

Credentials are classified into the following categories:

| Status | Description |
|---|---|
| Expired | Credential validity has ended |
| Critical | Expiring within the critical threshold |
| High | Approaching expiration |
| Warning | Requires advance attention |
| Upcoming | Expiration approaching |
| Healthy | No immediate expiry concern |
| Unknown | Missing or invalid expiry information |

## 6. Implementation Roadmap

- [x] PowerShell inventory foundation
- [x] Credential expiry classification
- [x] Microsoft Graph integration
- [x] Structured inventory reporting
- [ ] Automated owner notifications
- [ ] Email alert integration
- [ ] Scheduled monitoring
- [ ] CI/CD validation
- [ ] Enterprise architecture documentation

## 7. Project Status

Active development.

## Microsoft Graph Permissions

The current implementation uses delegated Microsoft Graph permissions:

| Permission | Purpose |
|---|---|
| Application.Read.All | Read application registrations and service principals |
| User.Read.All | Resolve owner IDs into user profile information |

Authentication is performed interactively using Connect-MgGraph.

The solution is designed for read-only inventory operations.

The project is being developed and tested using synthetic data and an isolated Microsoft Entra ID environment.

No corporate or production tenant information should be included in this repository.