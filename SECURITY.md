# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in outlook-cli, please report it responsibly:

1. **Do not** open a public GitHub issue for security vulnerabilities.
2. **Email**: Report the vulnerability via [GitHub Security Advisories](https://github.com/jeffstall/outlook-cli/security/advisories/new) (preferred) or contact the maintainers directly.
3. **Include**: A description of the vulnerability, steps to reproduce, and the potential impact.

We will acknowledge receipt within 48 hours and provide a timeline for a fix.

## Supported Versions

| Version | Supported |
|---|---|
| 2.x (current) | ✅ Security updates |
| 1.x | ❌ No longer supported |

## Scope

The following are in scope for security reports:

- Token theft or credential exposure
- Scope escalation (bypassing forbidden scope enforcement)
- Encryption weaknesses (AES-256-GCM implementation, key derivation)
- Authentication bypass (PKCE, token validation)
- Path injection in Graph API calls
- Sensitive data exposure in logs, telemetry, or error messages

The following are **not** in scope:

- Issues in Microsoft Graph API itself (report to [Microsoft Security Response Center](https://msrc.microsoft.com/))
- Issues in MSAL libraries (report to [Microsoft Identity team](https://github.com/AzureAD/microsoft-authentication-library-for-js/security))
- Denial of service via normal CLI usage (rate limiting is handled by Graph API)
- Social engineering attacks

## Security Design

For a comprehensive overview of the security architecture, see:
- [`docs/SECURITY.md`](docs/SECURITY.md) — Security model summary
- [`docs/SECURITY-DESIGN.md`](docs/SECURITY-DESIGN.md) — Full enterprise security design document with threat model, STRIDE analysis, and compliance mappings
