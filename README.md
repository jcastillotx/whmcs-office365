# WHMCS Office 365 Provisioning Module

A WHMCS provisioning module for Microsoft Office 365 / Microsoft 365 that integrates with Microsoft Partner Center API for Cloud Solution Provider (CSP) operations.

## Features

### Provisioning
- **Create Account**: Automatically creates customer in Microsoft Partner Center, creates orders/subscriptions, and provisions licenses
- **Suspend/Unsuspend**: Suspend and reactivate subscriptions
- **Terminate**: Cancel subscriptions
- **Change Package**: Upgrade/downgrade subscriptions, change license quantities
- **Auto-Renew**: Handles subscription renewals

### User Management
- Create, update, and delete users in customer tenant
- Reset user passwords
- Assign and remove licenses from users
- Enable/disable user accounts

### Two Provisioning Types
1. **Standard**: One license per product - simple, single-user provisioning
2. **Extended**: Multiple users/licenses - allows clients to manage multiple users and assign licenses freely

### Client Area Features
- View subscription details and status
- Access Office 365 Portal and Admin Center via single sign-on
- User management (Extended type)
- License management (Extended type)

### Admin Area Features
- View and edit subscription details
- Sync subscription data from Microsoft
- Direct links to Partner Center and Microsoft Admin Center
- View users and licenses

## Requirements

- WHMCS 8.0 or higher
- PHP 7.4 or higher
- cURL extension
- Microsoft Partner Center account (CSP Direct Bill Partner or Indirect Reseller)
- Azure AD Application with Partner Center API permissions

## Installation

1. Upload the `modules/servers/office365` directory to your WHMCS installation's `modules/servers/` directory

2. Navigate to WHMCS Admin > Setup > Products/Services > Products/Services

3. Create a new product or edit an existing one

4. On the Module Settings tab, select "Office 365 / Microsoft 365" as the Module Name

5. Configure the module settings (see Configuration below)

## Configuration

### Azure AD Application Setup

1. Go to [Azure Portal](https://portal.azure.com)

2. Navigate to Azure Active Directory > App registrations > New registration

3. Register a new application:
   - Name: "WHMCS Office 365 Module"
   - Supported account types: "Accounts in any organizational directory"
   - Redirect URI: Not required for this module

4. After registration, note the following:
   - **Application (Client) ID**
   - **Directory (Tenant) ID**

5. Create a client secret:
   - Go to Certificates & secrets > New client secret
   - Note the **Secret Value** (it won't be shown again)

6. Configure API Permissions:
   - Microsoft Partner Center API (4990cffe-04e8-4e8b-808a-1175604b879f)
     - `user_impersonation` (Delegated)
   - Microsoft Graph API
     - `User.ReadWrite.All` (Application)
     - `Directory.ReadWrite.All` (Application)
     - `Organization.Read.All` (Application)

7. Grant admin consent for the permissions

### WHMCS Module Settings

| Setting | Description |
|---------|-------------|
| Tenant ID | Your Microsoft Partner Center Tenant ID (Directory ID) |
| Application (Client) ID | Azure AD Application Client ID |
| Client Secret | Azure AD Application Client Secret |
| Offer ID | Microsoft Offer ID for the subscription (e.g., `CFQ7TTC0LF8P:0001` for Office 365 E3) |
| Provisioning Type | Standard (single license) or Extended (multiple users/licenses) |
| Default Domain | Domain suffix for new customer tenants (usually `onmicrosoft.com`) |
| Billing Cycle | Monthly or Annual |
| Auto Create User | Automatically create an admin user when provisioning |
| Sandbox Mode | Enable for testing with Partner Center sandbox |

### Common Microsoft Offer IDs

| Offer ID | Product |
|----------|---------|
| `CFQ7TTC0LCHC:0001` | Microsoft 365 Business Basic |
| `CFQ7TTC0LCHC:0002` | Microsoft 365 Business Standard |
| `CFQ7TTC0LH18:0001` | Microsoft 365 Business Premium |
| `CFQ7TTC0LF8Q:0001` | Office 365 E1 |
| `CFQ7TTC0LF8P:0001` | Office 365 E3 |
| `CFQ7TTC0LF8R:0001` | Office 365 E5 |
| `CFQ7TTC0LFLX:0001` | Microsoft 365 E3 |
| `CFQ7TTC0LFLZ:0001` | Microsoft 365 E5 |
| `CFQ7TTC0LH16:0001` | Exchange Online (Plan 1) |
| `CFQ7TTC0LH1P:0001` | Exchange Online (Plan 2) |

## Configurable Options

To allow clients to select license quantities, create a Configurable Option Group:

1. Go to Setup > Products/Services > Configurable Options
2. Create a new group named "Office 365 Options"
3. Add an option:
   - Name: `licenses|Number of Licenses`
   - Type: Quantity
   - Minimum: 1
   - Maximum: 10000
4. Assign the group to your Office 365 product

## Database

The module creates a table `mod_office365_data` to store subscription metadata:

```sql
CREATE TABLE `mod_office365_data` (
  `id` int(11) unsigned NOT NULL AUTO_INCREMENT,
  `service_id` int(11) unsigned NOT NULL,
  `data_key` varchar(100) NOT NULL,
  `data_value` text,
  `created_at` timestamp NULL DEFAULT NULL,
  `updated_at` timestamp NULL DEFAULT NULL,
  PRIMARY KEY (`id`),
  KEY `service_id_data_key` (`service_id`,`data_key`)
);
```

This table is created automatically when the module is first used.

## API Reference

### Partner Center API
- Base URL: `https://api.partnercenter.microsoft.com`
- Authentication: OAuth 2.0 Client Credentials
- [Documentation](https://learn.microsoft.com/en-us/partner-center/developer/partner-center-rest-api-reference)

### Microsoft Graph API
- Base URL: `https://graph.microsoft.com/v1.0`
- Authentication: OAuth 2.0 Client Credentials
- [Documentation](https://learn.microsoft.com/en-us/graph/api/overview)

## Troubleshooting

### Common Issues

1. **"Failed to obtain access token"**
   - Verify Tenant ID, Client ID, and Client Secret are correct
   - Ensure API permissions are granted and admin consent given
   - Check if the Azure AD application is enabled

2. **"Customer creation failed"**
   - Ensure you have CSP partner status
   - Verify billing profile information is complete
   - Check Partner Center for any account restrictions

3. **"Subscription creation failed"**
   - Verify the Offer ID is correct and available in your region
   - Ensure you have sufficient credits/billing setup in Partner Center
   - Check if the offer is available for the billing cycle selected

### Logging

The module logs all API calls to WHMCS Module Log. Enable Module Debug Logging in:
- Setup > General Settings > Other > Module Debug Mode

View logs in:
- Utilities > Logs > Module Log

## Support

For issues and feature requests, please open an issue in the repository.

## License

This module is open source software.

## Credits

- Microsoft Partner Center API
- Microsoft Graph API
- WHMCS Provisioning Module Framework
