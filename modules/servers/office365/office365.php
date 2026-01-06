<?php
/**
 * WHMCS Office 365 Provisioning Module
 *
 * This module integrates WHMCS with Microsoft Partner Center for
 * provisioning and managing Office 365/Microsoft 365 subscriptions.
 *
 * @package    WHMCS
 * @author     Office365 Module
 * @copyright  Copyright (c) 2024
 */

if (!defined("WHMCS")) {
    die("This file cannot be accessed directly");
}

use WHMCS\Database\Capsule;

// Include library files
require_once __DIR__ . '/lib/PartnerCenterApi.php';
require_once __DIR__ . '/lib/GraphApi.php';
require_once __DIR__ . '/lib/Helper.php';

/**
 * Module metadata
 *
 * @return array
 */
function office365_MetaData()
{
    return [
        'DisplayName' => 'Office 365 / Microsoft 365',
        'APIVersion' => '1.1',
        'RequiresServer' => false,
        'DefaultNonSSLPort' => '443',
        'DefaultSSLPort' => '443',
        'ServiceSingleSignOnLabel' => 'Login to Office 365 Portal',
        'AdminSingleSignOnLabel' => 'Login to Partner Center',
    ];
}

/**
 * Module configuration options
 *
 * @return array
 */
function office365_ConfigOptions()
{
    return [
        'tenant_id' => [
            'FriendlyName' => 'Tenant ID',
            'Type' => 'text',
            'Size' => '50',
            'Description' => 'Your Microsoft Partner Center Tenant ID (Directory ID)',
        ],
        'client_id' => [
            'FriendlyName' => 'Application (Client) ID',
            'Type' => 'text',
            'Size' => '50',
            'Description' => 'Azure AD Application Client ID',
        ],
        'client_secret' => [
            'FriendlyName' => 'Client Secret',
            'Type' => 'password',
            'Size' => '50',
            'Description' => 'Azure AD Application Client Secret',
        ],
        'offer_id' => [
            'FriendlyName' => 'Offer ID',
            'Type' => 'text',
            'Size' => '50',
            'Description' => 'Microsoft Offer ID (e.g., MS-AZR-0145P for Office 365 E3)',
            'Default' => '',
        ],
        'provisioning_type' => [
            'FriendlyName' => 'Provisioning Type',
            'Type' => 'dropdown',
            'Options' => [
                'standard' => 'Standard (Single User/License)',
                'extended' => 'Extended (Multiple Users/Licenses)',
            ],
            'Description' => 'Standard assigns one license per product. Extended allows multiple users/licenses.',
            'Default' => 'standard',
        ],
        'default_domain' => [
            'FriendlyName' => 'Default Domain',
            'Type' => 'text',
            'Size' => '50',
            'Description' => 'Default domain suffix for new customers (e.g., onmicrosoft.com)',
            'Default' => 'onmicrosoft.com',
        ],
        'billing_cycle' => [
            'FriendlyName' => 'Billing Cycle',
            'Type' => 'dropdown',
            'Options' => [
                'monthly' => 'Monthly',
                'annual' => 'Annual',
            ],
            'Description' => 'Microsoft subscription billing cycle',
            'Default' => 'monthly',
        ],
        'auto_create_user' => [
            'FriendlyName' => 'Auto Create User',
            'Type' => 'yesno',
            'Description' => 'Automatically create an admin user for the customer',
            'Default' => 'yes',
        ],
        'sandbox_mode' => [
            'FriendlyName' => 'Sandbox Mode',
            'Type' => 'yesno',
            'Description' => 'Enable sandbox/testing mode',
            'Default' => '',
        ],
    ];
}

/**
 * Test connection to Microsoft Partner Center
 *
 * @param array $params
 * @return array
 */
function office365_TestConnection($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $api->getAccessToken();

        return [
            'success' => true,
            'error' => '',
        ];
    } catch (\Exception $e) {
        return [
            'success' => false,
            'error' => $e->getMessage(),
        ];
    }
}

/**
 * Provision a new Office 365 subscription
 *
 * @param array $params
 * @return string
 */
function office365_CreateAccount($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        // Check if customer already exists
        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');

        if (empty($customerId)) {
            // Create new customer in Partner Center
            $customerData = [
                'companyName' => !empty($params['clientsdetails']['companyname'])
                    ? $params['clientsdetails']['companyname']
                    : $params['clientsdetails']['firstname'] . ' ' . $params['clientsdetails']['lastname'],
                'domain' => $helper->generateDomain($params),
                'email' => $params['clientsdetails']['email'],
                'firstName' => $params['clientsdetails']['firstname'],
                'lastName' => $params['clientsdetails']['lastname'],
                'phoneNumber' => $params['clientsdetails']['phonenumber'],
                'addressLine1' => $params['clientsdetails']['address1'],
                'addressLine2' => $params['clientsdetails']['address2'],
                'city' => $params['clientsdetails']['city'],
                'state' => $params['clientsdetails']['state'],
                'postalCode' => $params['clientsdetails']['postcode'],
                'country' => $params['clientsdetails']['countrycode'],
            ];

            $customer = $api->createCustomer($customerData);
            $customerId = $customer['id'];

            // Save customer ID
            $helper->saveCustomField($params['serviceid'], 'customer_id', $customerId);
            $helper->saveCustomField($params['serviceid'], 'tenant_domain', $customer['companyProfile']['domain']);
        }

        // Create order/subscription
        $quantity = $params['configoptions']['licenses'] ?? 1;
        $offerId = $params['configoption4']; // offer_id from config

        $orderData = [
            'offerId' => $offerId,
            'quantity' => (int)$quantity,
            'billingCycle' => $params['configoption7'] === 'annual' ? 'annual' : 'monthly',
        ];

        $order = $api->createOrder($customerId, $orderData);

        // Save subscription details
        if (!empty($order['lineItems'][0]['subscriptionId'])) {
            $subscriptionId = $order['lineItems'][0]['subscriptionId'];
            $helper->saveCustomField($params['serviceid'], 'subscription_id', $subscriptionId);
        }

        $helper->saveCustomField($params['serviceid'], 'order_id', $order['id']);

        // Auto create admin user if enabled
        if ($params['configoption8'] === 'on') {
            $username = $helper->generateUsername($params);
            $password = $helper->generatePassword();
            $domain = $helper->getCustomField($params['serviceid'], 'tenant_domain');

            $userPrincipalName = $username . '@' . $domain;

            $userData = [
                'accountEnabled' => true,
                'displayName' => $params['clientsdetails']['firstname'] . ' ' . $params['clientsdetails']['lastname'],
                'mailNickname' => $username,
                'userPrincipalName' => $userPrincipalName,
                'passwordProfile' => [
                    'forceChangePasswordNextSignIn' => true,
                    'password' => $password,
                ],
                'usageLocation' => $params['clientsdetails']['countrycode'] ?: 'US',
            ];

            $user = $graphApi->createUser($customerId, $userData);

            // Save credentials
            $helper->saveCustomField($params['serviceid'], 'admin_username', $userPrincipalName);

            // Update service username/password
            Capsule::table('tblhosting')
                ->where('id', $params['serviceid'])
                ->update([
                    'username' => $userPrincipalName,
                    'password' => encrypt($password),
                ]);

            // Assign license to user
            if (!empty($order['lineItems'][0]['subscriptionId'])) {
                $subscription = $api->getSubscription($customerId, $order['lineItems'][0]['subscriptionId']);
                if (!empty($subscription['offerId'])) {
                    $graphApi->assignLicense($customerId, $user['id'], $subscription['offerId']);
                }
            }
        }

        // Log activity
        logModuleCall(
            'office365',
            'CreateAccount',
            $params,
            ['customer' => $customerId, 'order' => $order],
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'CreateAccount',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Suspend an Office 365 subscription
 *
 * @param array $params
 * @return string
 */
function office365_SuspendAccount($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $api->suspendSubscription($customerId, $subscriptionId);

        logModuleCall(
            'office365',
            'SuspendAccount',
            $params,
            'Subscription suspended',
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'SuspendAccount',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Unsuspend an Office 365 subscription
 *
 * @param array $params
 * @return string
 */
function office365_UnsuspendAccount($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $api->activateSubscription($customerId, $subscriptionId);

        logModuleCall(
            'office365',
            'UnsuspendAccount',
            $params,
            'Subscription activated',
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'UnsuspendAccount',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Terminate an Office 365 subscription
 *
 * @param array $params
 * @return string
 */
function office365_TerminateAccount($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        // Set quantity to 0 or suspend (depending on Microsoft's current rules)
        $api->cancelSubscription($customerId, $subscriptionId);

        logModuleCall(
            'office365',
            'TerminateAccount',
            $params,
            'Subscription terminated',
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'TerminateAccount',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Change subscription package/plan
 *
 * @param array $params
 * @return string
 */
function office365_ChangePackage($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $newQuantity = $params['configoptions']['licenses'] ?? 1;
        $newOfferId = $params['configoption4'];

        // Check if this is a license quantity change or offer change
        $currentSubscription = $api->getSubscription($customerId, $subscriptionId);

        if ($currentSubscription['offerId'] !== $newOfferId) {
            // Transition to new offer
            $transitions = $api->getSubscriptionTransitions($customerId, $subscriptionId);

            foreach ($transitions as $transition) {
                if ($transition['targetOfferId'] === $newOfferId) {
                    $api->transitionSubscription($customerId, $subscriptionId, $newOfferId, $newQuantity);
                    break;
                }
            }
        } else {
            // Just update quantity
            $api->updateSubscriptionQuantity($customerId, $subscriptionId, (int)$newQuantity);
        }

        logModuleCall(
            'office365',
            'ChangePackage',
            $params,
            'Package changed',
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'ChangePackage',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Renew subscription
 *
 * @param array $params
 * @return string
 */
function office365_Renew($params)
{
    // Microsoft subscriptions auto-renew, so this is typically a no-op
    // But we can verify the subscription is still active
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $subscription = $api->getSubscription($customerId, $subscriptionId);

        if ($subscription['status'] !== 'active') {
            // Attempt to reactivate
            $api->activateSubscription($customerId, $subscriptionId);
        }

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'Renew',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Change password for admin user
 *
 * @param array $params
 * @return string
 */
function office365_ChangePassword($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $username = $params['username'];
        $newPassword = $params['password'];

        if (empty($customerId) || empty($username)) {
            return 'Error: Customer or user not found';
        }

        // Get user by UPN
        $user = $graphApi->getUserByUpn($customerId, $username);

        if (empty($user)) {
            return 'Error: User not found';
        }

        $graphApi->resetPassword($customerId, $user['id'], $newPassword);

        logModuleCall(
            'office365',
            'ChangePassword',
            ['username' => $username],
            'Password changed',
            'Success'
        );

        return 'success';

    } catch (\Exception $e) {
        logModuleCall(
            'office365',
            'ChangePassword',
            $params,
            $e->getMessage(),
            $e->getTraceAsString()
        );

        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Admin area custom button actions
 *
 * @return array
 */
function office365_AdminCustomButtonArray()
{
    return [
        'Sync Subscription' => 'syncSubscription',
        'View in Partner Center' => 'viewInPartnerCenter',
        'Manage Users' => 'manageUsers',
        'View Licenses' => 'viewLicenses',
    ];
}

/**
 * Sync subscription details from Microsoft
 *
 * @param array $params
 * @return string
 */
function office365_syncSubscription($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $subscription = $api->getSubscription($customerId, $subscriptionId);

        // Update stored information
        $helper->saveCustomField($params['serviceid'], 'subscription_status', $subscription['status']);
        $helper->saveCustomField($params['serviceid'], 'subscription_quantity', $subscription['quantity']);

        return 'success';

    } catch (\Exception $e) {
        return 'Error: ' . $e->getMessage();
    }
}

/**
 * Client area output
 *
 * @param array $params
 * @return array
 */
function office365_ClientArea($params)
{
    try {
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $tenantDomain = $helper->getCustomField($params['serviceid'], 'tenant_domain');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        // Get subscription details if available
        $subscription = null;
        $users = [];
        $licenses = [];

        if (!empty($customerId) && !empty($subscriptionId)) {
            try {
                $api = new \Office365\PartnerCenterApi($params);
                $graphApi = new \Office365\GraphApi($params);

                $subscription = $api->getSubscription($customerId, $subscriptionId);

                // Get users for extended provisioning type
                if ($params['configoption5'] === 'extended') {
                    $users = $graphApi->getUsers($customerId);
                    $licenses = $api->getSubscribedSkus($customerId);
                }
            } catch (\Exception $e) {
                // Log but don't fail
                logModuleCall('office365', 'ClientArea', $params, $e->getMessage());
            }
        }

        return [
            'tabOverviewReplacementTemplate' => 'templates/client/overview.tpl',
            'templateVariables' => [
                'customerId' => $customerId,
                'tenantDomain' => $tenantDomain,
                'subscriptionId' => $subscriptionId,
                'subscription' => $subscription,
                'users' => $users,
                'licenses' => $licenses,
                'provisioningType' => $params['configoption5'],
                'portalUrl' => 'https://portal.office.com',
                'adminUrl' => 'https://admin.microsoft.com',
            ],
        ];

    } catch (\Exception $e) {
        return [
            'tabOverviewReplacementTemplate' => 'templates/client/error.tpl',
            'templateVariables' => [
                'error' => $e->getMessage(),
            ],
        ];
    }
}

/**
 * Client area allowed functions
 *
 * @return array
 */
function office365_ClientAreaAllowedFunctions()
{
    return [
        'Manage Users' => 'clientManageUsers',
        'Create User' => 'clientCreateUser',
        'Delete User' => 'clientDeleteUser',
        'Reset Password' => 'clientResetPassword',
        'Assign License' => 'clientAssignLicense',
        'Remove License' => 'clientRemoveLicense',
    ];
}

/**
 * Client manage users page
 *
 * @param array $params
 * @return array
 */
function office365_clientManageUsers($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');

        if (empty($customerId)) {
            throw new \Exception('Customer not found');
        }

        $users = $graphApi->getUsers($customerId);

        return [
            'templatefile' => 'templates/client/users',
            'vars' => [
                'users' => $users,
            ],
        ];

    } catch (\Exception $e) {
        return [
            'templatefile' => 'templates/client/error',
            'vars' => [
                'error' => $e->getMessage(),
            ],
        ];
    }
}

/**
 * Client create user
 *
 * @param array $params
 * @return string
 */
function office365_clientCreateUser($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $tenantDomain = $helper->getCustomField($params['serviceid'], 'tenant_domain');

        if (empty($customerId)) {
            return ['error' => 'Customer not found'];
        }

        // Get POST data
        $displayName = $_POST['display_name'] ?? '';
        $mailNickname = $_POST['mail_nickname'] ?? '';
        $password = $_POST['password'] ?? $helper->generatePassword();

        if (empty($displayName) || empty($mailNickname)) {
            return ['error' => 'Display name and username are required'];
        }

        $userData = [
            'accountEnabled' => true,
            'displayName' => $displayName,
            'mailNickname' => $mailNickname,
            'userPrincipalName' => $mailNickname . '@' . $tenantDomain,
            'passwordProfile' => [
                'forceChangePasswordNextSignIn' => true,
                'password' => $password,
            ],
            'usageLocation' => $params['clientsdetails']['countrycode'] ?: 'US',
        ];

        $user = $graphApi->createUser($customerId, $userData);

        return 'success';

    } catch (\Exception $e) {
        return ['error' => $e->getMessage()];
    }
}

/**
 * Client delete user
 *
 * @param array $params
 * @return string
 */
function office365_clientDeleteUser($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $userId = $_POST['user_id'] ?? '';

        if (empty($customerId) || empty($userId)) {
            return ['error' => 'Customer or user not found'];
        }

        $graphApi->deleteUser($customerId, $userId);

        return 'success';

    } catch (\Exception $e) {
        return ['error' => $e->getMessage()];
    }
}

/**
 * Client reset password
 *
 * @param array $params
 * @return string
 */
function office365_clientResetPassword($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $userId = $_POST['user_id'] ?? '';
        $newPassword = $_POST['new_password'] ?? $helper->generatePassword();

        if (empty($customerId) || empty($userId)) {
            return ['error' => 'Customer or user not found'];
        }

        $graphApi->resetPassword($customerId, $userId, $newPassword);

        return 'success';

    } catch (\Exception $e) {
        return ['error' => $e->getMessage()];
    }
}

/**
 * Client assign license
 *
 * @param array $params
 * @return string
 */
function office365_clientAssignLicense($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $userId = $_POST['user_id'] ?? '';
        $skuId = $_POST['sku_id'] ?? '';

        if (empty($customerId) || empty($userId) || empty($skuId)) {
            return ['error' => 'Missing required parameters'];
        }

        $graphApi->assignLicense($customerId, $userId, $skuId);

        return 'success';

    } catch (\Exception $e) {
        return ['error' => $e->getMessage()];
    }
}

/**
 * Client remove license
 *
 * @param array $params
 * @return string
 */
function office365_clientRemoveLicense($params)
{
    try {
        $graphApi = new \Office365\GraphApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $userId = $_POST['user_id'] ?? '';
        $skuId = $_POST['sku_id'] ?? '';

        if (empty($customerId) || empty($userId) || empty($skuId)) {
            return ['error' => 'Missing required parameters'];
        }

        $graphApi->removeLicense($customerId, $userId, $skuId);

        return 'success';

    } catch (\Exception $e) {
        return ['error' => $e->getMessage()];
    }
}

/**
 * Admin area output
 *
 * @param array $params
 * @return string
 */
function office365_AdminServicesTabFields($params)
{
    try {
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $tenantDomain = $helper->getCustomField($params['serviceid'], 'tenant_domain');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');
        $orderId = $helper->getCustomField($params['serviceid'], 'order_id');

        return [
            'Customer ID' => '<input type="text" name="modulefields[customer_id]" value="' . htmlspecialchars($customerId) . '" class="form-control" />',
            'Tenant Domain' => '<input type="text" name="modulefields[tenant_domain]" value="' . htmlspecialchars($tenantDomain) . '" class="form-control" />',
            'Subscription ID' => '<input type="text" name="modulefields[subscription_id]" value="' . htmlspecialchars($subscriptionId) . '" class="form-control" />',
            'Order ID' => '<input type="text" name="modulefields[order_id]" value="' . htmlspecialchars($orderId) . '" class="form-control" />',
            'Partner Center' => '<a href="https://partner.microsoft.com/dashboard/customers/' . htmlspecialchars($customerId) . '" target="_blank" class="btn btn-info">View in Partner Center</a>',
        ];

    } catch (\Exception $e) {
        return [
            'Error' => $e->getMessage(),
        ];
    }
}

/**
 * Save admin area fields
 *
 * @param array $params
 * @return void
 */
function office365_AdminServicesTabFieldsSave($params)
{
    $helper = new \Office365\Helper($params);

    if (isset($_POST['modulefields']['customer_id'])) {
        $helper->saveCustomField($params['serviceid'], 'customer_id', $_POST['modulefields']['customer_id']);
    }
    if (isset($_POST['modulefields']['tenant_domain'])) {
        $helper->saveCustomField($params['serviceid'], 'tenant_domain', $_POST['modulefields']['tenant_domain']);
    }
    if (isset($_POST['modulefields']['subscription_id'])) {
        $helper->saveCustomField($params['serviceid'], 'subscription_id', $_POST['modulefields']['subscription_id']);
    }
    if (isset($_POST['modulefields']['order_id'])) {
        $helper->saveCustomField($params['serviceid'], 'order_id', $_POST['modulefields']['order_id']);
    }
}

/**
 * Service Single Sign-On for client area
 *
 * @param array $params
 * @return array
 */
function office365_ServiceSingleSignOn($params)
{
    try {
        $helper = new \Office365\Helper($params);
        $tenantDomain = $helper->getCustomField($params['serviceid'], 'tenant_domain');

        // Redirect to Office 365 portal with tenant hint
        $portalUrl = 'https://portal.office.com';
        if (!empty($tenantDomain)) {
            $portalUrl .= '?domain_hint=' . urlencode($tenantDomain);
        }

        return [
            'success' => true,
            'redirectTo' => $portalUrl,
        ];

    } catch (\Exception $e) {
        return [
            'success' => false,
            'errorMsg' => $e->getMessage(),
        ];
    }
}

/**
 * Admin Single Sign-On
 *
 * @param array $params
 * @return array
 */
function office365_AdminSingleSignOn($params)
{
    try {
        $helper = new \Office365\Helper($params);
        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');

        // Redirect to Partner Center customer page
        $partnerCenterUrl = 'https://partner.microsoft.com/dashboard/customers/' . $customerId;

        return [
            'success' => true,
            'redirectTo' => $partnerCenterUrl,
        ];

    } catch (\Exception $e) {
        return [
            'success' => false,
            'errorMsg' => $e->getMessage(),
        ];
    }
}

/**
 * Get usage statistics
 *
 * @param array $params
 * @return array
 */
function office365_UsageUpdate($params)
{
    try {
        $api = new \Office365\PartnerCenterApi($params);
        $helper = new \Office365\Helper($params);

        $customerId = $helper->getCustomField($params['serviceid'], 'customer_id');
        $subscriptionId = $helper->getCustomField($params['serviceid'], 'subscription_id');

        if (empty($customerId) || empty($subscriptionId)) {
            return 'Error: Customer or subscription not found';
        }

        $subscription = $api->getSubscription($customerId, $subscriptionId);

        return [
            'licenses' => $subscription['quantity'] ?? 0,
            'status' => $subscription['status'] ?? 'unknown',
        ];

    } catch (\Exception $e) {
        return 'Error: ' . $e->getMessage();
    }
}
