<?php
/**
 * WHMCS Office 365 Module Hooks
 *
 * This file contains hooks for integrating the Office 365 module
 * with various WHMCS events.
 */

if (!defined("WHMCS")) {
    die("This file cannot be accessed directly");
}

use WHMCS\Database\Capsule;

/**
 * Hook: AdminServiceEdit
 *
 * Add custom fields display to admin service page
 */
add_hook('AdminServiceEdit', 1, function ($vars) {
    $serviceId = $vars['serviceid'] ?? $vars['id'] ?? null;

    if (!$serviceId) {
        return;
    }

    // Get module name for this service
    $service = Capsule::table('tblhosting')
        ->join('tblproducts', 'tblhosting.packageid', '=', 'tblproducts.id')
        ->where('tblhosting.id', $serviceId)
        ->select('tblproducts.servertype')
        ->first();

    if (!$service || $service->servertype !== 'office365') {
        return;
    }

    // Module data will be handled by AdminServicesTabFields
});

/**
 * Hook: ClientAreaPage
 *
 * Add Office 365 specific variables to client area pages
 */
add_hook('ClientAreaPage', 1, function ($vars) {
    if (!isset($vars['service']) || !isset($vars['service']['id'])) {
        return $vars;
    }

    $serviceId = $vars['service']['id'];

    // Get module name for this service
    $service = Capsule::table('tblhosting')
        ->join('tblproducts', 'tblhosting.packageid', '=', 'tblproducts.id')
        ->where('tblhosting.id', $serviceId)
        ->select('tblproducts.servertype')
        ->first();

    if (!$service || $service->servertype !== 'office365') {
        return $vars;
    }

    // Add Office 365 portal URLs
    $vars['office365PortalUrl'] = 'https://portal.office.com';
    $vars['office365AdminUrl'] = 'https://admin.microsoft.com';

    return $vars;
});

/**
 * Hook: AfterCronJob
 *
 * Sync subscription data periodically
 */
add_hook('AfterCronJob', 1, function () {
    // Only run once per day
    $lastRun = get_option('office365_last_sync');
    if ($lastRun && strtotime($lastRun) > strtotime('-1 day')) {
        return;
    }

    // Get all active Office 365 services
    $services = Capsule::table('tblhosting')
        ->join('tblproducts', 'tblhosting.packageid', '=', 'tblproducts.id')
        ->where('tblproducts.servertype', 'office365')
        ->where('tblhosting.domainstatus', 'Active')
        ->select('tblhosting.id', 'tblhosting.packageid')
        ->get();

    foreach ($services as $service) {
        try {
            // Get product config
            $product = Capsule::table('tblproducts')
                ->where('id', $service->packageid)
                ->first();

            if (!$product) {
                continue;
            }

            // Build params array
            $params = [
                'serviceid' => $service->id,
                'configoption1' => $product->configoption1 ?? '',
                'configoption2' => $product->configoption2 ?? '',
                'configoption3' => $product->configoption3 ?? '',
            ];

            // Sync subscription (simplified - full implementation would call the API)
            logActivity("Office 365: Syncing subscription for service #{$service->id}");

        } catch (\Exception $e) {
            logActivity("Office 365 Sync Error for service #{$service->id}: " . $e->getMessage());
        }
    }

    // Update last run time
    update_option('office365_last_sync', date('Y-m-d H:i:s'));
});

/**
 * Hook: ServiceDelete
 *
 * Clean up module data when a service is deleted
 */
add_hook('ServiceDelete', 1, function ($vars) {
    $serviceId = $vars['serviceid'];

    // Check if this is an Office 365 service
    $service = Capsule::table('tblhosting')
        ->join('tblproducts', 'tblhosting.packageid', '=', 'tblproducts.id')
        ->where('tblhosting.id', $serviceId)
        ->select('tblproducts.servertype')
        ->first();

    if (!$service || $service->servertype !== 'office365') {
        return;
    }

    // Delete module data
    if (Capsule::schema()->hasTable('mod_office365_data')) {
        Capsule::table('mod_office365_data')
            ->where('service_id', $serviceId)
            ->delete();
    }

    logActivity("Office 365: Cleaned up data for deleted service #{$serviceId}");
});

/**
 * Hook: ProductEdit
 *
 * Create custom fields when saving Office 365 product
 */
add_hook('ProductEdit', 1, function ($vars) {
    $productId = $vars['pid'];

    // Get product module
    $product = Capsule::table('tblproducts')
        ->where('id', $productId)
        ->first();

    if (!$product || $product->servertype !== 'office365') {
        return;
    }

    // Ensure required custom fields exist
    $requiredFields = [
        'Customer ID' => 'text',
        'Tenant Domain' => 'text',
        'Subscription ID' => 'text',
    ];

    foreach ($requiredFields as $fieldName => $fieldType) {
        $existing = Capsule::table('tblcustomfields')
            ->where('type', 'product')
            ->where('relid', $productId)
            ->where('fieldname', $fieldName)
            ->first();

        if (!$existing) {
            Capsule::table('tblcustomfields')->insert([
                'type' => 'product',
                'relid' => $productId,
                'fieldname' => $fieldName,
                'fieldtype' => $fieldType,
                'description' => 'Office 365 ' . $fieldName,
                'fieldoptions' => '',
                'regexpr' => '',
                'adminonly' => 'on',
                'required' => '',
                'showorder' => '',
                'showinvoice' => '',
                'sortorder' => 0,
            ]);
        }
    }
});

/**
 * Hook: ShoppingCartValidateProductUpdate
 *
 * Validate configurable options for Office 365 products
 */
add_hook('ShoppingCartValidateProductUpdate', 1, function ($vars) {
    $productId = $vars['pid'];
    $configOptions = $vars['configoptions'] ?? [];

    // Get product module
    $product = Capsule::table('tblproducts')
        ->where('id', $productId)
        ->first();

    if (!$product || $product->servertype !== 'office365') {
        return [];
    }

    $errors = [];

    // Validate license quantity if present
    if (isset($configOptions['licenses'])) {
        $licenses = (int) $configOptions['licenses'];
        if ($licenses < 1) {
            $errors[] = 'License quantity must be at least 1';
        }
        if ($licenses > 10000) {
            $errors[] = 'License quantity cannot exceed 10,000';
        }
    }

    return $errors;
});

/**
 * Hook: InvoicePaid
 *
 * Handle license quantity changes on invoice payment (for upgrades)
 */
add_hook('InvoicePaid', 1, function ($vars) {
    $invoiceId = $vars['invoiceid'];

    // Get invoice items
    $items = Capsule::table('tblinvoiceitems')
        ->where('invoiceid', $invoiceId)
        ->where('type', 'Hosting')
        ->get();

    foreach ($items as $item) {
        if (empty($item->relid)) {
            continue;
        }

        // Check if this is an Office 365 service
        $service = Capsule::table('tblhosting')
            ->join('tblproducts', 'tblhosting.packageid', '=', 'tblproducts.id')
            ->where('tblhosting.id', $item->relid)
            ->select('tblproducts.servertype')
            ->first();

        if (!$service || $service->servertype !== 'office365') {
            continue;
        }

        // Log that payment was received for Office 365 service
        logActivity("Office 365: Payment received for service #{$item->relid}");
    }
});

/**
 * Helper function to get/set options
 */
if (!function_exists('get_option')) {
    function get_option($key) {
        $setting = Capsule::table('tblconfiguration')
            ->where('setting', $key)
            ->first();
        return $setting ? $setting->value : null;
    }
}

if (!function_exists('update_option')) {
    function update_option($key, $value) {
        $existing = Capsule::table('tblconfiguration')
            ->where('setting', $key)
            ->first();

        if ($existing) {
            Capsule::table('tblconfiguration')
                ->where('setting', $key)
                ->update(['value' => $value]);
        } else {
            Capsule::table('tblconfiguration')->insert([
                'setting' => $key,
                'value' => $value,
            ]);
        }
    }
}
