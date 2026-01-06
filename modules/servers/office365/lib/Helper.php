<?php
/**
 * Helper utilities for Office 365 Module
 *
 * Provides common utility functions for the module.
 */

namespace Office365;

use WHMCS\Database\Capsule;

class Helper
{
    /**
     * @var array Module parameters
     */
    private $params;

    /**
     * Constructor
     *
     * @param array $params Module parameters
     */
    public function __construct(array $params)
    {
        $this->params = $params;
    }

    /**
     * Get custom field value for a service
     *
     * @param int $serviceId
     * @param string $fieldName
     * @return string|null
     */
    public function getCustomField($serviceId, $fieldName)
    {
        // First check tblcustomfieldsvalues
        $hosting = Capsule::table('tblhosting')->where('id', $serviceId)->first();

        if (!$hosting) {
            return null;
        }

        // Look for custom field by name
        $field = Capsule::table('tblcustomfields')
            ->where('type', 'product')
            ->where('relid', $hosting->packageid)
            ->where('fieldname', 'LIKE', '%' . $fieldName . '%')
            ->first();

        if ($field) {
            $value = Capsule::table('tblcustomfieldsvalues')
                ->where('fieldid', $field->id)
                ->where('relid', $serviceId)
                ->first();

            return $value ? $value->value : null;
        }

        // Fallback: check service notes or custom options
        // Store in a separate office365 data table
        return $this->getModuleData($serviceId, $fieldName);
    }

    /**
     * Save custom field value for a service
     *
     * @param int $serviceId
     * @param string $fieldName
     * @param string $value
     * @return void
     */
    public function saveCustomField($serviceId, $fieldName, $value)
    {
        // Try to save to custom field first
        $hosting = Capsule::table('tblhosting')->where('id', $serviceId)->first();

        if ($hosting) {
            $field = Capsule::table('tblcustomfields')
                ->where('type', 'product')
                ->where('relid', $hosting->packageid)
                ->where('fieldname', 'LIKE', '%' . $fieldName . '%')
                ->first();

            if ($field) {
                $existing = Capsule::table('tblcustomfieldsvalues')
                    ->where('fieldid', $field->id)
                    ->where('relid', $serviceId)
                    ->first();

                if ($existing) {
                    Capsule::table('tblcustomfieldsvalues')
                        ->where('id', $existing->id)
                        ->update(['value' => $value]);
                } else {
                    Capsule::table('tblcustomfieldsvalues')->insert([
                        'fieldid' => $field->id,
                        'relid' => $serviceId,
                        'value' => $value,
                    ]);
                }

                return;
            }
        }

        // Fallback: save to module data table
        $this->saveModuleData($serviceId, $fieldName, $value);
    }

    /**
     * Get module data from custom storage
     *
     * @param int $serviceId
     * @param string $key
     * @return string|null
     */
    private function getModuleData($serviceId, $key)
    {
        $this->ensureModuleDataTable();

        $data = Capsule::table('mod_office365_data')
            ->where('service_id', $serviceId)
            ->where('data_key', $key)
            ->first();

        return $data ? $data->data_value : null;
    }

    /**
     * Save module data to custom storage
     *
     * @param int $serviceId
     * @param string $key
     * @param string $value
     * @return void
     */
    private function saveModuleData($serviceId, $key, $value)
    {
        $this->ensureModuleDataTable();

        $existing = Capsule::table('mod_office365_data')
            ->where('service_id', $serviceId)
            ->where('data_key', $key)
            ->first();

        if ($existing) {
            Capsule::table('mod_office365_data')
                ->where('id', $existing->id)
                ->update([
                    'data_value' => $value,
                    'updated_at' => date('Y-m-d H:i:s'),
                ]);
        } else {
            Capsule::table('mod_office365_data')->insert([
                'service_id' => $serviceId,
                'data_key' => $key,
                'data_value' => $value,
                'created_at' => date('Y-m-d H:i:s'),
                'updated_at' => date('Y-m-d H:i:s'),
            ]);
        }
    }

    /**
     * Ensure module data table exists
     *
     * @return void
     */
    private function ensureModuleDataTable()
    {
        static $checked = false;

        if ($checked) {
            return;
        }

        if (!Capsule::schema()->hasTable('mod_office365_data')) {
            Capsule::schema()->create('mod_office365_data', function ($table) {
                $table->increments('id');
                $table->integer('service_id')->unsigned();
                $table->string('data_key', 100);
                $table->text('data_value')->nullable();
                $table->timestamp('created_at')->nullable();
                $table->timestamp('updated_at')->nullable();
                $table->index(['service_id', 'data_key']);
            });
        }

        $checked = true;
    }

    /**
     * Generate a unique domain prefix for the customer
     *
     * @param array $params
     * @return string
     */
    public function generateDomain($params)
    {
        $base = '';

        // Use company name if available
        if (!empty($params['clientsdetails']['companyname'])) {
            $base = $params['clientsdetails']['companyname'];
        } else {
            // Fall back to first name + last name
            $base = $params['clientsdetails']['firstname'] . $params['clientsdetails']['lastname'];
        }

        // Clean up the domain name
        $base = preg_replace('/[^a-zA-Z0-9]/', '', $base);
        $base = strtolower($base);

        // Ensure minimum length
        if (strlen($base) < 3) {
            $base = $base . 'user';
        }

        // Truncate if too long
        if (strlen($base) > 20) {
            $base = substr($base, 0, 20);
        }

        // Add unique suffix using service ID and timestamp
        $suffix = substr(md5($params['serviceid'] . time()), 0, 6);

        return $base . $suffix;
    }

    /**
     * Generate a username for the admin user
     *
     * @param array $params
     * @return string
     */
    public function generateUsername($params)
    {
        $firstName = preg_replace('/[^a-zA-Z]/', '', $params['clientsdetails']['firstname']);
        $lastName = preg_replace('/[^a-zA-Z]/', '', $params['clientsdetails']['lastname']);

        // Format: first initial + last name
        $username = strtolower(substr($firstName, 0, 1) . $lastName);

        // Ensure minimum length
        if (strlen($username) < 3) {
            $username = 'admin';
        }

        return $username;
    }

    /**
     * Generate a secure password
     *
     * @param int $length
     * @return string
     */
    public function generatePassword($length = 16)
    {
        $uppercase = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
        $lowercase = 'abcdefghjkmnpqrstuvwxyz';
        $numbers = '23456789';
        $special = '!@#$%^&*';

        // Ensure password meets Microsoft complexity requirements
        $password = '';

        // At least one of each type
        $password .= $uppercase[random_int(0, strlen($uppercase) - 1)];
        $password .= $lowercase[random_int(0, strlen($lowercase) - 1)];
        $password .= $numbers[random_int(0, strlen($numbers) - 1)];
        $password .= $special[random_int(0, strlen($special) - 1)];

        // Fill the rest
        $allChars = $uppercase . $lowercase . $numbers . $special;
        for ($i = strlen($password); $i < $length; $i++) {
            $password .= $allChars[random_int(0, strlen($allChars) - 1)];
        }

        // Shuffle the password
        return str_shuffle($password);
    }

    /**
     * Get all module data for a service
     *
     * @param int $serviceId
     * @return array
     */
    public function getAllModuleData($serviceId)
    {
        $this->ensureModuleDataTable();

        $data = Capsule::table('mod_office365_data')
            ->where('service_id', $serviceId)
            ->get();

        $result = [];
        foreach ($data as $row) {
            $result[$row->data_key] = $row->data_value;
        }

        return $result;
    }

    /**
     * Delete all module data for a service
     *
     * @param int $serviceId
     * @return void
     */
    public function deleteAllModuleData($serviceId)
    {
        $this->ensureModuleDataTable();

        Capsule::table('mod_office365_data')
            ->where('service_id', $serviceId)
            ->delete();
    }

    /**
     * Validate email address
     *
     * @param string $email
     * @return bool
     */
    public function isValidEmail($email)
    {
        return filter_var($email, FILTER_VALIDATE_EMAIL) !== false;
    }

    /**
     * Validate domain name
     *
     * @param string $domain
     * @return bool
     */
    public function isValidDomain($domain)
    {
        return preg_match('/^[a-zA-Z0-9][a-zA-Z0-9-]{1,61}[a-zA-Z0-9]\.[a-zA-Z]{2,}$/', $domain);
    }

    /**
     * Get Microsoft Office 365 plans (for display purposes)
     *
     * @return array
     */
    public static function getOffice365Plans()
    {
        return [
            // Microsoft 365 Business
            'CFQ7TTC0LCHC:0001' => 'Microsoft 365 Business Basic',
            'CFQ7TTC0LCHC:0002' => 'Microsoft 365 Business Standard',
            'CFQ7TTC0LH18:0001' => 'Microsoft 365 Business Premium',
            'CFQ7TTC0LDPB:0001' => 'Microsoft 365 Apps for Business',

            // Microsoft 365 Enterprise
            'CFQ7TTC0LF8Q:0001' => 'Office 365 E1',
            'CFQ7TTC0LF8P:0001' => 'Office 365 E3',
            'CFQ7TTC0LF8R:0001' => 'Office 365 E5',

            // Microsoft 365 Enterprise
            'CFQ7TTC0LFLX:0001' => 'Microsoft 365 E3',
            'CFQ7TTC0LFLZ:0001' => 'Microsoft 365 E5',
            'CFQ7TTC0LH1B:0001' => 'Microsoft 365 F1',
            'CFQ7TTC0LH05:0001' => 'Microsoft 365 F3',

            // Exchange Online
            'CFQ7TTC0LH16:0001' => 'Exchange Online (Plan 1)',
            'CFQ7TTC0LH1P:0001' => 'Exchange Online (Plan 2)',

            // SharePoint Online
            'CFQ7TTC0LH0N:0001' => 'SharePoint Online (Plan 1)',
            'CFQ7TTC0LH0P:0001' => 'SharePoint Online (Plan 2)',

            // Other popular plans
            'CFQ7TTC0K8P2:0001' => 'Visio Plan 1',
            'CFQ7TTC0K8P5:0001' => 'Visio Plan 2',
            'CFQ7TTC0K8R4:0001' => 'Project Plan 1',
            'CFQ7TTC0K8R7:0001' => 'Project Plan 3',
            'CFQ7TTC0K8RC:0001' => 'Project Plan 5',
        ];
    }

    /**
     * Format license name for display
     *
     * @param string $skuPartNumber
     * @return string
     */
    public static function formatLicenseName($skuPartNumber)
    {
        $names = [
            'O365_BUSINESS_ESSENTIALS' => 'Microsoft 365 Business Basic',
            'O365_BUSINESS_PREMIUM' => 'Microsoft 365 Business Standard',
            'SPB' => 'Microsoft 365 Business Premium',
            'O365_BUSINESS' => 'Microsoft 365 Apps for Business',
            'STANDARDPACK' => 'Office 365 E1',
            'ENTERPRISEPACK' => 'Office 365 E3',
            'ENTERPRISEPREMIUM' => 'Office 365 E5',
            'SPE_E3' => 'Microsoft 365 E3',
            'SPE_E5' => 'Microsoft 365 E5',
            'SPE_F1' => 'Microsoft 365 F1',
            'M365_F1' => 'Microsoft 365 F3',
            'EXCHANGESTANDARD' => 'Exchange Online (Plan 1)',
            'EXCHANGEENTERPRISE' => 'Exchange Online (Plan 2)',
            'SHAREPOINTSTANDARD' => 'SharePoint Online (Plan 1)',
            'SHAREPOINTENTERPRISE' => 'SharePoint Online (Plan 2)',
            'VISIOCLIENT' => 'Visio Plan 2',
            'PROJECTPROFESSIONAL' => 'Project Plan 3',
            'PROJECTPREMIUM' => 'Project Plan 5',
            'POWER_BI_STANDARD' => 'Power BI (free)',
            'POWER_BI_PRO' => 'Power BI Pro',
            'TEAMS_EXPLORATORY' => 'Microsoft Teams Exploratory',
        ];

        return $names[$skuPartNumber] ?? $skuPartNumber;
    }

    /**
     * Log to WHMCS module log
     *
     * @param string $action
     * @param mixed $request
     * @param mixed $response
     * @param string|null $result
     * @return void
     */
    public function log($action, $request, $response, $result = null)
    {
        logModuleCall(
            'office365',
            $action,
            $request,
            $response,
            $result
        );
    }
}
