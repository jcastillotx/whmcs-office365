<?php
/**
 * Microsoft Graph API Client
 *
 * Handles authentication and API calls to Microsoft Graph API
 * for user and license management in customer tenants.
 */

namespace Office365;

class GraphApi
{
    /**
     * @var string Graph API base URL
     */
    private $baseUrl = 'https://graph.microsoft.com/v1.0';

    /**
     * @var string Microsoft login URL for OAuth
     */
    private $loginUrl = 'https://login.microsoftonline.com';

    /**
     * @var string Partner Tenant ID
     */
    private $tenantId;

    /**
     * @var string Client ID
     */
    private $clientId;

    /**
     * @var string Client Secret
     */
    private $clientSecret;

    /**
     * @var array Access tokens cache (per customer tenant)
     */
    private $accessTokens = [];

    /**
     * Constructor
     *
     * @param array $params Module parameters
     */
    public function __construct(array $params)
    {
        $this->tenantId = $params['configoption1'] ?? '';
        $this->clientId = $params['configoption2'] ?? '';
        $this->clientSecret = $params['configoption3'] ?? '';

        if (empty($this->tenantId) || empty($this->clientId) || empty($this->clientSecret)) {
            throw new \Exception('Missing API credentials. Please configure Tenant ID, Client ID, and Client Secret.');
        }
    }

    /**
     * Get OAuth2 access token for customer tenant
     *
     * @param string $customerTenantId
     * @return string
     * @throws \Exception
     */
    public function getAccessToken($customerTenantId)
    {
        if (!empty($this->accessTokens[$customerTenantId])) {
            return $this->accessTokens[$customerTenantId];
        }

        // Use partner credentials to get token for customer tenant
        // This requires partner consent to manage customer tenants
        $tokenUrl = $this->loginUrl . '/' . $customerTenantId . '/oauth2/v2.0/token';

        $postData = [
            'grant_type' => 'client_credentials',
            'client_id' => $this->clientId,
            'client_secret' => $this->clientSecret,
            'scope' => 'https://graph.microsoft.com/.default',
        ];

        $response = $this->makeRequest($tokenUrl, 'POST', $postData, false);

        if (empty($response['access_token'])) {
            throw new \Exception('Failed to obtain Graph API access token: ' . json_encode($response));
        }

        $this->accessTokens[$customerTenantId] = $response['access_token'];

        return $this->accessTokens[$customerTenantId];
    }

    /**
     * Create a new user in customer tenant
     *
     * @param string $customerTenantId
     * @param array $userData
     * @return array
     * @throws \Exception
     */
    public function createUser($customerTenantId, array $userData)
    {
        $endpoint = '/users';

        $payload = [
            'accountEnabled' => $userData['accountEnabled'] ?? true,
            'displayName' => $userData['displayName'],
            'mailNickname' => $userData['mailNickname'],
            'userPrincipalName' => $userData['userPrincipalName'],
            'passwordProfile' => [
                'forceChangePasswordNextSignIn' => $userData['passwordProfile']['forceChangePasswordNextSignIn'] ?? true,
                'password' => $userData['passwordProfile']['password'],
            ],
            'usageLocation' => $userData['usageLocation'] ?? 'US',
        ];

        // Add optional fields
        if (!empty($userData['givenName'])) {
            $payload['givenName'] = $userData['givenName'];
        }
        if (!empty($userData['surname'])) {
            $payload['surname'] = $userData['surname'];
        }
        if (!empty($userData['jobTitle'])) {
            $payload['jobTitle'] = $userData['jobTitle'];
        }
        if (!empty($userData['department'])) {
            $payload['department'] = $userData['department'];
        }
        if (!empty($userData['mobilePhone'])) {
            $payload['mobilePhone'] = $userData['mobilePhone'];
        }

        return $this->makeApiRequest($customerTenantId, $endpoint, 'POST', $payload);
    }

    /**
     * Get user by ID
     *
     * @param string $customerTenantId
     * @param string $userId
     * @return array
     * @throws \Exception
     */
    public function getUser($customerTenantId, $userId)
    {
        $endpoint = '/users/' . $userId;

        return $this->makeApiRequest($customerTenantId, $endpoint, 'GET');
    }

    /**
     * Get user by User Principal Name (email)
     *
     * @param string $customerTenantId
     * @param string $upn
     * @return array|null
     * @throws \Exception
     */
    public function getUserByUpn($customerTenantId, $upn)
    {
        $endpoint = '/users/' . urlencode($upn);

        try {
            return $this->makeApiRequest($customerTenantId, $endpoint, 'GET');
        } catch (\Exception $e) {
            if (strpos($e->getMessage(), '404') !== false) {
                return null;
            }
            throw $e;
        }
    }

    /**
     * Get all users in customer tenant
     *
     * @param string $customerTenantId
     * @param int $top Max results
     * @return array
     * @throws \Exception
     */
    public function getUsers($customerTenantId, $top = 100)
    {
        $endpoint = '/users?$top=' . $top . '&$select=id,displayName,userPrincipalName,mail,accountEnabled,assignedLicenses,usageLocation';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'] ?? [];
    }

    /**
     * Update user
     *
     * @param string $customerTenantId
     * @param string $userId
     * @param array $userData
     * @return array
     * @throws \Exception
     */
    public function updateUser($customerTenantId, $userId, array $userData)
    {
        $endpoint = '/users/' . $userId;

        return $this->makeApiRequest($customerTenantId, $endpoint, 'PATCH', $userData);
    }

    /**
     * Delete user
     *
     * @param string $customerTenantId
     * @param string $userId
     * @return bool
     * @throws \Exception
     */
    public function deleteUser($customerTenantId, $userId)
    {
        $endpoint = '/users/' . $userId;

        $this->makeApiRequest($customerTenantId, $endpoint, 'DELETE');

        return true;
    }

    /**
     * Reset user password
     *
     * @param string $customerTenantId
     * @param string $userId
     * @param string $newPassword
     * @param bool $forceChangeOnNextLogin
     * @return array
     * @throws \Exception
     */
    public function resetPassword($customerTenantId, $userId, $newPassword, $forceChangeOnNextLogin = true)
    {
        $endpoint = '/users/' . $userId;

        $payload = [
            'passwordProfile' => [
                'forceChangePasswordNextSignIn' => $forceChangeOnNextLogin,
                'password' => $newPassword,
            ],
        ];

        return $this->makeApiRequest($customerTenantId, $endpoint, 'PATCH', $payload);
    }

    /**
     * Enable or disable user account
     *
     * @param string $customerTenantId
     * @param string $userId
     * @param bool $enabled
     * @return array
     * @throws \Exception
     */
    public function setAccountEnabled($customerTenantId, $userId, $enabled)
    {
        $endpoint = '/users/' . $userId;

        $payload = [
            'accountEnabled' => $enabled,
        ];

        return $this->makeApiRequest($customerTenantId, $endpoint, 'PATCH', $payload);
    }

    /**
     * Get subscribed SKUs (available licenses) for customer tenant
     *
     * @param string $customerTenantId
     * @return array
     * @throws \Exception
     */
    public function getSubscribedSkus($customerTenantId)
    {
        $endpoint = '/subscribedSkus';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'] ?? [];
    }

    /**
     * Assign license to user
     *
     * @param string $customerTenantId
     * @param string $userId
     * @param string $skuId
     * @param array $disabledPlans Optional service plans to disable
     * @return array
     * @throws \Exception
     */
    public function assignLicense($customerTenantId, $userId, $skuId, array $disabledPlans = [])
    {
        $endpoint = '/users/' . $userId . '/assignLicense';

        $payload = [
            'addLicenses' => [
                [
                    'skuId' => $skuId,
                    'disabledPlans' => $disabledPlans,
                ],
            ],
            'removeLicenses' => [],
        ];

        return $this->makeApiRequest($customerTenantId, $endpoint, 'POST', $payload);
    }

    /**
     * Remove license from user
     *
     * @param string $customerTenantId
     * @param string $userId
     * @param string $skuId
     * @return array
     * @throws \Exception
     */
    public function removeLicense($customerTenantId, $userId, $skuId)
    {
        $endpoint = '/users/' . $userId . '/assignLicense';

        $payload = [
            'addLicenses' => [],
            'removeLicenses' => [$skuId],
        ];

        return $this->makeApiRequest($customerTenantId, $endpoint, 'POST', $payload);
    }

    /**
     * Get user's assigned licenses
     *
     * @param string $customerTenantId
     * @param string $userId
     * @return array
     * @throws \Exception
     */
    public function getUserLicenses($customerTenantId, $userId)
    {
        $endpoint = '/users/' . $userId . '/licenseDetails';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'] ?? [];
    }

    /**
     * Get organization/tenant info
     *
     * @param string $customerTenantId
     * @return array
     * @throws \Exception
     */
    public function getOrganization($customerTenantId)
    {
        $endpoint = '/organization';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'][0] ?? [];
    }

    /**
     * Get domains for tenant
     *
     * @param string $customerTenantId
     * @return array
     * @throws \Exception
     */
    public function getDomains($customerTenantId)
    {
        $endpoint = '/domains';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'] ?? [];
    }

    /**
     * Add domain to tenant
     *
     * @param string $customerTenantId
     * @param string $domainName
     * @return array
     * @throws \Exception
     */
    public function addDomain($customerTenantId, $domainName)
    {
        $endpoint = '/domains';

        $payload = [
            'id' => $domainName,
        ];

        return $this->makeApiRequest($customerTenantId, $endpoint, 'POST', $payload);
    }

    /**
     * Verify domain
     *
     * @param string $customerTenantId
     * @param string $domainName
     * @return array
     * @throws \Exception
     */
    public function verifyDomain($customerTenantId, $domainName)
    {
        $endpoint = '/domains/' . $domainName . '/verify';

        return $this->makeApiRequest($customerTenantId, $endpoint, 'POST', []);
    }

    /**
     * Get groups in tenant
     *
     * @param string $customerTenantId
     * @return array
     * @throws \Exception
     */
    public function getGroups($customerTenantId)
    {
        $endpoint = '/groups?$select=id,displayName,description,mail,mailEnabled,securityEnabled';

        $response = $this->makeApiRequest($customerTenantId, $endpoint, 'GET');

        return $response['value'] ?? [];
    }

    /**
     * Add user to group
     *
     * @param string $customerTenantId
     * @param string $groupId
     * @param string $userId
     * @return bool
     * @throws \Exception
     */
    public function addUserToGroup($customerTenantId, $groupId, $userId)
    {
        $endpoint = '/groups/' . $groupId . '/members/$ref';

        $payload = [
            '@odata.id' => $this->baseUrl . '/directoryObjects/' . $userId,
        ];

        $this->makeApiRequest($customerTenantId, $endpoint, 'POST', $payload);

        return true;
    }

    /**
     * Remove user from group
     *
     * @param string $customerTenantId
     * @param string $groupId
     * @param string $userId
     * @return bool
     * @throws \Exception
     */
    public function removeUserFromGroup($customerTenantId, $groupId, $userId)
    {
        $endpoint = '/groups/' . $groupId . '/members/' . $userId . '/$ref';

        $this->makeApiRequest($customerTenantId, $endpoint, 'DELETE');

        return true;
    }

    /**
     * Make authenticated API request
     *
     * @param string $customerTenantId
     * @param string $endpoint
     * @param string $method
     * @param array|null $data
     * @return array
     * @throws \Exception
     */
    private function makeApiRequest($customerTenantId, $endpoint, $method = 'GET', $data = null)
    {
        $url = $this->baseUrl . $endpoint;
        $token = $this->getAccessToken($customerTenantId);

        $headers = [
            'Authorization: Bearer ' . $token,
            'Content-Type: application/json',
            'Accept: application/json',
        ];

        return $this->makeRequest($url, $method, $data, true, $headers);
    }

    /**
     * Make HTTP request
     *
     * @param string $url
     * @param string $method
     * @param array|null $data
     * @param bool $json
     * @param array $headers
     * @return array
     * @throws \Exception
     */
    private function makeRequest($url, $method = 'GET', $data = null, $json = true, $headers = [])
    {
        $ch = curl_init();

        curl_setopt($ch, CURLOPT_URL, $url);
        curl_setopt($ch, CURLOPT_RETURNTRANSFER, true);
        curl_setopt($ch, CURLOPT_TIMEOUT, 60);
        curl_setopt($ch, CURLOPT_SSL_VERIFYPEER, true);

        if (!empty($headers)) {
            curl_setopt($ch, CURLOPT_HTTPHEADER, $headers);
        }

        switch (strtoupper($method)) {
            case 'POST':
                curl_setopt($ch, CURLOPT_POST, true);
                if ($data) {
                    curl_setopt($ch, CURLOPT_POSTFIELDS, $json ? json_encode($data) : http_build_query($data));
                }
                break;
            case 'PATCH':
                curl_setopt($ch, CURLOPT_CUSTOMREQUEST, 'PATCH');
                if ($data) {
                    curl_setopt($ch, CURLOPT_POSTFIELDS, json_encode($data));
                }
                break;
            case 'PUT':
                curl_setopt($ch, CURLOPT_CUSTOMREQUEST, 'PUT');
                if ($data) {
                    curl_setopt($ch, CURLOPT_POSTFIELDS, json_encode($data));
                }
                break;
            case 'DELETE':
                curl_setopt($ch, CURLOPT_CUSTOMREQUEST, 'DELETE');
                break;
        }

        $response = curl_exec($ch);
        $httpCode = curl_getinfo($ch, CURLINFO_HTTP_CODE);
        $error = curl_error($ch);

        curl_close($ch);

        if ($error) {
            throw new \Exception('cURL Error: ' . $error);
        }

        // 204 No Content is success for DELETE operations
        if ($httpCode === 204) {
            return [];
        }

        $decoded = json_decode($response, true);

        if ($httpCode >= 400) {
            $errorMessage = $decoded['error']['message'] ?? $decoded['error_description'] ?? $response;
            throw new \Exception('Graph API Error (' . $httpCode . '): ' . $errorMessage);
        }

        return $decoded ?: [];
    }
}
