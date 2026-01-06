<?php
/**
 * Microsoft Partner Center API Client
 *
 * Handles authentication and API calls to Microsoft Partner Center
 * for CSP (Cloud Solution Provider) operations.
 */

namespace Office365;

class PartnerCenterApi
{
    /**
     * @var string Partner Center API base URL
     */
    private $baseUrl = 'https://api.partnercenter.microsoft.com';

    /**
     * @var string Microsoft login URL for OAuth
     */
    private $loginUrl = 'https://login.microsoftonline.com';

    /**
     * @var string Tenant ID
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
     * @var string Access Token
     */
    private $accessToken;

    /**
     * @var bool Sandbox mode
     */
    private $sandboxMode = false;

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
        $this->sandboxMode = ($params['configoption9'] ?? '') === 'on';

        if (empty($this->tenantId) || empty($this->clientId) || empty($this->clientSecret)) {
            throw new \Exception('Missing API credentials. Please configure Tenant ID, Client ID, and Client Secret.');
        }
    }

    /**
     * Get OAuth2 access token
     *
     * @return string
     * @throws \Exception
     */
    public function getAccessToken()
    {
        if (!empty($this->accessToken)) {
            return $this->accessToken;
        }

        $tokenUrl = $this->loginUrl . '/' . $this->tenantId . '/oauth2/token';

        $postData = [
            'grant_type' => 'client_credentials',
            'client_id' => $this->clientId,
            'client_secret' => $this->clientSecret,
            'resource' => 'https://api.partnercenter.microsoft.com',
        ];

        $response = $this->makeRequest($tokenUrl, 'POST', $postData, false);

        if (empty($response['access_token'])) {
            throw new \Exception('Failed to obtain access token: ' . json_encode($response));
        }

        $this->accessToken = $response['access_token'];

        return $this->accessToken;
    }

    /**
     * Create a new customer
     *
     * @param array $customerData
     * @return array
     * @throws \Exception
     */
    public function createCustomer(array $customerData)
    {
        $endpoint = '/v1/customers';

        // Sanitize domain - remove invalid characters
        $domain = preg_replace('/[^a-zA-Z0-9]/', '', $customerData['domain']);
        $domain = strtolower($domain);

        $payload = [
            'companyProfile' => [
                'domain' => $domain . '.onmicrosoft.com',
                'companyName' => $customerData['companyName'],
                'tenantId' => null,
            ],
            'billingProfile' => [
                'email' => $customerData['email'],
                'culture' => 'en-US',
                'language' => 'en',
                'companyName' => $customerData['companyName'],
                'defaultAddress' => [
                    'firstName' => $customerData['firstName'],
                    'lastName' => $customerData['lastName'],
                    'addressLine1' => $customerData['addressLine1'] ?: 'Not Provided',
                    'addressLine2' => $customerData['addressLine2'] ?? '',
                    'city' => $customerData['city'] ?: 'Not Provided',
                    'state' => $customerData['state'] ?? '',
                    'postalCode' => $customerData['postalCode'] ?: '00000',
                    'country' => $this->getValidCountryCode($customerData['country']),
                    'phoneNumber' => $customerData['phoneNumber'] ?? '',
                ],
            ],
        ];

        return $this->makeApiRequest($endpoint, 'POST', $payload);
    }

    /**
     * Get customer by ID
     *
     * @param string $customerId
     * @return array
     * @throws \Exception
     */
    public function getCustomer($customerId)
    {
        $endpoint = '/v1/customers/' . $customerId;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get all customers
     *
     * @param int $offset
     * @param int $limit
     * @return array
     * @throws \Exception
     */
    public function getCustomers($offset = 0, $limit = 100)
    {
        $endpoint = '/v1/customers?offset=' . $offset . '&size=' . $limit;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Search for customer by domain
     *
     * @param string $domain
     * @return array|null
     * @throws \Exception
     */
    public function findCustomerByDomain($domain)
    {
        $endpoint = '/v1/customers?filter={"Field":"Domain","Value":"' . $domain . '","Operator":"starts_with"}';

        $result = $this->makeApiRequest($endpoint, 'GET');

        return $result['items'][0] ?? null;
    }

    /**
     * Create an order for a customer
     *
     * @param string $customerId
     * @param array $orderData
     * @return array
     * @throws \Exception
     */
    public function createOrder($customerId, array $orderData)
    {
        $endpoint = '/v1/customers/' . $customerId . '/orders';

        $payload = [
            'referenceCustomerId' => $customerId,
            'lineItems' => [
                [
                    'lineItemNumber' => 0,
                    'offerId' => $orderData['offerId'],
                    'quantity' => $orderData['quantity'],
                    'termDuration' => $this->getTermDuration($orderData['billingCycle'] ?? 'monthly'),
                    'billingCycle' => $orderData['billingCycle'] ?? 'monthly',
                ],
            ],
        ];

        return $this->makeApiRequest($endpoint, 'POST', $payload);
    }

    /**
     * Get order by ID
     *
     * @param string $customerId
     * @param string $orderId
     * @return array
     * @throws \Exception
     */
    public function getOrder($customerId, $orderId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/orders/' . $orderId;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get all orders for a customer
     *
     * @param string $customerId
     * @return array
     * @throws \Exception
     */
    public function getOrders($customerId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/orders';

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get subscription by ID
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function getSubscription($customerId, $subscriptionId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get all subscriptions for a customer
     *
     * @param string $customerId
     * @return array
     * @throws \Exception
     */
    public function getSubscriptions($customerId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions';

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Update subscription quantity
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @param int $quantity
     * @return array
     * @throws \Exception
     */
    public function updateSubscriptionQuantity($customerId, $subscriptionId, $quantity)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId;

        // Get current subscription first
        $subscription = $this->getSubscription($customerId, $subscriptionId);

        $subscription['quantity'] = $quantity;

        return $this->makeApiRequest($endpoint, 'PATCH', $subscription);
    }

    /**
     * Suspend subscription
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function suspendSubscription($customerId, $subscriptionId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId;

        $subscription = $this->getSubscription($customerId, $subscriptionId);
        $subscription['status'] = 'suspended';

        return $this->makeApiRequest($endpoint, 'PATCH', $subscription);
    }

    /**
     * Activate subscription
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function activateSubscription($customerId, $subscriptionId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId;

        $subscription = $this->getSubscription($customerId, $subscriptionId);
        $subscription['status'] = 'active';

        return $this->makeApiRequest($endpoint, 'PATCH', $subscription);
    }

    /**
     * Cancel subscription
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function cancelSubscription($customerId, $subscriptionId)
    {
        // Microsoft doesn't allow direct cancellation for most subscriptions
        // Instead, we suspend and set quantity to 0 for the next billing cycle
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId;

        $subscription = $this->getSubscription($customerId, $subscriptionId);
        $subscription['status'] = 'suspended';
        $subscription['autoRenewEnabled'] = false;

        return $this->makeApiRequest($endpoint, 'PATCH', $subscription);
    }

    /**
     * Get available subscription transitions (upgrades/downgrades)
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function getSubscriptionTransitions($customerId, $subscriptionId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId . '/transitions';

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Transition subscription to new offer
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @param string $targetOfferId
     * @param int $quantity
     * @return array
     * @throws \Exception
     */
    public function transitionSubscription($customerId, $subscriptionId, $targetOfferId, $quantity)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId . '/transitions';

        $payload = [
            'toOfferId' => $targetOfferId,
            'quantity' => $quantity,
        ];

        return $this->makeApiRequest($endpoint, 'POST', $payload);
    }

    /**
     * Get available offers
     *
     * @param string $country
     * @return array
     * @throws \Exception
     */
    public function getOffers($country = 'US')
    {
        $endpoint = '/v1/offers?country=' . $country;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get offer by ID
     *
     * @param string $offerId
     * @param string $country
     * @return array
     * @throws \Exception
     */
    public function getOffer($offerId, $country = 'US')
    {
        $endpoint = '/v1/offers/' . $offerId . '?country=' . $country;

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get subscribed SKUs for a customer
     *
     * @param string $customerId
     * @return array
     * @throws \Exception
     */
    public function getSubscribedSkus($customerId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscribedskus';

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Get usage records for a subscription
     *
     * @param string $customerId
     * @param string $subscriptionId
     * @return array
     * @throws \Exception
     */
    public function getUsageRecords($customerId, $subscriptionId)
    {
        $endpoint = '/v1/customers/' . $customerId . '/subscriptions/' . $subscriptionId . '/usagerecords/resources';

        return $this->makeApiRequest($endpoint, 'GET');
    }

    /**
     * Make authenticated API request
     *
     * @param string $endpoint
     * @param string $method
     * @param array|null $data
     * @return array
     * @throws \Exception
     */
    private function makeApiRequest($endpoint, $method = 'GET', $data = null)
    {
        $url = $this->baseUrl . $endpoint;
        $token = $this->getAccessToken();

        $headers = [
            'Authorization: Bearer ' . $token,
            'Content-Type: application/json',
            'Accept: application/json',
            'MS-RequestId: ' . $this->generateGuid(),
            'MS-CorrelationId: ' . $this->generateGuid(),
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

        $decoded = json_decode($response, true);

        if ($httpCode >= 400) {
            $errorMessage = $decoded['message'] ?? $decoded['error_description'] ?? $response;
            throw new \Exception('API Error (' . $httpCode . '): ' . $errorMessage);
        }

        return $decoded ?: [];
    }

    /**
     * Generate a GUID
     *
     * @return string
     */
    private function generateGuid()
    {
        return sprintf(
            '%04x%04x-%04x-%04x-%04x-%04x%04x%04x',
            mt_rand(0, 0xffff),
            mt_rand(0, 0xffff),
            mt_rand(0, 0xffff),
            mt_rand(0, 0x0fff) | 0x4000,
            mt_rand(0, 0x3fff) | 0x8000,
            mt_rand(0, 0xffff),
            mt_rand(0, 0xffff),
            mt_rand(0, 0xffff)
        );
    }

    /**
     * Get valid country code
     *
     * @param string $country
     * @return string
     */
    private function getValidCountryCode($country)
    {
        // Ensure 2-letter ISO country code
        $country = strtoupper(trim($country));

        if (strlen($country) !== 2) {
            return 'US'; // Default to US
        }

        return $country;
    }

    /**
     * Get term duration based on billing cycle
     *
     * @param string $billingCycle
     * @return string
     */
    private function getTermDuration($billingCycle)
    {
        switch (strtolower($billingCycle)) {
            case 'annual':
            case 'yearly':
                return 'P1Y'; // 1 year
            case 'triennial':
                return 'P3Y'; // 3 years
            default:
                return 'P1M'; // 1 month
        }
    }
}
