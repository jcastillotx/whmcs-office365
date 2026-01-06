<div class="office365-admin">
    <div class="row">
        <div class="col-md-6">
            <div class="panel panel-info">
                <div class="panel-heading">
                    <h3 class="panel-title">Subscription Details</h3>
                </div>
                <div class="panel-body">
                    <table class="table table-condensed">
                        <tr>
                            <th width="40%">Customer ID:</th>
                            <td>{$customerId|escape:'html'}</td>
                        </tr>
                        <tr>
                            <th>Tenant Domain:</th>
                            <td>{$tenantDomain|escape:'html'}</td>
                        </tr>
                        <tr>
                            <th>Subscription ID:</th>
                            <td>{$subscriptionId|escape:'html'}</td>
                        </tr>
                        <tr>
                            <th>Order ID:</th>
                            <td>{$orderId|escape:'html'}</td>
                        </tr>
                        {if $subscription}
                        <tr>
                            <th>Status:</th>
                            <td>
                                {if $subscription.status == 'active'}
                                    <span class="label label-success">Active</span>
                                {elseif $subscription.status == 'suspended'}
                                    <span class="label label-warning">Suspended</span>
                                {else}
                                    <span class="label label-default">{$subscription.status|escape:'html'}</span>
                                {/if}
                            </td>
                        </tr>
                        <tr>
                            <th>Offer ID:</th>
                            <td>{$subscription.offerId|escape:'html'}</td>
                        </tr>
                        <tr>
                            <th>Quantity:</th>
                            <td>{$subscription.quantity|escape:'html'}</td>
                        </tr>
                        <tr>
                            <th>Billing Cycle:</th>
                            <td>{$subscription.billingCycle|escape:'html'|ucfirst}</td>
                        </tr>
                        <tr>
                            <th>Auto Renew:</th>
                            <td>
                                {if $subscription.autoRenewEnabled}
                                    <span class="label label-success">Yes</span>
                                {else}
                                    <span class="label label-danger">No</span>
                                {/if}
                            </td>
                        </tr>
                        {/if}
                    </table>
                </div>
            </div>
        </div>
        <div class="col-md-6">
            <div class="panel panel-default">
                <div class="panel-heading">
                    <h3 class="panel-title">Quick Links</h3>
                </div>
                <div class="panel-body">
                    <a href="https://partner.microsoft.com/dashboard/customers/{$customerId|escape:'url'}" target="_blank" class="btn btn-primary btn-block">
                        <i class="fas fa-external-link-alt"></i> View in Partner Center
                    </a>
                    <a href="https://admin.microsoft.com/?domain_hint={$tenantDomain|escape:'url'}" target="_blank" class="btn btn-info btn-block">
                        <i class="fas fa-cog"></i> Microsoft Admin Center
                    </a>
                    <a href="https://entra.microsoft.com/?domain_hint={$tenantDomain|escape:'url'}" target="_blank" class="btn btn-default btn-block">
                        <i class="fas fa-users"></i> Microsoft Entra Admin Center
                    </a>
                </div>
            </div>

            <div class="panel panel-warning">
                <div class="panel-heading">
                    <h3 class="panel-title">Administrative Actions</h3>
                </div>
                <div class="panel-body">
                    <form method="post" action="">
                        <input type="hidden" name="modop" value="custom">
                        <button type="submit" name="a" value="Sync Subscription" class="btn btn-default btn-block">
                            <i class="fas fa-sync"></i> Sync Subscription Data
                        </button>
                    </form>
                </div>
            </div>
        </div>
    </div>

    {if $users}
    <div class="panel panel-default">
        <div class="panel-heading">
            <h3 class="panel-title">Users ({$users|count})</h3>
        </div>
        <div class="panel-body">
            <table class="table table-striped table-hover datatable">
                <thead>
                    <tr>
                        <th>Display Name</th>
                        <th>User Principal Name</th>
                        <th>Status</th>
                        <th>Licenses</th>
                        <th>Usage Location</th>
                    </tr>
                </thead>
                <tbody>
                    {foreach $users as $user}
                    <tr>
                        <td>{$user.displayName|escape:'html'}</td>
                        <td>{$user.userPrincipalName|escape:'html'}</td>
                        <td>
                            {if $user.accountEnabled}
                                <span class="label label-success">Active</span>
                            {else}
                                <span class="label label-danger">Disabled</span>
                            {/if}
                        </td>
                        <td>{$user.assignedLicenses|count}</td>
                        <td>{$user.usageLocation|escape:'html'}</td>
                    </tr>
                    {/foreach}
                </tbody>
            </table>
        </div>
    </div>
    {/if}

    {if $licenses}
    <div class="panel panel-default">
        <div class="panel-heading">
            <h3 class="panel-title">Subscribed Licenses</h3>
        </div>
        <div class="panel-body">
            <table class="table table-striped">
                <thead>
                    <tr>
                        <th>SKU</th>
                        <th>Available</th>
                        <th>Consumed</th>
                        <th>Total</th>
                    </tr>
                </thead>
                <tbody>
                    {foreach $licenses as $license}
                    <tr>
                        <td>
                            <strong>{$license.skuPartNumber|escape:'html'}</strong><br>
                            <small class="text-muted">{$license.skuId|escape:'html'}</small>
                        </td>
                        <td>{$license.prepaidUnits.enabled - $license.consumedUnits}</td>
                        <td>{$license.consumedUnits}</td>
                        <td>{$license.prepaidUnits.enabled}</td>
                    </tr>
                    {/foreach}
                </tbody>
            </table>
        </div>
    </div>
    {/if}
</div>
