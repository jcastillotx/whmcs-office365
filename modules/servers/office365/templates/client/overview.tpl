<div class="office365-overview">
    <div class="row">
        <div class="col-md-6">
            <div class="panel panel-default">
                <div class="panel-heading">
                    <h3 class="panel-title">Subscription Information</h3>
                </div>
                <div class="panel-body">
                    <table class="table table-condensed">
                        <tr>
                            <td><strong>Tenant Domain:</strong></td>
                            <td>{$tenantDomain|escape:'html'}</td>
                        </tr>
                        {if $subscription}
                        <tr>
                            <td><strong>Status:</strong></td>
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
                            <td><strong>Licenses:</strong></td>
                            <td>{$subscription.quantity|escape:'html'}</td>
                        </tr>
                        <tr>
                            <td><strong>Billing Cycle:</strong></td>
                            <td>{$subscription.billingCycle|escape:'html'|ucfirst}</td>
                        </tr>
                        {/if}
                    </table>
                </div>
            </div>
        </div>
        <div class="col-md-6">
            <div class="panel panel-default">
                <div class="panel-heading">
                    <h3 class="panel-title">Quick Actions</h3>
                </div>
                <div class="panel-body">
                    <div class="row">
                        <div class="col-xs-6 col-sm-4 text-center mb-3">
                            <a href="{$portalUrl}" target="_blank" class="btn btn-primary btn-block">
                                <i class="fas fa-sign-in-alt"></i><br>
                                Office 365 Portal
                            </a>
                        </div>
                        <div class="col-xs-6 col-sm-4 text-center mb-3">
                            <a href="{$adminUrl}" target="_blank" class="btn btn-info btn-block">
                                <i class="fas fa-cog"></i><br>
                                Admin Center
                            </a>
                        </div>
                        <div class="col-xs-6 col-sm-4 text-center mb-3">
                            <a href="https://outlook.office.com" target="_blank" class="btn btn-default btn-block">
                                <i class="fas fa-envelope"></i><br>
                                Outlook
                            </a>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </div>

    {if $provisioningType == 'extended' && $users}
    <div class="panel panel-default">
        <div class="panel-heading">
            <h3 class="panel-title">
                Users
                <button type="button" class="btn btn-success btn-xs pull-right" data-toggle="modal" data-target="#createUserModal">
                    <i class="fas fa-plus"></i> Create User
                </button>
            </h3>
        </div>
        <div class="panel-body">
            <div class="table-responsive">
                <table class="table table-striped table-hover">
                    <thead>
                        <tr>
                            <th>Display Name</th>
                            <th>Username</th>
                            <th>Status</th>
                            <th>Licenses</th>
                            <th>Actions</th>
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
                            <td>
                                {if $user.assignedLicenses}
                                    {$user.assignedLicenses|count} license(s)
                                {else}
                                    <span class="text-muted">None</span>
                                {/if}
                            </td>
                            <td>
                                <div class="btn-group btn-group-xs">
                                    <button type="button" class="btn btn-default" onclick="resetPassword('{$user.id}')" title="Reset Password">
                                        <i class="fas fa-key"></i>
                                    </button>
                                    <button type="button" class="btn btn-default" onclick="manageLicenses('{$user.id}')" title="Manage Licenses">
                                        <i class="fas fa-id-card"></i>
                                    </button>
                                    <button type="button" class="btn btn-danger" onclick="deleteUser('{$user.id}')" title="Delete User">
                                        <i class="fas fa-trash"></i>
                                    </button>
                                </div>
                            </td>
                        </tr>
                        {foreachelse}
                        <tr>
                            <td colspan="5" class="text-center text-muted">No users found</td>
                        </tr>
                        {/foreach}
                    </tbody>
                </table>
            </div>
        </div>
    </div>
    {/if}

    {if $licenses}
    <div class="panel panel-default">
        <div class="panel-heading">
            <h3 class="panel-title">Available Licenses</h3>
        </div>
        <div class="panel-body">
            <div class="table-responsive">
                <table class="table table-striped">
                    <thead>
                        <tr>
                            <th>License</th>
                            <th>Available</th>
                            <th>Consumed</th>
                            <th>Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        {foreach $licenses as $license}
                        <tr>
                            <td>{$license.skuPartNumber|escape:'html'}</td>
                            <td>{$license.prepaidUnits.enabled - $license.consumedUnits}</td>
                            <td>{$license.consumedUnits}</td>
                            <td>{$license.prepaidUnits.enabled}</td>
                        </tr>
                        {/foreach}
                    </tbody>
                </table>
            </div>
        </div>
    </div>
    {/if}
</div>

<!-- Create User Modal -->
<div class="modal fade" id="createUserModal" tabindex="-1" role="dialog">
    <div class="modal-dialog" role="document">
        <div class="modal-content">
            <form id="createUserForm" method="post">
                <div class="modal-header">
                    <button type="button" class="close" data-dismiss="modal">&times;</button>
                    <h4 class="modal-title">Create New User</h4>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label for="display_name">Display Name *</label>
                        <input type="text" class="form-control" id="display_name" name="display_name" required>
                    </div>
                    <div class="form-group">
                        <label for="mail_nickname">Username *</label>
                        <div class="input-group">
                            <input type="text" class="form-control" id="mail_nickname" name="mail_nickname" required>
                            <span class="input-group-addon">@{$tenantDomain|escape:'html'}</span>
                        </div>
                    </div>
                    <div class="form-group">
                        <label for="password">Password (leave blank to auto-generate)</label>
                        <input type="password" class="form-control" id="password" name="password">
                    </div>
                </div>
                <div class="modal-footer">
                    <button type="button" class="btn btn-default" data-dismiss="modal">Cancel</button>
                    <button type="submit" class="btn btn-primary">Create User</button>
                </div>
            </form>
        </div>
    </div>
</div>

<!-- Reset Password Modal -->
<div class="modal fade" id="resetPasswordModal" tabindex="-1" role="dialog">
    <div class="modal-dialog" role="document">
        <div class="modal-content">
            <form id="resetPasswordForm" method="post">
                <input type="hidden" name="user_id" id="reset_user_id">
                <div class="modal-header">
                    <button type="button" class="close" data-dismiss="modal">&times;</button>
                    <h4 class="modal-title">Reset Password</h4>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label for="new_password">New Password (leave blank to auto-generate)</label>
                        <input type="password" class="form-control" id="new_password" name="new_password">
                    </div>
                </div>
                <div class="modal-footer">
                    <button type="button" class="btn btn-default" data-dismiss="modal">Cancel</button>
                    <button type="submit" class="btn btn-primary">Reset Password</button>
                </div>
            </form>
        </div>
    </div>
</div>

<style>
.office365-overview .panel-title {
    display: flex;
    justify-content: space-between;
    align-items: center;
}
.office365-overview .mb-3 {
    margin-bottom: 15px;
}
.office365-overview .btn-block i {
    font-size: 24px;
    margin-bottom: 5px;
}
</style>

<script>
function resetPassword(userId) {
    $('#reset_user_id').val(userId);
    $('#resetPasswordModal').modal('show');
}

function deleteUser(userId) {
    if (confirm('Are you sure you want to delete this user? This action cannot be undone.')) {
        $.post(window.location.href, {
            modop: 'custom',
            a: 'Delete User',
            user_id: userId
        }, function(response) {
            if (response.success) {
                location.reload();
            } else {
                alert('Error: ' + (response.error || 'Unknown error'));
            }
        });
    }
}

function manageLicenses(userId) {
    // Redirect to license management page or show modal
    alert('License management functionality - coming soon');
}

$(document).ready(function() {
    $('#createUserForm').on('submit', function(e) {
        e.preventDefault();
        $.post(window.location.href, {
            modop: 'custom',
            a: 'Create User',
            display_name: $('#display_name').val(),
            mail_nickname: $('#mail_nickname').val(),
            password: $('#password').val()
        }, function(response) {
            if (response === 'success') {
                location.reload();
            } else {
                alert('Error: ' + (response.error || 'Unknown error'));
            }
        });
    });

    $('#resetPasswordForm').on('submit', function(e) {
        e.preventDefault();
        $.post(window.location.href, {
            modop: 'custom',
            a: 'Reset Password',
            user_id: $('#reset_user_id').val(),
            new_password: $('#new_password').val()
        }, function(response) {
            if (response === 'success') {
                $('#resetPasswordModal').modal('hide');
                alert('Password has been reset successfully.');
            } else {
                alert('Error: ' + (response.error || 'Unknown error'));
            }
        });
    });
});
</script>
