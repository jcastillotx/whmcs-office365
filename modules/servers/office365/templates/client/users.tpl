<div class="office365-users">
    <div class="panel panel-default">
        <div class="panel-heading">
            <h3 class="panel-title">
                User Management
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
                            <th>Email</th>
                            <th>Status</th>
                            <th>Location</th>
                            <th>Actions</th>
                        </tr>
                    </thead>
                    <tbody>
                        {foreach $users as $user}
                        <tr>
                            <td>{$user.displayName|escape:'html'}</td>
                            <td>{$user.userPrincipalName|escape:'html'}</td>
                            <td>{$user.mail|escape:'html'}</td>
                            <td>
                                {if $user.accountEnabled}
                                    <span class="label label-success">Active</span>
                                {else}
                                    <span class="label label-danger">Disabled</span>
                                {/if}
                            </td>
                            <td>{$user.usageLocation|escape:'html'}</td>
                            <td>
                                <div class="btn-group btn-group-xs">
                                    <button type="button" class="btn btn-default btn-edit" data-user-id="{$user.id}" title="Edit User">
                                        <i class="fas fa-edit"></i>
                                    </button>
                                    <button type="button" class="btn btn-warning btn-reset-password" data-user-id="{$user.id}" title="Reset Password">
                                        <i class="fas fa-key"></i>
                                    </button>
                                    <button type="button" class="btn btn-info btn-licenses" data-user-id="{$user.id}" title="Manage Licenses">
                                        <i class="fas fa-id-card"></i>
                                    </button>
                                    {if $user.accountEnabled}
                                    <button type="button" class="btn btn-warning btn-disable" data-user-id="{$user.id}" title="Disable User">
                                        <i class="fas fa-user-slash"></i>
                                    </button>
                                    {else}
                                    <button type="button" class="btn btn-success btn-enable" data-user-id="{$user.id}" title="Enable User">
                                        <i class="fas fa-user-check"></i>
                                    </button>
                                    {/if}
                                    <button type="button" class="btn btn-danger btn-delete" data-user-id="{$user.id}" title="Delete User">
                                        <i class="fas fa-trash"></i>
                                    </button>
                                </div>
                            </td>
                        </tr>
                        {foreachelse}
                        <tr>
                            <td colspan="6" class="text-center text-muted">No users found</td>
                        </tr>
                        {/foreach}
                    </tbody>
                </table>
            </div>
        </div>
    </div>
</div>

<!-- Create User Modal -->
<div class="modal fade" id="createUserModal" tabindex="-1" role="dialog">
    <div class="modal-dialog" role="document">
        <div class="modal-content">
            <form id="createUserForm">
                <div class="modal-header">
                    <button type="button" class="close" data-dismiss="modal">&times;</button>
                    <h4 class="modal-title">Create New User</h4>
                </div>
                <div class="modal-body">
                    <div class="row">
                        <div class="col-md-6">
                            <div class="form-group">
                                <label for="first_name">First Name</label>
                                <input type="text" class="form-control" id="first_name" name="first_name">
                            </div>
                        </div>
                        <div class="col-md-6">
                            <div class="form-group">
                                <label for="last_name">Last Name</label>
                                <input type="text" class="form-control" id="last_name" name="last_name">
                            </div>
                        </div>
                    </div>
                    <div class="form-group">
                        <label for="display_name">Display Name *</label>
                        <input type="text" class="form-control" id="display_name" name="display_name" required>
                    </div>
                    <div class="form-group">
                        <label for="mail_nickname">Username *</label>
                        <input type="text" class="form-control" id="mail_nickname" name="mail_nickname" required>
                        <p class="help-block">This will be the user's login name (without domain)</p>
                    </div>
                    <div class="form-group">
                        <label for="password">Password</label>
                        <input type="password" class="form-control" id="password" name="password">
                        <p class="help-block">Leave blank to auto-generate a secure password</p>
                    </div>
                    <div class="form-group">
                        <label for="job_title">Job Title</label>
                        <input type="text" class="form-control" id="job_title" name="job_title">
                    </div>
                    <div class="form-group">
                        <label for="department">Department</label>
                        <input type="text" class="form-control" id="department" name="department">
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
            <form id="resetPasswordForm">
                <input type="hidden" name="user_id" id="reset_user_id">
                <div class="modal-header">
                    <button type="button" class="close" data-dismiss="modal">&times;</button>
                    <h4 class="modal-title">Reset Password</h4>
                </div>
                <div class="modal-body">
                    <div class="form-group">
                        <label for="new_password">New Password</label>
                        <input type="password" class="form-control" id="new_password" name="new_password">
                        <p class="help-block">Leave blank to auto-generate. Password must be at least 8 characters with uppercase, lowercase, numbers, and special characters.</p>
                    </div>
                    <div class="checkbox">
                        <label>
                            <input type="checkbox" name="force_change" checked> Force password change on next login
                        </label>
                    </div>
                </div>
                <div class="modal-footer">
                    <button type="button" class="btn btn-default" data-dismiss="modal">Cancel</button>
                    <button type="submit" class="btn btn-warning">Reset Password</button>
                </div>
            </form>
        </div>
    </div>
</div>

<script>
$(document).ready(function() {
    // Auto-fill display name from first and last name
    $('#first_name, #last_name').on('change', function() {
        var firstName = $('#first_name').val();
        var lastName = $('#last_name').val();
        if (firstName || lastName) {
            $('#display_name').val((firstName + ' ' + lastName).trim());
        }
    });

    // Create user form submission
    $('#createUserForm').on('submit', function(e) {
        e.preventDefault();
        var formData = $(this).serialize();
        $.post(window.location.href, formData + '&modop=custom&a=Create User', function(response) {
            if (response === 'success' || response.success) {
                location.reload();
            } else {
                alert('Error: ' + (response.error || 'Failed to create user'));
            }
        });
    });

    // Reset password button
    $('.btn-reset-password').on('click', function() {
        var userId = $(this).data('user-id');
        $('#reset_user_id').val(userId);
        $('#resetPasswordModal').modal('show');
    });

    // Reset password form submission
    $('#resetPasswordForm').on('submit', function(e) {
        e.preventDefault();
        var formData = $(this).serialize();
        $.post(window.location.href, formData + '&modop=custom&a=Reset Password', function(response) {
            if (response === 'success' || response.success) {
                $('#resetPasswordModal').modal('hide');
                alert('Password has been reset successfully.');
            } else {
                alert('Error: ' + (response.error || 'Failed to reset password'));
            }
        });
    });

    // Delete user button
    $('.btn-delete').on('click', function() {
        var userId = $(this).data('user-id');
        if (confirm('Are you sure you want to delete this user? This action cannot be undone.')) {
            $.post(window.location.href, {
                modop: 'custom',
                a: 'Delete User',
                user_id: userId
            }, function(response) {
                if (response === 'success' || response.success) {
                    location.reload();
                } else {
                    alert('Error: ' + (response.error || 'Failed to delete user'));
                }
            });
        }
    });

    // Enable/Disable user buttons would need additional implementation
    $('.btn-enable, .btn-disable').on('click', function() {
        alert('This feature is coming soon.');
    });

    // License management
    $('.btn-licenses').on('click', function() {
        alert('License management feature is coming soon.');
    });
});
</script>
