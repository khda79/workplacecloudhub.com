# Smart Intune Backup & Recovery - Terms of use

Version 1.0 - 2026-12-25

Smart Intune Backup & Recovery reads, and at your request changes, the Intune configuration of a Microsoft 365 tenant. **A restore, a resume or a rollback writes to the tenant**: it can create, change, assign or delete objects that apply to real users and devices. Read these terms before you use the application. By accepting them, you confirm that you have read and understood them.

## 1. License

The application is free software, provided under the GNU General Public License version 3 only (GPL-3.0-only). The complete text is at https://www.gnu.org/licenses/gpl-3.0.html and in the LICENSE file of the source repository. These terms explain how to use the application safely and recall who is responsible for what. They do not restrict any right given by that license; if they differ, the license prevails.

## 2. No warranty

The application is provided "as is", without warranty of any kind, express or implied, including fitness for a particular purpose. It is not a Microsoft product, and Microsoft neither supports nor endorses it. Nobody promises that a backup is complete, that a restore gives back exactly the earlier configuration, that the result is correct, or that support, corrections or new versions will be provided. Microsoft Graph, on which the application depends, can change at any time.

## 3. Your responsibilities

You decide to use the application, and you are responsible for what it does with your sign-in. Before each restore, resume or rollback, make sure that you:

- are authorized by the owner of the tenant to read and change its configuration;
- are connected to the right tenant, with an account that has only the rights it needs;
- have a recent backup of the target tenant, checked, and another way to recover its configuration;
- have tested the same operation on a test tenant, or on a limited set of objects and groups;
- have read the plan or the dry run, its warnings and its limitations, and the assignments that will change;
- follow the change process of your organization, at a time when an error can be handled.

After each operation, check the result in the report and in the Intune admin center.

## 4. Known limits

Not every Intune object can be backed up or restored in full. The documentation and the release notes list the supported types and the known limits; read them. A rollback is an aid: it cannot undo everything, in particular what devices and users already received or did, such as a removed app, an applied setting or a deleted item.

## 5. Protection of the backups

A backup describes the security configuration of a tenant and can contain confidential information; an encrypted backup can also contain secret values if you ask for them. You are responsible for storing backups, reports, logs, passwords and certificates safely, for giving access only to authorized people, and for complying with the laws and contracts that apply to this data. A lost password or certificate cannot be recovered.

## 6. Liability

To the extent permitted by applicable law, the author and the contributors are not liable for any damage resulting from the use of the application or from the inability to use it. This includes loss or alteration of data or of configuration, devices or users that lose access or protection, interruption of service, security incidents, loss of business, and the cost of putting things right, even if they were told that such damage was possible. Nothing in these terms excludes a liability that the law does not allow to be excluded.

## 7. Acceptance

The application asks you to accept these terms the first time the backup and restore window is opened, again when their version changes, and before each restore, resume and rollback. On the command line, the parameter `-AcceptTermsOfUse` gives this acceptance. The acceptance is recorded only on your computer; nothing is sent to the author. If you do not accept these terms, do not use the application to change a tenant.
