---
title: Setup
order: 10
---

# Setup

## CiviCRM, once

1. Enable `authx`, `keyring` and this extension.
2. Grant the permission **Access Outlook 365 pages** to anonymous visitors. Outlook loads the add-in's panes without a CiviCRM session.
    - Standalone: the role **Everyone, including anonymous users**.
    - WordPress: **Anonymous User**.
    - Drupal: both **Anonymous User** and **Authenticated User**.
3. Leave the authx settings at their stock values: `authx_guards` contains `perm`, and `authx_xheader_cred` contains `api_key`.

## A token for each user

Enabling this extension creates the **Outlook 365** permission profile in Keyring with the permissions listed under [Token scope](reference.md#token-scope). You can review or adjust it under **[Administer → Keyring → Permission profiles](civicrm:civicrm/admin/keyring/profiles)**.

Every person who uses the add-in needs their own keyring token issued with that profile. In Standalone, users issue their own under **[My Account → API tokens](civicrm:civicrm/my-account/api-tokens)**, and administrators can manage another user's tokens from **User Accounts** (row menu **☰ ▾ → API tokens**). On a CMS site, tokens are issued on the contact's **API tokens** tab. The token is shown once, when it is issued; a lost token is replaced, never recovered. Hand it over on a channel that does not keep it.

The contact also needs the permission **authenticate with api key** through their role, on top of the token's own scope, because the add-in sends no site key.

A token belongs to one person: everything the add-in does is recorded as done by that contact, and the token can be revoked on its own.

## The manifest

In CiviCRM, open **[Administer → Download Outlook 365 Manifest.xml](civicrm:civicrm/outlook365/manifest.xml)** and save the file `manifest.xml`. It installs the add-in in Outlook. The add-in carries the name of your organisation's own contact in CiviCRM, and the manifest points Outlook at your site's URL, so download it from the site the add-in should talk to.

## Deploy the add-in

There are two ways. Microsoft changes its admin screens often, so the labels below may differ slightly.

### For the whole organisation

1. Open the Microsoft 365 admin center.
2. Go to **Settings → Integrated apps** and open the add-ins page.
3. Choose **Deploy Add-in**, then **Upload custom apps**.
4. Upload `manifest.xml`, choose who gets the add-in and deploy it.

### For one user

1. In Outlook, open a mail or start a new one.
2. Open the **…** menu and choose **Get Add-ins**.
3. Under **My add-ins**, choose **Add a custom add-in → Add from file** and pick `manifest.xml`.
4. Confirm the installation.

## First use

Each user configures the add-in once:

1. In Outlook, open a mail or start a new one.
2. Open the **…** menu and choose the add-in, shown with the CiviCRM logo and your organisation's name.
3. In the pane, choose **Settings**.
4. Enter the **CiviCRM Site URL** and the **CiviCRM API token (keyring)**, then **Save**.

The site URL is the base address of the site, for example `https://crm.example.org`, not a page below it. It must be the same site that serves the add-in's panes: the token travels in a request header, and a call to another site would need a cross-origin preflight that CiviCRM does not answer.

Outlook calls the site from the user's device. If the site is reachable only through a VPN or another private network, the add-in works only while that device is connected to it; otherwise its pane stays empty or shows an error.

To change the URL later, open **Settings** again. Leaving the token field empty keeps the stored token as long as the site URL stays the same.

## Switching from the original extension or moving the site

The add-in keeps the site URL and the token it was set up with. Two changes need a new setup.

**From the original extension (version 2.x).** The API key and the site key are no longer used, and the site URL is now the base address of the site instead of its AJAX endpoint. Download the manifest again and deploy it as described under [Deploy the add-in](#deploy-the-add-in), because version 3.0 changed it. Then every user issues a keyring token as described under [A token for each user](#a-token-for-each-user) and enters the base address and the token under **Settings**.

**The site moves to a new address.** The manifest points Outlook at the old address. Remove the add-in, download the manifest from the new site and deploy it again. Then every user enters the new address under **Settings**; changing the site URL asks for a new token, issued on the new site.
