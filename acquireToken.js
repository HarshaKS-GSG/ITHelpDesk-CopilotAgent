/**
 * Copyright (c) Microsoft Corporation. All rights reserved.
 * Licensed under the MIT License.
 */

import { CopilotStudioClient } from '@microsoft/agents-copilotstudio-client'

export async function acquireToken (settings) {
  const msalInstance = new window.msal.PublicClientApplication({
    auth: {
      clientId: settings.appClientId,
      authority: `${settings.authority}/${settings.tenantId}`,
    },
  })

  await msalInstance.initialize()
  const loginRequest = {
    scopes: [CopilotStudioClient.scopeFromSettings(settings)],
    redirectUri: window.location.origin,
  }

  let account
  let accessToken
  try {
    const accounts = await msalInstance.getAllAccounts()
    if (accounts.length > 0) {
      const response = await msalInstance.acquireTokenSilent({
        ...loginRequest,
        account: accounts[0],
      })
      account = response.account || accounts[0]
      accessToken = response.accessToken
    }
  } catch (e) {
    if (!(e instanceof window.msal.InteractionRequiredAuthError)) {
      throw e
    }
  }

  if (!accessToken) {
    const response = await msalInstance.loginPopup(loginRequest)
    account = response.account
    accessToken = response.accessToken
  }

  if (!account) {
    throw new Error('Microsoft sign-in did not return an account.')
  }

  async function getStorageAccessToken (interactive = false) {
    if (!settings.storageScope) {
      throw new Error('The Azure Storage access scope is not configured.')
    }

    const request = {
      scopes: [settings.storageScope],
      account,
    }
    try {
      const response = await msalInstance.acquireTokenSilent(request)
      return response.accessToken
    } catch (error) {
      if (!interactive || !(error instanceof window.msal.InteractionRequiredAuthError)) {
        throw error
      }

      const response = await msalInstance.acquireTokenPopup({
        ...request,
        redirectUri: window.location.origin,
      })
      return response.accessToken
    }
  }

  return {
    accessToken,
    userName: account?.name || account?.username || 'Signed in',
    email: account?.username || '',
    historyUserId: account.homeAccountId || account.localAccountId || account.username,
    getStorageAccessToken,
    logout: () => msalInstance.logoutPopup({ account }),
  }
}
