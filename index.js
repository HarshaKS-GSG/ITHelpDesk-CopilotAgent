/**
 * Copyright (c) Microsoft Corporation. All rights reserved.
 * Licensed under the MIT License.
 */

import {
  CopilotStudioClient,
  CopilotStudioWebChat,
} from '@microsoft/agents-copilotstudio-client'

import { acquireToken } from './acquireToken.js'
import { SampleConnectionSettings } from './settings.js'

const assistantStatus = document.getElementById('assistant-status')
const chatStatus = document.getElementById('chat-status')
const chatError = document.getElementById('chat-error')
const newChatButton = document.getElementById('new-chat')
const historyButton = document.getElementById('history-button')
const historyDialog = document.getElementById('history-dialog')
const historyCloseButton = document.getElementById('history-close')
const downloadHistoryButton = document.getElementById('download-history')
const historyStatus = document.getElementById('history-status')
const historyList = document.getElementById('history-list')
const historyTranscript = document.getElementById('history-transcript')
const historyStorageLocation = document.getElementById('history-storage-location')
const historyConsentCheckbox = document.getElementById('save-chat-history')
const historySaveNote = document.getElementById('history-save-note')
const maximizeChatButton = document.getElementById('maximize-chat')
const loggedInUser = document.getElementById('logged-in-user')
const accountButton = document.getElementById('account-button')
const accountDropdown = document.getElementById('account-dropdown')
const accountEmail = document.getElementById('account-email')
const logoutButton = document.getElementById('logout-button')
const loginScreen = document.getElementById('login-screen')
const loginButton = document.getElementById('microsoft-login')
const loginStatus = document.getElementById('login-status')
const appShell = document.getElementById('app-shell')
const chatCard = document.querySelector('.chat-card')

const styleOptions = {
  accent: '#526fe6',
  backgroundColor: '#ffffff',
  primaryFont: "'DM Sans', 'Segoe UI', sans-serif",
  bubbleBackground: '#f2f4fa',
  bubbleTextColor: '#26334d',
  bubbleFontSize: '13px',
  bubbleBorderColor: '#edf0f6',
  bubbleBorderStyle: 'solid',
  bubbleBorderWidth: 1,
  bubbleBorderRadius: 16,
  bubbleFromUserBackground: '#526fe6',
  bubbleFromUserTextColor: '#ffffff',
  bubbleFromUserBorderRadius: 16,
  sendBoxBackground: '#ffffff',
  sendBoxBorderTop: '1px solid #eef0f5',
  sendBoxTextColor: '#26334d',
  sendBoxPlaceholderColor: '#929caf',
  sendBoxButtonColor: '#526fe6',
  sendBoxHeight: 54,
  suggestedActionBackground: '#ffffff',
  suggestedActionBorderColor: '#dce3f5',
  suggestedActionTextColor: '#526fe6',
}

let settings
let authSession = null
let client = null
let directLine = null
let chatGeneration = 0
let failedGeneration = null
let chatFailureSubscription = null
let retryTimer = null
let webChatMount = null
let currentConversationId = null
let historyAccountKey = null
let historyBlobUrl = null
let historyPreferenceKey = null
let historyDestinationKey = null
let historyEnabled = false
let historyDestination = 'browser'
let currentConversationTitle = 'New conversation'
let historyWriteQueue = Promise.resolve()
let loadedConversations = []
let responseTimer = null
let responsePhaseTimer = null
let waitingForResponse = false
const currentConversationMessages = []
const webChatElement = document.getElementById('webchat')
const maxChatRetries = 2
const maxSavedConversations = 20
const maxSavedMessagesPerConversation = 50

function clearResponseTimers () {
  waitingForResponse = false
  if (responseTimer !== null) {
    window.clearTimeout(responseTimer)
    responseTimer = null
  }
  if (responsePhaseTimer !== null) {
    window.clearTimeout(responsePhaseTimer)
    responsePhaseTimer = null
  }
}

function startResponseWatchdog () {
  clearResponseTimers()
  waitingForResponse = true
  setChatStatus('Assistant is thinking…')

  responsePhaseTimer = window.setTimeout(() => {
    if (waitingForResponse) {
      setChatStatus('Still working…')
    }
  }, 15000)

  responseTimer = window.setTimeout(() => {
    if (waitingForResponse) {
      setChatStatus('Response is taking longer than usual')
    }
  }, 45000)
}

function showAgentProgress (message) {
  if (!waitingForResponse) {
    return
  }
  if (responseTimer !== null) {
    window.clearTimeout(responseTimer)
    responseTimer = null
  }
  if (responsePhaseTimer !== null) {
    window.clearTimeout(responsePhaseTimer)
    responsePhaseTimer = null
  }
  setChatStatus(message)
}

function setChatStatus (message) {
  if (assistantStatus) {
    assistantStatus.textContent = message
  }
  if (chatStatus) {
    chatStatus.textContent = message
  }
}

function getActivityStreamType (activity) {
  const streamInfo = Array.isArray(activity.entities)
    ? activity.entities.find(entity => entity.type === 'streaminfo')
    : null
  return streamInfo?.streamType || activity.channelData?.streamType
}

function showChatError () {
  setChatStatus('Chat unavailable')
  newChatButton.disabled = !authSession
  if (chatError) {
    chatError.hidden = false
  }
}

function endChatConnection () {
  clearResponseTimers()
  if (!directLine) {
    return
  }

  const connection = directLine
  directLine = null
  try {
    connection.end()
  } catch (err) {
    console.error('Failed to close the previous chat connection:', err)
  }
}

function clearChatMount () {
  webChatElement.replaceChildren()
  webChatMount = null
}

function closeAccountDropdown () {
  accountDropdown.hidden = true
  accountButton.setAttribute('aria-expanded', 'false')
}

function showLoginScreen () {
  appShell.hidden = true
  loginScreen.hidden = false
  loginButton.focus()
}

function showApp () {
  loginScreen.hidden = true
  appShell.hidden = false
}

function showAccount (session) {
  loggedInUser.textContent = session.userName
  loggedInUser.title = session.userName
  accountEmail.textContent = session.email || 'Email address unavailable'
  accountButton.disabled = false
}

async function startAuthenticatedChat () {
  const session = await acquireToken(settings)
  authSession = session
  const accountId = session.historyUserId || session.email
  const accountName = typeof session.email === 'string' ? session.email.trim().toLowerCase() : ''
  historyAccountKey = accountId
    ? `it-helpdesk-chat-history:${encodeURIComponent(settings.tenantId)}:${encodeURIComponent(accountId.toLowerCase())}`
    : null
  historyBlobUrl = accountName
    ? buildHistoryBlobUrl(accountName)
    : null
  historyPreferenceKey = historyAccountKey ? `${historyAccountKey}:save-enabled` : null
  historyDestinationKey = historyAccountKey ? `${historyAccountKey}:destination` : null
  currentConversationId = window.crypto.randomUUID()
  resetCurrentConversation()
  loadedConversations = []
  historyEnabled = false
  historyDestination = 'browser'
  if (historyPreferenceKey) {
    try {
      historyEnabled = window.localStorage.getItem(historyPreferenceKey) === 'true'
    } catch (error) {
      console.error('Failed to read the chat history preference:', error)
    }
  }
  if (historyDestinationKey) {
    try {
      const savedDestination = window.localStorage.getItem(historyDestinationKey)
      if (savedDestination === 'browser' || savedDestination === 'azure') {
        historyDestination = savedDestination
      }
    } catch (error) {
      console.error('Failed to read the chat history destination:', error)
    }
  }
  if (historyDestination === 'azure' && !historyBlobUrl) {
    historyDestination = 'browser'
  }
  historyEnabled = historyEnabled && (
    historyDestination === 'browser' ? Boolean(historyAccountKey) : Boolean(historyBlobUrl)
  )
  historyStorageLocation.disabled = !historyDestinationKey
  historyStorageLocation.value = historyDestination
  historyStorageLocation.querySelector('option[value="azure"]').disabled = !historyBlobUrl
  historyConsentCheckbox.disabled = !historyPreferenceKey || (historyDestination === 'azure' && !historyBlobUrl)
  historyConsentCheckbox.checked = historyEnabled
  historyButton.disabled = !historyAccountKey || (historyDestination === 'azure' && !historyBlobUrl)
  historySaveNote.textContent = !historyAccountKey
    ? 'History requires a signed-in account to select a storage location.'
    : historyEnabled
      ? `Chat history saving is on in ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'}.`
      : 'History saving is off. Previously saved chats remain in their storage locations.'
  showAccount(session)
  showApp()
  startChatConnection()
}

function buildHistoryBlobUrl (accountName) {
  const accountUrl = settings.storageAccountUrl.replace(/\/+$/, '')
  const container = encodeURIComponent(settings.storageContainerName)
  const root = settings.storageHistoryRoot
    .split('/')
    .map(segment => encodeURIComponent(segment))
    .join('/')
  const userDirectory = encodeURIComponent(accountName)
  return `${accountUrl}/${container}/${root}/${userDirectory}/history.json`
}

function getStorageErrorMessage (response, operation) {
  if (response.status === 401) {
    return `Azure Storage rejected the sign-in while trying to ${operation}. Sign in again and check the Storage access permission.`
  }
  if (response.status === 403) {
    return `Azure Storage denied access while trying to ${operation}. Grant the signed-in user Storage Blob Data Contributor on the container and configure Blob CORS for this app's origin.`
  }

  return `Could not ${operation} in Azure Storage (HTTP ${response.status}).`
}

function getLocalSavedConversations (accountKey = historyAccountKey) {
  if (!accountKey) {
    return []
  }

  const saved = window.localStorage.getItem(accountKey)
  if (saved === null) {
    return []
  }

  const conversations = JSON.parse(saved)
  if (!Array.isArray(conversations)) {
    throw new Error('The saved browser chat history has an invalid format.')
  }
  return conversations
}

function mergeConversations (primary, secondary) {
  const merged = new Map(
    [...secondary, ...primary].map(conversation => [conversation.id, conversation])
  )
  return [...merged.values()]
    .sort((left, right) => right.updatedAt.localeCompare(left.updatedAt))
    .slice(0, maxSavedConversations)
}

async function getSavedConversations (
  interactive = false,
  session = authSession,
  blobUrl = historyBlobUrl,
  destination = historyDestination,
  accountKey = historyAccountKey
) {
  if (destination === 'browser') {
    return getLocalSavedConversations(accountKey)
  }

  if (!blobUrl || !session) {
    throw new Error('Cloud chat history is unavailable because the signed-in account could not be identified.')
  }

  const accessToken = await session.getStorageAccessToken(interactive)
  let response
  try {
    response = await window.fetch(blobUrl, {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'x-ms-version': '2023-11-03',
      },
    })
  } catch (error) {
    console.error('Failed to reach Azure Blob Storage:', error)
    throw new Error(`Could not reach Azure Blob Storage. Check the connection and Blob CORS for ${window.location.origin}.`)
  }

  if (response.status === 404) {
    return []
  }
  if (!response.ok) {
    throw new Error(getStorageErrorMessage(response, 'load chat history'))
  }

  const conversations = await response.json()
  if (!Array.isArray(conversations)) {
    throw new Error('The saved Azure chat history has an invalid format.')
  }
  return conversations
}

async function putSavedConversations (
  conversations,
  session = authSession,
  blobUrl = historyBlobUrl,
  destination = historyDestination,
  accountKey = historyAccountKey
) {
  if (destination === 'browser') {
    if (!accountKey) {
      throw new Error('Browser chat history is unavailable because the signed-in account could not be identified.')
    }
    window.localStorage.setItem(accountKey, JSON.stringify(conversations))
    return
  }

  const accessToken = await session.getStorageAccessToken()
  let response
  try {
    response = await window.fetch(blobUrl, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json; charset=utf-8',
        'x-ms-blob-content-type': 'application/json; charset=utf-8',
        'x-ms-blob-type': 'BlockBlob',
        'x-ms-date': new Date().toUTCString(),
        'x-ms-version': '2023-11-03',
      },
      body: JSON.stringify(conversations),
    })
  } catch (error) {
    console.error('Failed to reach Azure Blob Storage:', error)
    throw new Error(`Could not reach Azure Blob Storage. Check the connection and Blob CORS for ${window.location.origin}.`)
  }

  if (!response.ok) {
    throw new Error(getStorageErrorMessage(response, 'save chat history'))
  }
}

function createHistoryMessage (text, role) {
  const message = document.createElement('p')
  message.className = `history-message history-message-${role}`
  message.textContent = text
  return message
}

function resetCurrentConversation () {
  currentConversationMessages.length = 0
  currentConversationTitle = 'New conversation'
}

function persistCurrentConversation () {
  if (
    !historyEnabled ||
    !historyAccountKey ||
    (historyDestination === 'azure' && !historyBlobUrl) ||
    !currentConversationMessages.length
  ) {
    return
  }

  const snapshot = {
    id: currentConversationId,
    title: currentConversationTitle,
    createdAt: currentConversationMessages[0].createdAt,
    updatedAt: currentConversationMessages[currentConversationMessages.length - 1].createdAt,
    messages: currentConversationMessages.slice(-maxSavedMessagesPerConversation),
  }
  const targetSession = authSession
  const targetBlobUrl = historyBlobUrl
  const targetAccountKey = historyAccountKey
  const targetDestination = historyDestination

  historyWriteQueue = historyWriteQueue
    .then(async () => {
      if (
        !historyEnabled ||
        authSession !== targetSession ||
        historyBlobUrl !== targetBlobUrl ||
        historyAccountKey !== targetAccountKey ||
        historyDestination !== targetDestination
      ) {
        return
      }

      const conversations = await getSavedConversations(
        false,
        targetSession,
        targetBlobUrl,
        targetDestination,
        targetAccountKey
      )
      if (
        !historyEnabled ||
        authSession !== targetSession ||
        historyBlobUrl !== targetBlobUrl ||
        historyAccountKey !== targetAccountKey ||
        historyDestination !== targetDestination
      ) {
        return
      }

      const mergedConversations = mergeConversations(
        [snapshot, ...conversations.filter(item => item.id !== snapshot.id)],
        []
      )
      await putSavedConversations(
        mergedConversations,
        targetSession,
        targetBlobUrl,
        targetDestination,
        targetAccountKey
      )
      if (historyEnabled && authSession === targetSession && historyDestination === targetDestination) {
        historySaveNote.textContent = `Chat history is saved in ${targetDestination === 'azure' ? 'Azure Storage' : 'this browser'}.`
      }
    })
    .catch(error => {
      console.error('Failed to save chat history:', error)
      if (historyEnabled && authSession === targetSession && historyDestination === targetDestination) {
        historySaveNote.textContent = error.message || 'Could not save chat history.'
      }
    })
}

function saveHistoryMessage (role, text) {
  if (typeof text !== 'string' || !text.trim()) {
    return
  }

  currentConversationMessages.push({
    id: window.crypto.randomUUID(),
    role,
    text,
    createdAt: new Date().toISOString(),
  })
  if (currentConversationMessages.length > maxSavedMessagesPerConversation) {
    currentConversationMessages.shift()
  }
  if (role === 'user' && currentConversationTitle === 'New conversation') {
    currentConversationTitle = text.replace(/\s+/g, ' ').trim().slice(0, 80) || currentConversationTitle
  }

  persistCurrentConversation()
}

function loadHistoryConversation (conversationId) {
  try {
    const conversation = loadedConversations.find(item => item.id === conversationId)
    if (!conversation) {
      throw new Error('This saved conversation is no longer available.')
    }

    historyTranscript.replaceChildren()
    const heading = document.createElement('h3')
    heading.textContent = conversation.title
    historyTranscript.appendChild(heading)
    for (const message of conversation.messages) {
      const item = document.createElement('article')
      item.className = `history-transcript-message history-transcript-${message.role}`
      const label = document.createElement('strong')
      label.textContent = message.role === 'user' ? 'You' : 'IT Support Assistant'
      const text = createHistoryMessage(message.text, message.role)
      const time = document.createElement('time')
      time.dateTime = message.createdAt
      time.textContent = new Date(message.createdAt).toLocaleString()
      item.append(label, text, time)
      historyTranscript.appendChild(item)
    }
  } catch (error) {
    console.error('Failed to read saved conversation:', error)
    historyTranscript.replaceChildren()
    historyTranscript.appendChild(createHistoryMessage(error.message, 'empty'))
  }
}

async function loadHistory () {
  historyList.replaceChildren()
  historyTranscript.replaceChildren()
  historyTranscript.appendChild(createHistoryMessage('Select a conversation to read it.', 'empty'))
  downloadHistoryButton.disabled = true
  historyStatus.textContent = 'Loading saved conversations…'

  try {
    const conversations = (await getSavedConversations(true))
      .sort((left, right) => right.updatedAt.localeCompare(left.updatedAt))
    loadedConversations = conversations
    if (conversations.length === 0) {
      historyStatus.textContent = `No saved conversations in ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'} yet.`
      return
    }

    historyStatus.textContent = historyDestination === 'azure'
      ? 'Saved in Azure Storage under your signed-in account.'
      : 'Saved in this browser under your signed-in account.'
    downloadHistoryButton.disabled = false
    for (const conversation of conversations) {
      const button = document.createElement('button')
      button.className = 'history-item'
      button.type = 'button'
      button.textContent = conversation.title
      const date = document.createElement('span')
      date.textContent = new Date(conversation.updatedAt).toLocaleString()
      button.appendChild(date)
      button.addEventListener('click', () => {
        loadHistoryConversation(conversation.id)
      })
      historyList.appendChild(button)
    }
  } catch (error) {
    console.error('Failed to load chat history:', error)
    historyStatus.textContent = error.message || `Chat history is unavailable in ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'}.`
  }
}

function downloadHistory () {
  try {
    const conversations = [...loadedConversations]
      .sort((left, right) => left.createdAt.localeCompare(right.createdAt))
    if (conversations.length === 0) {
      historyStatus.textContent = 'There is no saved history to download.'
      return
    }

    const content = conversations.map((conversation, index) => {
      const messages = conversation.messages.map(message => {
        const speaker = message.role === 'user' ? 'You' : 'IT Support Assistant'
        const timestamp = new Date(message.createdAt).toLocaleString()
        return `[${timestamp}] ${speaker}:\n${message.text}`
      })
      return [
        `Conversation ${index + 1}: ${conversation.title}`,
        `Started: ${new Date(conversation.createdAt).toLocaleString()}`,
        ...messages,
      ].join('\n\n')
    }).join('\n\n----------------------------------------\n\n')

    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' })
    const downloadUrl = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = downloadUrl
    link.download = `it-helpdesk-chat-history-${new Date().toISOString().slice(0, 10)}.txt`
    document.body.appendChild(link)
    link.click()
    link.remove()
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000)
    historyStatus.textContent = 'Your chat history was downloaded.'
  } catch (error) {
    console.error('Failed to download Azure chat history:', error)
    historyStatus.textContent = error.message || 'Chat history could not be downloaded.'
  }
}

async function handleMicrosoftLogin () {
  if (!settings?.appClientId || !settings?.tenantId) {
    loginStatus.textContent = 'Microsoft sign-in is not configured. Please contact your IT administrator.'
    loginStatus.classList.add('is-error')
    return
  }

  loginButton.disabled = true
  loginStatus.classList.remove('is-error')
  loginStatus.textContent = 'Connecting to Microsoft…'
  try {
    await startAuthenticatedChat()
  } catch (err) {
    console.error('Failed to sign in:', err)
    authSession = null
    loginStatus.textContent = 'Sign-in did not complete. Please try again.'
    loginStatus.classList.add('is-error')
  } finally {
    loginButton.disabled = false
  }
}

function handleChatConnectionFailure (generation, retryCount) {
  if (generation !== chatGeneration || failedGeneration === generation || !authSession) {
    return
  }

  failedGeneration = generation
  console.error('Copilot chat connection failed.')
  if (chatFailureSubscription) {
    chatFailureSubscription.unsubscribe()
    chatFailureSubscription = null
  }
  endChatConnection()
  clearChatMount()

  if (retryCount >= maxChatRetries) {
    showChatError()
    return
  }

  setChatStatus('Connection failed. Restarting chat…')
  newChatButton.disabled = true
  retryTimer = window.setTimeout(() => {
    retryTimer = null
    if (generation === chatGeneration && authSession) {
      startChatConnection(retryCount + 1)
    }
  }, 1000 * (retryCount + 1))
}

function startChatConnection (retryCount = 0) {
  if (retryTimer !== null) {
    window.clearTimeout(retryTimer)
    retryTimer = null
  }
  if (chatFailureSubscription) {
    chatFailureSubscription.unsubscribe()
    chatFailureSubscription = null
  }
  endChatConnection()

  const generation = ++chatGeneration
  failedGeneration = null
  try {
    client = new CopilotStudioClient(settings, authSession.accessToken)
    directLine = CopilotStudioWebChat.createConnection(client, {
      showTyping: false,
    })

    const handleConnectionFailure = () => {
      handleChatConnectionFailure(generation, retryCount)
    }

    chatFailureSubscription = directLine.connectionStatus$.subscribe((status) => {
      if (status === 4) {
        handleConnectionFailure()
      }
    })

    const store = window.WebChat.createStore({}, () => next => action => {
      const result = next(action)
      if (generation === chatGeneration && action.type === 'DIRECT_LINE/POST_ACTIVITY') {
        const activity = action.payload?.activity
        if (activity?.type === 'message' && activity.from?.role !== 'bot' && typeof activity.text === 'string') {
          saveHistoryMessage('user', activity.text)
          startResponseWatchdog()
        }
      } else if (generation === chatGeneration && action.type === 'DIRECT_LINE/INCOMING_ACTIVITY') {
        const activity = action.payload?.activity
        if (activity?.from?.role === 'bot' && activity.type === 'typing') {
          const streamType = getActivityStreamType(activity)
          if (streamType === 'informative' && typeof activity.text === 'string' && activity.text.trim()) {
            showAgentProgress(activity.text.trim())
          }
        } else if (activity?.from?.role === 'bot' && activity.type === 'message') {
          const streamType = getActivityStreamType(activity)
          if (!streamType || streamType === 'final') {
            clearResponseTimers()
            if (typeof activity.text === 'string') {
              saveHistoryMessage('assistant', activity.text)
            }
            setChatStatus('Ready to help')
          }
        }
      }

      if (generation === chatGeneration && action.type === 'DIRECT_LINE/CONNECT_REJECTED') {
        handleConnectionFailure()
      } else if (generation === chatGeneration && action.type === 'DIRECT_LINE/CONNECT_FULFILLED') {
        newChatButton.disabled = false
        if (chatError) {
          chatError.hidden = true
        }
        setChatStatus(retryCount > 0 ? 'Chat restarted' : 'Ready to help')
        document.querySelector('#webchat > *')?.focus()
      }
      return result
    })

    const mount = document.createElement('div')
    mount.className = 'webchat-mount'
    clearChatMount()
    webChatElement.appendChild(mount)
    webChatMount = mount
    newChatButton.disabled = true
    if (chatError) {
      chatError.hidden = true
    }
    setChatStatus(retryCount > 0 ? 'Restarting chat…' : 'Connecting…')

    window.WebChat.renderWebChat(
      {
        directLine,
        styleOptions,
        store,
      },
      webChatMount
    )
  } catch (err) {
    console.error('Failed to render Copilot chat:', err)
    handleChatConnectionFailure(generation, retryCount)
  }
}

newChatButton.addEventListener('click', () => {
  if (!authSession) {
    return
  }

  try {
    currentConversationId = window.crypto.randomUUID()
    resetCurrentConversation()
    startChatConnection()
  } catch (err) {
    console.error('Failed to start a new chat:', err)
    showChatError()
  }
})

historyStorageLocation.addEventListener('change', async () => {
  const previousDestination = historyDestination
  const requestedDestination = historyStorageLocation.value
  if (
    !historyDestinationKey ||
    (requestedDestination !== 'browser' && requestedDestination !== 'azure') ||
    (requestedDestination === 'azure' && !historyBlobUrl)
  ) {
    historyStorageLocation.value = previousDestination
    return
  }

  historyStorageLocation.disabled = true
  historySaveNote.textContent = `Switching chat history to ${requestedDestination === 'azure' ? 'Azure Storage' : 'this browser'}…`
  try {
    if (requestedDestination === 'azure' && historyEnabled) {
      const savedConversations = await getSavedConversations(
        true,
        authSession,
        historyBlobUrl,
        'azure',
        historyAccountKey
      )
      const localConversations = getLocalSavedConversations()
      if (localConversations.length) {
        await putSavedConversations(
          mergeConversations(savedConversations, localConversations),
          authSession,
          historyBlobUrl,
          'azure',
          historyAccountKey
        )
      }
    }

    window.localStorage.setItem(historyDestinationKey, requestedDestination)
    historyDestination = requestedDestination
    historyConsentCheckbox.disabled = !historyPreferenceKey || (historyDestination === 'azure' && !historyBlobUrl)
    historyButton.disabled = !historyAccountKey || (historyDestination === 'azure' && !historyBlobUrl)
    historySaveNote.textContent = historyEnabled
      ? `Chat history saving is on in ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'}.`
      : 'History saving is off. Previously saved chats remain in their storage locations.'
    if (historyEnabled) {
      persistCurrentConversation()
    }
  } catch (error) {
    console.error('Failed to change chat history destination:', error)
    historyStorageLocation.value = previousDestination
    historySaveNote.textContent = error.message || 'Could not change the chat history destination.'
  } finally {
    historyStorageLocation.disabled = !historyDestinationKey
  }
})

historyConsentCheckbox.addEventListener('change', async () => {
  if (
    !historyPreferenceKey ||
    !historyAccountKey ||
    (historyDestination === 'azure' && !historyBlobUrl) ||
    !authSession
  ) {
    historyConsentCheckbox.checked = false
    return
  }

  const shouldSave = historyConsentCheckbox.checked
  if (!shouldSave) {
    historyEnabled = false
    try {
      window.localStorage.setItem(historyPreferenceKey, 'false')
      historySaveNote.textContent = 'History saving is off. Previously saved chats remain in their storage locations.'
    } catch (error) {
      console.error('Failed to save the chat history preference:', error)
      historySaveNote.textContent = 'History saving is off, but your preference could not be saved in this browser.'
    }
    return
  }

  historyConsentCheckbox.disabled = true
  historySaveNote.textContent = `Connecting to ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'}…`
  try {
    const savedConversations = await getSavedConversations(
      historyDestination === 'azure',
      authSession,
      historyBlobUrl,
      historyDestination,
      historyAccountKey
    )
    if (historyDestination === 'azure') {
      const localConversations = getLocalSavedConversations()
      if (localConversations.length) {
        await putSavedConversations(
          mergeConversations(savedConversations, localConversations),
          authSession,
          historyBlobUrl,
          'azure',
          historyAccountKey
        )
      }
    }
    window.localStorage.setItem(historyPreferenceKey, 'true')
    historyEnabled = true
    historySaveNote.textContent = `Chat history saving is on in ${historyDestination === 'azure' ? 'Azure Storage' : 'this browser'}.`
    persistCurrentConversation()
  } catch (error) {
    console.error('Failed to enable chat history:', error)
    historyEnabled = false
    historyConsentCheckbox.checked = false
    historySaveNote.textContent = error.message || 'Could not enable chat history in the selected location.'
  } finally {
    historyConsentCheckbox.disabled = !historyPreferenceKey || (historyDestination === 'azure' && !historyBlobUrl)
  }
})

historyButton.addEventListener('click', () => {
  if (!historyAccountKey || (historyDestination === 'azure' && !historyBlobUrl)) {
    return
  }
  historyDialog.showModal()
  loadHistory()
})

historyCloseButton.addEventListener('click', () => {
  historyDialog.close()
})

downloadHistoryButton.addEventListener('click', downloadHistory)

maximizeChatButton.addEventListener('click', () => {
  const isMaximized = chatCard.classList.toggle('is-maximized')
  document.body.classList.toggle('chat-maximized', isMaximized)
  maximizeChatButton.setAttribute('aria-pressed', String(isMaximized))
  maximizeChatButton.setAttribute('aria-label', isMaximized ? 'Restore chat size' : 'Maximize chat')
  maximizeChatButton.title = isMaximized ? 'Restore chat size' : 'Maximize chat'
})

document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && chatCard.classList.contains('is-maximized')) {
    chatCard.classList.remove('is-maximized')
    document.body.classList.remove('chat-maximized')
    maximizeChatButton.setAttribute('aria-pressed', 'false')
    maximizeChatButton.setAttribute('aria-label', 'Maximize chat')
    maximizeChatButton.title = 'Maximize chat'
    maximizeChatButton.focus()
  }
})

loginButton.addEventListener('click', handleMicrosoftLogin)

accountButton.addEventListener('click', async () => {
  if (authSession) {
    accountDropdown.hidden = !accountDropdown.hidden
    accountButton.setAttribute('aria-expanded', String(!accountDropdown.hidden))
    return
  }

  showLoginScreen()
})

logoutButton.addEventListener('click', async () => {
  if (!authSession) {
    return
  }

  logoutButton.disabled = true
  try {
    await authSession.logout()
    if (retryTimer !== null) {
      window.clearTimeout(retryTimer)
      retryTimer = null
    }
    chatGeneration++
    if (chatFailureSubscription) {
      chatFailureSubscription.unsubscribe()
      chatFailureSubscription = null
    }
    endChatConnection()
    authSession = null
    client = null
    currentConversationId = null
    historyAccountKey = null
    historyBlobUrl = null
    historyPreferenceKey = null
    historyDestinationKey = null
    historyEnabled = false
    historyDestination = 'browser'
    resetCurrentConversation()
    historyConsentCheckbox.checked = false
    historyConsentCheckbox.disabled = true
    historyStorageLocation.value = 'browser'
    historyStorageLocation.disabled = true
    historySaveNote.textContent = 'History saving is off. Previously saved chats remain in their storage locations.'
    clearChatMount()
    chatCard.classList.remove('is-maximized')
    document.body.classList.remove('chat-maximized')
    maximizeChatButton.setAttribute('aria-pressed', 'false')
    maximizeChatButton.setAttribute('aria-label', 'Maximize chat')
    maximizeChatButton.title = 'Maximize chat'
    newChatButton.disabled = true
    historyButton.disabled = true
    accountButton.disabled = true
    accountEmail.textContent = ''
    loggedInUser.textContent = 'Sign in'
    loggedInUser.title = ''
    closeAccountDropdown()
    setChatStatus('Signed out')
    if (chatError) {
      chatError.hidden = true
    }
    loginStatus.classList.remove('is-error')
    loginStatus.textContent = 'You’ve been signed out. Sign in to start a new conversation.'
    showLoginScreen()
  } catch (err) {
    console.error('Failed to log out:', err)
    setChatStatus('Logout failed')
  } finally {
    logoutButton.disabled = false
  }
})

document.addEventListener('click', (event) => {
  if (!event.target.closest('.account-menu')) {
    closeAccountDropdown()
  }
})

accountDropdown.addEventListener('keydown', (event) => {
  if (event.key === 'Escape') {
    closeAccountDropdown()
    accountButton.focus()
  }
})

try {
  settings = new SampleConnectionSettings()

  if (!settings.appClientId) {
    throw new Error('appClientId is required in settings.js')
  }
  if (!settings.tenantId) {
    throw new Error('tenantId is required in settings.js')
  }
  if (!settings.authority) {
    settings.authority = 'https://login.microsoftonline.com'
  }
  loginButton.disabled = false
  accountButton.disabled = true
} catch (err) {
  console.error('Failed to initialize:', err)
  setChatStatus('Chat unavailable')
  if (loginStatus) {
    loginStatus.textContent = 'Microsoft sign-in could not be initialized. Please contact your IT administrator.'
    loginStatus.classList.add('is-error')
  }
  loginButton.disabled = !settings?.appClientId || !settings?.tenantId
}
