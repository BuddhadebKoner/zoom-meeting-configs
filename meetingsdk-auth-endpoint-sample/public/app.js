const form = document.getElementById('join-form')
const joinButton = document.getElementById('join-button')
const leaveButton = document.getElementById('leave-button')
const statusMessage = document.getElementById('status')
const meetingRoot = document.getElementById('meeting-sdk-root')
const spreadsheetInput = document.getElementById('spreadsheet-file')
const queueControls = document.getElementById('queue-controls')
const queueUserSelect = document.getElementById('queue-user')
const queuePosition = document.getElementById('queue-position')
const queueStatus = document.getElementById('queue-status')
const queueJoinButton = document.getElementById('queue-join-button')

const client = window.ZoomMtgEmbedded?.createClient()
let isInitialized = false
let isJoined = false
let queue = []
let selectedRowIndex = -1

const showError = (error) => {
  statusMessage.textContent = error instanceof Error ? error.message : String(error)
}

if (!client) {
  showError('The Zoom Meeting SDK did not load. Refresh the page and check that all SDK scripts are available.')
}

const normalizeHeader = (header) =>
  String(header)
    .trim()
    .toLowerCase()
    .replace(/[\s_-]/g, '')

const updateQueueSelection = () => {
  spreadsheetInput.disabled = isJoined

  if (selectedRowIndex < 0 || selectedRowIndex >= queue.length) {
    queueControls.hidden = true
    return
  }

  const row = queue[selectedRowIndex]
  form.elements.namedItem('meetingNumber').value = row.meetingNumber
  form.elements.namedItem('password').value = row.password
  form.elements.namedItem('userName').value = row.userName
  form.elements.namedItem('userEmail').value = row.userEmail
  queueUserSelect.value = String(selectedRowIndex)
  queueUserSelect.disabled = isJoined
  queueJoinButton.disabled = isJoined
  queueControls.hidden = false
  queuePosition.textContent = `Row ${selectedRowIndex + 1} of ${queue.length}: ${row.userName} - ${row.meetingNumber}`
}

const parseSpreadsheet = async (file) => {
  const workbook = window.XLSX.read(await file.arrayBuffer(), { type: 'array' })
  const firstSheetName = workbook.SheetNames[0]

  if (!firstSheetName) {
    throw new Error('The spreadsheet does not contain a worksheet.')
  }

  const worksheet = workbook.Sheets[firstSheetName]
  const records = window.XLSX.utils.sheet_to_json(worksheet, { defval: '', raw: false })

  if (records.length === 0) {
    throw new Error('The first worksheet does not contain any meeting rows.')
  }

  const headers = Object.keys(records[0]).map(normalizeHeader)
  if (!headers.includes('meetingnumber') || !headers.includes('username')) {
    throw new Error('The first worksheet must have meetingNumber and userName columns.')
  }

  return records.map((record, index) => {
    const values = Object.fromEntries(
      Object.entries(record).map(([header, value]) => [normalizeHeader(header), String(value ?? '').trim()])
    )
    const rowNumber = index + 2
    const meetingNumber = values.meetingnumber || ''
    const userName = values.username || ''

    if (!meetingNumber || !/^\d+$/.test(meetingNumber)) {
      throw new Error(`Spreadsheet row ${rowNumber}: meetingNumber must contain digits only.`)
    }

    if (!userName) {
      throw new Error(`Spreadsheet row ${rowNumber}: userName is required.`)
    }

    return {
      meetingNumber,
      password: values.password || '',
      userName,
      userEmail: values.useremail || ''
    }
  })
}

spreadsheetInput.addEventListener('change', async () => {
  const file = spreadsheetInput.files[0]
  if (!file) return

  queueStatus.textContent = 'Reading spreadsheet...'

  try {
    const parsedRows = await parseSpreadsheet(file)
    queue = parsedRows
    selectedRowIndex = 0
    queueUserSelect.replaceChildren(
      ...queue.map((row, index) => {
        const option = document.createElement('option')
        option.value = String(index)
        option.textContent = `${index + 1}. ${row.userName} (${row.meetingNumber})`
        return option
      })
    )
    updateQueueSelection()
    queueStatus.textContent = `Loaded ${queue.length} meeting row${queue.length === 1 ? '' : 's'}. Join one meeting at a time; leave before selecting another row.`
  } catch (error) {
    queueStatus.textContent = error instanceof Error ? error.message : String(error)
  } finally {
    spreadsheetInput.value = ''
  }
})

queueUserSelect.addEventListener('change', () => {
  if (!isJoined) {
    selectedRowIndex = Number(queueUserSelect.value)
    updateQueueSelection()
  }
})

queueJoinButton.addEventListener('click', () => {
  if (!isJoined && selectedRowIndex >= 0) {
    form.requestSubmit()
  }
})

form.addEventListener('submit', async (event) => {
  event.preventDefault()
  if (isJoined) return
  if (!client) {
    showError('The Zoom Meeting SDK is unavailable. Refresh the page before joining.')
    return
  }

  joinButton.disabled = true
  statusMessage.textContent = 'Connecting to the meeting...'

  const formData = new FormData(form)
  const meetingNumber = formData.get('meetingNumber').trim()
  const password = formData.get('password').trim()
  const userName = formData.get('userName').trim()
  const userEmail = formData.get('userEmail').trim()

  try {
    const response = await fetch('/', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ meetingNumber, role: 0 })
    })
    const auth = await response.json()

    if (!response.ok) {
      const details = auth.errors?.map(({ property, reason }) => `${property}: ${reason}`).join('; ')
      throw new Error(details || 'The signature service rejected the request.')
    }

    if (!auth.signature || !auth.sdkKey) {
      throw new Error('The signature service response is missing the signature or SDK key.')
    }

    if (!isInitialized) {
      await client.init({
        zoomAppRoot: meetingRoot,
        language: 'en-US',
        patchJsMedia: true
      })
      isInitialized = true
    }

    await client.join({
      signature: auth.signature,
      sdkKey: auth.sdkKey,
      meetingNumber,
      password,
      userName,
      ...(userEmail ? { userEmail } : {})
    })

    isJoined = true
    joinButton.disabled = true
    leaveButton.hidden = false
    updateQueueSelection()
    statusMessage.textContent = 'You have joined the meeting.'
  } catch (error) {
    showError(error)
  } finally {
    joinButton.disabled = isJoined
  }
})

leaveButton.addEventListener('click', async () => {
  leaveButton.disabled = true
  statusMessage.textContent = 'Leaving the meeting...'

  try {
    await client.leaveMeeting()
    isJoined = false
    leaveButton.hidden = true
    joinButton.disabled = false
    updateQueueSelection()
    statusMessage.textContent = 'You have left the meeting.'
  } catch (error) {
    showError(error)
  } finally {
    leaveButton.disabled = false
  }
})

form.addEventListener('input', () => {
  if (!isJoined && statusMessage.textContent !== 'Connecting to the meeting...') statusMessage.textContent = ''
})
