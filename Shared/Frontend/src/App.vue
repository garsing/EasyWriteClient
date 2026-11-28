<template>
  <div
    class="app-shell"
    :class="{
      'host-desktop': isDesktopHost,
      'layout-compact': isDesktopHost && layoutMode === 'compact'
    }"
  >
    <!-- 完整版：任务侧栏；缩小版对齐插件，无侧栏 -->
    <TaskSidebar
      v-if="isDesktopHost && layoutMode === 'expanded'"
      :collapsed="sidebarCollapsed"
      :tasks="displayTaskList"
      :run-marks="runMarks"
      :open-files="openFiles"
      :selected-open-file-ids="selectedOpenFileIds"
      :active-id="activeTaskId"
      :loading="taskListLoading"
      :error="taskListError"
      :loading-more="taskListLoadingMore"
      :has-more="taskListHasMore"
      @toggle="handleSidebarToggle"
      @new-task="handleDesktopNewTask"
      @select="handleDesktopSelectTask"
      @select-open-file="handleSelectOpenFile"
      @load-more="loadMoreTasks"
      @refresh-open-files="applyOpenFiles"
      @rename="handleRenameTask"
      @delete="handleDeleteTask"
    />
    <div
      class="chat-container"
      @click.capture="onChatLinkClick"
      @dragenter.prevent="onChatDragEnter"
      @dragleave.prevent="onChatDragLeave"
      @dragover.prevent="onChatDragOver"
      @drop.prevent="onChatDrop"
      @paste.capture="onChatPaste"
    >
      <div v-if="chatDragOver" class="chat-drop-hint">拖放到此处以上传为对话附件</div>
      <div
        v-if="isDesktopHost && layoutMode === 'expanded' && headerConversation.show"
        class="chat-title-bar"
      >
        <ConversationTitle
          size="expanded"
          :title="headerConversation.title"
          :editable="headerConversation.editable"
          :conversation-id="headerConversation.id"
          @rename="handleRenameTask"
        />
        <ConversationSearch
          ref="conversationSearchRef"
          :open="convSearchOpen"
          :query="convSearchQuery"
          :index="convSearchIndex"
          :total="convSearchTotal"
          @open="openConvSearch"
          @close="closeConvSearch"
          @query="onConvSearchQuery"
          @enter="onConvSearchEnter"
          @prev="stepConvSearch(-1)"
          @next="stepConvSearch(1)"
        />
      </div>
      <div v-if="convSearchMiss" class="conv-search-miss" role="status">
        <span class="conv-search-miss-icon" aria-hidden="true">i</span>
        未找到匹配内容
      </div>
      <!-- 插件顶栏；缩小版顶栏：历史 / 新建 / 设置 -->
      <ChatHeader v-if="!isDesktopHost" />
      <div
        v-else-if="layoutMode === 'compact'"
        class="compact-chrome"
        @keydown.esc.stop="historyPopoverOpen = false"
      >
        <ChatHeader
          variant="compact"
          :show-title="headerConversation.show"
          :title="headerConversation.title"
          :editable="headerConversation.editable"
          :conversation-id="headerConversation.id"
          @history="toggleHistoryPopover"
          @add="handleDesktopNewTask"
          @rename="handleRenameTask"
        />
        <ConversationHistoryPopover
          v-if="historyPopoverOpen"
          :tasks="displayTaskList"
          :run-marks="runMarks"
          :loading="taskListLoading"
          :error="taskListError"
          :loading-more="taskListLoadingMore"
          :has-more="taskListHasMore"
          :active-id="activeTaskId"
          @select="handleCompactSelectTask"
          @close="historyPopoverOpen = false"
          @load-more="loadMoreTasks"
          @rename="handleRenameTask"
          @delete="handleDeleteTask"
        />
      </div>
      <ChatMessages
        v-if="messages.length > 0"
        :messages="messages"
        :running="visibleTurnRunning"
        :live-timer-text="liveTimerText"
        :pin-to-latest-token="pinToLatestToken"
        :pin-user-to-top-token="pinUserToTopToken"
        :pending-user-pin="pendingUserPin"
        :search-query="convSearchQuery"
        :search-index="convSearchIndex"
        :search-scroll-token="convSearchScrollToken"
        @search-count="onConvSearchCount"
      />
      <ChatEmptyState
        v-else
        :operation-guide="emptyGuide"
        :recommendations="emptyRecommendations"
        :disabled="isProcessing"
        @select-recommendation="handleSend"
      />
      <div v-if="panelHint" class="panel-hint">{{ panelHint }}</div>
      <TodoProgressBar
        :visible="todoBarVisible"
        :expanded="todoBarExpanded"
        :todos="todoBarTodos"
        @toggle="todoBarExpanded = !todoBarExpanded"
      />
      <ChatInput
        @send="handleSend"
        @stop="handleUserStop"
        @ignore="handleLoopIgnore"
        @remove-attachment="removeChatAttachment"
        @dropped-files="onInputAreaFilesDrop"
        @remove-selected-open-file="handleRemoveSelectedOpenFile"
        :loading="isProcessing"
        :isProcessing="isProcessing"
        :desktop="isDesktopHost && layoutMode === 'expanded'"
        :show-open-file-chips="isDesktopHost"
        :attachments="chatAttachmentItems"
        :selected-open-files="selectedOpenFiles"
        :loop-confirm-visible="loopConfirm !== null"
        :loop-repeats="loopConfirm ? loopConfirm.repeats : 0"
        :loop-steps="loopConfirm ? loopConfirm.steps : []"
      />
    </div>
  </div>
</template>

<script setup>
import { ref, reactive, computed, watch, onMounted, onUnmounted, nextTick } from 'vue'
import ChatHeader from './components/ChatHeader.vue'
import ConversationTitle from './components/ConversationTitle.vue'
import ConversationSearch from './components/ConversationSearch.vue'
import ChatMessages from './components/ChatMessages.vue'
import ChatEmptyState from './components/ChatEmptyState.vue'
import ChatInput from './components/ChatInput.vue'
import TodoProgressBar from './components/TodoProgressBar.vue'
import TaskSidebar from './components/TaskSidebar.vue'
import ConversationHistoryPopover from './components/ConversationHistoryPopover.vue'
import { useWebViewBridge, logHostDebug } from './composables/useWebViewBridge.js'
import { useChatFileUpload } from './composables/useChatFileUpload'
import { ToolCallAccumulator } from './utils/toolCallAccumulator'
import { fetchChatEmptyState } from './services/chatEmptyStateApi.js'
import { listConversations, renameConversation, deleteConversation, CONVERSATION_PAGE_SIZE } from './services/conversationsApi.js'
import { clearApiConfigCache } from './services/knowledgeBaseApi.js'
import {
  MAX_SELECTED_OPEN_FILES,
  selectedOpenFilesState,
  toSelectedOpenFile,
  appendToUserContent,
  stripSelectedOpenFilesAppendix,
  pruneSelectionByOpenFiles
} from './utils/selectedOpenFiles.js'
import {
  appendChatAttachmentsToUserContent,
  snapshotAttachments,
  stripChatAttachmentsAppendix,
  stripVisionPersistNotes,
  normalizeHistoryAttachments
} from './utils/chatAttachments.js'
import {
  collectClipboardFiles,
  clipboardPlainText,
  fileFromHostClipboardPayload,
  shouldBlockPasteForHost,
  shouldTryHostClipboard
} from './utils/clipboardChatImages.js'
import {
  DRAFT_TASK_ID,
  makeDraftTaskItem,
  stashDraftInputFromLive,
  peekStashedDraftInput,
  clearStashedDraftInput,
  clearAllDraftInput
} from './utils/draftChatInput.js'

const { sendMessage, onMessage, isWebView2 } = useWebViewBridge()
const chatFile = useChatFileUpload()
/** 须为 setup 顶层 ref，模板才能解包并驱动输入区附件条 */
const chatAttachmentItems = chatFile.items

function detectDesktopHost () {
  try {
    return new URLSearchParams(window.location.search).get('host') === 'desktop'
  } catch {
    return false
  }
}

const isDesktopHost = detectDesktopHost()
/** Desktop 窗口形态：完整版 expanded / 缩小版 compact（由 C# layoutModeChanged 驱动） */
const layoutMode = ref('expanded')
const sidebarCollapsed = ref(false)
/** 递增后 ChatMessages 强制钉到最新（切历史 / 切形态 / 发送新消息） */
const pinToLatestToken = ref(0)
const pinUserToTopToken = ref(0)
const pendingUserPin = ref(false)

const historyPopoverOpen = ref(false)

function reportCompactUiBusy (busy) {
  if (!isDesktopHost || layoutMode.value !== 'compact') return
  sendMessage('compactUiBusy', { busy: !!busy }).catch(() => {})
}

function applyLayoutMode (mode) {
  if (mode !== 'compact' && mode !== 'expanded') return
  const changed = layoutMode.value !== mode
  const wasCompact = layoutMode.value === 'compact'
  layoutMode.value = mode
  if (historyPopoverOpen.value) {
    historyPopoverOpen.value = false
  } else if (wasCompact && mode !== 'compact') {
    reportCompactUiBusy(false)
  }
  // 缩小版无侧栏；完整版默认展开侧栏
  sidebarCollapsed.value = mode !== 'expanded'
  if (!changed) return
  // 形态一变容器高度先抖：立刻重新钉底，避免 scroll 把跟随打掉后流式不再贴最新
  nextTick(() => {
    pendingUserPin.value = false
    pinToLatestToken.value++
  })
}

watch(historyPopoverOpen, (open) => {
  reportCompactUiBusy(open)
})

function handleSidebarToggle () {
  if (!isDesktopHost || layoutMode.value !== 'expanded') return
  sidebarCollapsed.value = !sidebarCollapsed.value
}

async function toggleHistoryPopover () {
  if (historyPopoverOpen.value) {
    historyPopoverOpen.value = false
    return
  }
  historyPopoverOpen.value = true
  await refreshTaskList()
  // watch 会 reportCompactUiBusy(true)
}

async function handleCompactSelectTask (item) {
  await handleDesktopSelectTask(item)
  historyPopoverOpen.value = false
}

async function handleRenameTask ({ id, title, previous }) {
  const item = taskList.value.find((t) => String(t.id) === String(id))
  if (!item || item.isDraft) return
  item.title = title
  try {
    const data = await renameConversation(id, title)
    if (data && typeof data.title === 'string') {
      item.title = data.title
    }
  } catch (e) {
    item.title = previous
    const msg = e?.message || '重命名失败'
    panelHint.value = msg
    setTimeout(() => {
      if (panelHint.value === msg) panelHint.value = ''
    }, 2000)
  }
}

async function handleDeleteTask ({ id }) {
  const item = taskList.value.find((t) => String(t.id) === String(id))
  if (!item || item.isDraft) return
  const wasActive = String(activeTaskId.value) === String(id)
  try {
    await deleteConversation(id)
  } catch (e) {
    const msg = e?.message || '删除失败'
    panelHint.value = msg
    setTimeout(() => {
      if (panelHint.value === msg) panelHint.value = ''
    }, 2000)
    return
  }
  taskList.value = taskList.value.filter((t) => String(t.id) !== String(id))
  try {
    const res = await sendMessage('deleteSessionDirectory', {
      conversationId: id,
      sessionDir: item.session_dir
    })
    if (res && res.success === false) {
      console.warn('[App] 工作区目录未删除:', res.message || res)
    }
  } catch (e) {
    console.warn('[App] 工作区目录未删除:', e?.message || e)
  }
  if (wasActive) {
    await handleDesktopNewTask()
  }
}
const taskList = ref([])
const taskListLoading = ref(false)
const taskListLoadingMore = ref(false)
const taskListHasMore = ref(false)
const taskListPage = ref(0)
const taskListError = ref('')
const activeTaskId = ref(null)
/** 从「新对话」点进历史后，列表顶保留可切回的「新对话」 */
const draftSlotVisible = ref(false)
/** addConversation 会 clearMessages，延后到清空后再还原输入框 */
let pendingRestoreDraftInput = null

const displayTaskList = computed(() => {
  const list = Array.isArray(taskList.value) ? taskList.value : []
  if (!draftSlotVisible.value) return list
  if (list.some((t) => String(t.id) === DRAFT_TASK_ID || t.isDraft)) return list
  return [makeDraftTaskItem(), ...list]
})

function isOnNewChatDraft () {
  if (String(activeTaskId.value) === DRAFT_TASK_ID) return true
  return activeTaskId.value == null
    || activeTaskId.value === ''
    || String(activeTaskId.value) === '-1'
}

const headerConversation = computed(() => {
  if (isOnNewChatDraft()) {
    return { show: false, title: '', editable: false, id: null }
  }
  const item = displayTaskList.value.find((t) => String(t.id) === String(activeTaskId.value))
  if (!item || item.isDraft) {
    return { show: false, title: '', editable: false, id: null }
  }
  return {
    show: true,
    title: item.title || '未命名任务',
    editable: true,
    id: item.id
  }
})

const convSearchOpen = ref(false)
const convSearchQuery = ref('')
const convSearchIndex = ref(0)
const convSearchTotal = ref(0)
const convSearchScrollToken = ref(0)
const convSearchMiss = ref(false)
const conversationSearchRef = ref(null)
let convSearchMissTimer = null

function hideConvSearchMiss () {
  convSearchMiss.value = false
  if (convSearchMissTimer != null) {
    clearTimeout(convSearchMissTimer)
    convSearchMissTimer = null
  }
}

function showConvSearchMiss () {
  convSearchMiss.value = true
  if (convSearchMissTimer != null) clearTimeout(convSearchMissTimer)
  convSearchMissTimer = setTimeout(() => {
    convSearchMiss.value = false
    convSearchMissTimer = null
  }, 2000)
}

function closeConvSearch () {
  convSearchOpen.value = false
  convSearchQuery.value = ''
  convSearchIndex.value = 0
  convSearchTotal.value = 0
  hideConvSearchMiss()
}

function openConvSearch () {
  if (!isDesktopHost || layoutMode.value !== 'expanded' || !headerConversation.value.show) return
  convSearchOpen.value = true
  nextTick(() => conversationSearchRef.value?.focus())
}

function onConvSearchQuery (value) {
  convSearchQuery.value = value == null ? '' : String(value)
  convSearchIndex.value = 0
  hideConvSearchMiss()
}

function onConvSearchCount (count) {
  const n = Number(count) || 0
  convSearchTotal.value = n
  if (n > 0 && convSearchIndex.value >= n) convSearchIndex.value = n - 1
}

function stepConvSearch (dir) {
  const n = convSearchTotal.value
  if (n < 1) return
  convSearchIndex.value = (convSearchIndex.value + dir + n) % n
  convSearchScrollToken.value += 1
}

function onConvSearchEnter () {
  if (!convSearchQuery.value.trim()) return
  if (convSearchTotal.value < 1) {
    showConvSearchMiss()
    return
  }
  stepConvSearch(1)
}

function onConvSearchKeyDown (e) {
  if (e.key === 'Escape' && convSearchOpen.value) {
    const inTitleEdit = e.target?.closest?.('.conv-title-input')
    closeConvSearch()
    if (!inTitleEdit) e.stopPropagation()
    return
  }
  if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && (e.key === 'f' || e.key === 'F')) {
    if (!isDesktopHost || layoutMode.value !== 'expanded' || !headerConversation.value.show) return
    e.preventDefault()
    openConvSearch()
  }
}

watch(activeTaskId, (next, prev) => {
  if (prev == null || String(next) === String(prev)) return
  closeConvSearch()
})

function onHistoryOutsidePointerDown (e) {
  if (!historyPopoverOpen.value) return
  const t = e.target
  if (t?.closest?.('.history-popover')) return
  if (t?.closest?.('.history-ctx-menu')) return
  if (t?.closest?.('.history-delete-confirm')) return
  if (t?.closest?.('.header-history-button')) return
  historyPopoverOpen.value = false
}

function clearInputBox () {
  window.dispatchEvent(new CustomEvent('clearInput'))
}

function restoreInputBox (value) {
  restoreInputValue(value == null ? '' : String(value))
}
const openFiles = ref([])
/** Desktop：已选打开文件（芯片 / 发送附加段）；不落库、不跟会话走 */
const selectedOpenFiles = selectedOpenFilesState
const selectedOpenFileIds = computed(() => selectedOpenFiles.value.map((x) => x.id))

watch(openFiles, (list) => {
  // 仅在拿到真实列表时 prune；缺字段/非数组不碰选中，避免切会话误清芯片
  if (!Array.isArray(list)) return
  selectedOpenFiles.value = pruneSelectionByOpenFiles(selectedOpenFiles.value, list)
})

function handleSelectOpenFile (item) {
  if (!isDesktopHost) return
  const sel = toSelectedOpenFile(item)
  if (selectedOpenFiles.value.some((x) => x.id === sel.id)) return
  if (selectedOpenFiles.value.length >= MAX_SELECTED_OPEN_FILES) {
    panelHint.value = '最多选择 15 个文件'
    setTimeout(() => {
      if (panelHint.value === '最多选择 15 个文件') panelHint.value = ''
    }, 2000)
    return
  }
  selectedOpenFiles.value = [...selectedOpenFiles.value, sel]
}

function handleRemoveSelectedOpenFile (id) {
  selectedOpenFiles.value = selectedOpenFiles.value.filter((x) => x.id !== id)
}

function applyOpenFiles (items) {
  if (Array.isArray(items)) openFiles.value = items
}

async function refreshOpenFiles () {
  if (!isDesktopHost) return
  try {
    const res = await sendMessage('getOpenFiles', {})
    const items = res?.items ?? res?.data?.items
    openFiles.value = Array.isArray(items) ? items : []
  } catch (e) {
    console.warn('[App] getOpenFiles failed:', e?.message || e)
  }
}

async function refreshTaskList () {
  if (!isDesktopHost) return
  taskListLoading.value = true
  taskListError.value = ''
  try {
    const data = await listConversations({ page: 1, pageSize: CONVERSATION_PAGE_SIZE })
    taskList.value = data.conversations
    taskListPage.value = data.page
    taskListHasMore.value = !!data.hasMore
  } catch (e) {
    const msg = String(e?.message || '')
    const authFailed = /401|403|Not authenticated|未登录|未认证/i.test(msg)
    taskListError.value = authFailed ? '' : (e?.message || '加载任务失败')
    taskList.value = []
    taskListPage.value = 0
    taskListHasMore.value = false
  } finally {
    taskListLoading.value = false
  }
}

async function loadMoreTasks () {
  if (!isDesktopHost || taskListLoading.value || taskListLoadingMore.value || !taskListHasMore.value) {
    return
  }

  taskListLoadingMore.value = true
  try {
    const data = await listConversations({
      page: taskListPage.value + 1,
      pageSize: CONVERSATION_PAGE_SIZE
    })
    const seen = new Set(taskList.value.map((t) => String(t.id)))
    const extra = data.conversations.filter((t) => !seen.has(String(t.id)))
    taskList.value = [...taskList.value, ...extra]
    taskListPage.value = data.page
    taskListHasMore.value = !!data.hasMore
  } catch (e) {
    console.warn('[App] loadMoreTasks failed:', e?.message || e)
  } finally {
    taskListLoadingMore.value = false
  }
}

async function handleDesktopNewTask () {
  try {
    draftSlotVisible.value = false
    clearAllDraftInput()
    clearInputBox()
    await sendMessage('addConversation', {})
    activeTaskId.value = DRAFT_TASK_ID
    await refreshTaskList()
  } catch (e) {
    console.error('[App] 新建任务失败:', e)
  }
}

async function handleDesktopSelectTask (item) {
  if (!item?.id) return

  // 切回「新对话」草稿
  if (item.isDraft || String(item.id) === DRAFT_TASK_ID) {
    try {
      const text = peekStashedDraftInput()
      pendingRestoreDraftInput = text
      await sendMessage('addConversation', {})
      activeTaskId.value = DRAFT_TASK_ID
      draftSlotVisible.value = false
      await refreshTaskList()
      // 若宿主未推 clearMessages，仍兜底还原
      await nextTick()
      if (pendingRestoreDraftInput != null) {
        restoreInputBox(pendingRestoreDraftInput)
        pendingRestoreDraftInput = null
        clearStashedDraftInput()
      }
    } catch (e) {
      pendingRestoreDraftInput = null
      console.error('[App] 切回新对话失败:', e)
    }
    return
  }

  try {
    if (isOnNewChatDraft()) {
      stashDraftInputFromLive()
      draftSlotVisible.value = true
      clearInputBox()
    }
    activeTaskId.value = item.id
    const res = await sendMessage('openConversation', { id: item.id })
    if (!res?.success) {
      console.error('[App] 打开任务失败:', res?.message)
      return
    }
  } catch (e) {
    console.error('[App] 打开任务失败:', e)
  }
}

const emptyGuide = ref('')
const emptyRecommendations = ref([])

async function loadEmptyState () {
  emptyGuide.value = ''
  emptyRecommendations.value = []
  try {
    let documentEmpty = true
    try {
      const res = await sendMessage('getDocumentEmptyState', {})
      if (res?.success && res.data && typeof res.data.documentEmpty === 'boolean') {
        documentEmpty = res.data.documentEmpty
      }
    } catch (e) {
      console.warn('[App] getDocumentEmptyState 失败，按空白文档处理:', e)
    }
    const data = await fetchChatEmptyState(documentEmpty)
    emptyGuide.value = data.operation_guide || ''
    emptyRecommendations.value = Array.isArray(data.recommendations) ? data.recommendations : []
  } catch (e) {
    console.warn('[App] 拉取空状态引导失败（静默）:', e?.message || e)
  }
}

const chatDragOver = ref(false)
let chatDragDepth = 0

function showAttachLimitHint () {
  panelHint.value = '一次最多 10 个附件'
  setTimeout(() => {
    if (panelHint.value === '一次最多 10 个附件') panelHint.value = ''
  }, 2000)
}

function onChatDragEnter () {
  chatDragDepth++
  chatDragOver.value = true
}

function onChatDragOver (e) {
  e.preventDefault()
  if (e.dataTransfer) {
    try {
      e.dataTransfer.dropEffect = 'copy'
    } catch (_) {
      /* ignore */
    }
  }
}

function onChatDragLeave (e) {
  const next = e.relatedTarget
  if (next && e.currentTarget && e.currentTarget.contains(next)) {
    return
  }
  chatDragDepth = Math.max(0, chatDragDepth - 1)
  if (chatDragDepth === 0) chatDragOver.value = false
}

function onChatDrop (e) {
  e.preventDefault()
  chatDragDepth = 0
  chatDragOver.value = false
  const files = Array.from(e.dataTransfer?.files || []).filter(Boolean)
  if (isWebView2) {
    logHostDebug(`对话框拖放 files=${files.length} names=${files.map((f) => f.name).join(',')}`)
  }
  if (files.length) {
    onInputAreaFilesDrop(files)
  }
}

function onChatLinkClick (e) {
  const target = e.target
  if (!target || typeof target.closest !== 'function') return
  const anchor = target.closest('a[href]')
  if (!anchor || (e.currentTarget && !e.currentTarget.contains(anchor))) return
  const raw = anchor.getAttribute('href') || anchor.href
  if (!raw || raw.charAt(0) === '#' || raw.toLowerCase().indexOf('javascript:') === 0) return
  let abs = ''
  try {
    abs = new URL(raw, window.location.href).href
  } catch (_) {
    return
  }
  if (!/^https?:\/\//i.test(abs)) return
  if (/^https?:\/\/appassets\.local\b/i.test(abs)) return
  e.preventDefault()
  e.stopPropagation()
  sendMessage('openUrlInYiWriteBrowser', { url: abs }).catch((err) => {
    console.warn('[App] 打开易写浏览器失败', err?.message || err)
  })
}

async function readClipboardFromHost () {
  try {
    return await sendMessage('readClipboardImage', {})
  } catch (e) {
    console.warn('[App] readClipboardImage 失败', e?.message || e)
    return null
  }
}

/** 粘贴被拦截但宿主无文件/图片时，把纯文本（如 Windows 路径）补进输入框光标处 */
function insertTextIntoChatInput (text) {
  window.dispatchEvent(new CustomEvent('insertTextAtCursor', { detail: { text } }))
}

/** 对话框粘贴：JS clipboard 优先；WebView2 读不到时问宿主（截图 / 资源管理器复制文件） */
async function onChatPaste (e) {
  const files = collectClipboardFiles(e.clipboardData)
  if (files.length && isWebView2) {
    e.preventDefault()
    e.stopPropagation()
    const res = await readClipboardFromHost()
    if (res && res.kind === 'files') {
      if (res.limitHit === true || res.limitHit === 1) showAttachLimitHint()
      return
    }
    const hostFile = fileFromHostClipboardPayload(res)
    if (hostFile) {
      onInputAreaFilesDrop([hostFile])
      return
    }
    onInputAreaFilesDrop(files)
    return
  }
  if (files.length) {
    e.preventDefault()
    e.stopPropagation()
    onInputAreaFilesDrop(files)
    return
  }
  if (!isWebView2 || !shouldTryHostClipboard(e.clipboardData)) return
  // await 之后 paste 事件的 clipboardData 可能失效，纯文本先同步取出
  const plainText = clipboardPlainText(e.clipboardData)
  const blocked = shouldBlockPasteForHost(e.clipboardData)
  if (blocked) {
    e.preventDefault()
    e.stopPropagation()
  }
  const res = await readClipboardFromHost()
  if (!res || res.success === false) {
    // 宿主剪贴板没有文件/图片（复制的只是路径文本）：把拦下的文本补回输入框
    if (blocked && plainText) insertTextIntoChatInput(plainText)
    return
  }
  if (res.kind === 'files') {
    if (res.limitHit === true || res.limitHit === 1) {
      showAttachLimitHint()
    }
    return
  }
  const file = fileFromHostClipboardPayload(res)
  if (file) {
    onInputAreaFilesDrop([file])
  }
}

/** 输入区在捕获阶段已拦截文件拖放并上报，与消息区拖放共用上传逻辑 */
async function onInputAreaFilesDrop (files) {
  chatDragDepth = 0
  chatDragOver.value = false
  if (!files || !files.length) return
  const result = await chatFile.startUploadMany(files)
  if (result === 'limit') {
    showAttachLimitHint()
  }
}

function removeChatAttachment (id) {
  chatFile.remove(id)
}

const messages = ref([])
const slots = reactive({})

function slotKey (id) {
  if (isDraftConversationId(id)) return DRAFT_TASK_ID
  return String(id)
}

function ensureSlot (id) {
  const key = slotKey(id)
  if (!slots[key]) {
    slots[key] = {
      key,
      messages: [],
      isProcessing: false,
      startedAtMs: null,
      loopConfirm: null,
      drainActive: false,
      drainRisk: 'none',
      panelHint: '',
      stoppedLocally: false,
      pendingSendPayload: null,
      finishedUnseen: false,
      runKey: null,
      accumulators: new Map()
    }
  }
  return slots[key]
}

function findSlotByRunKey (runKey) {
  if (!runKey) return null
  return Object.values(slots).find((slot) => slot.runKey === runKey) || null
}

function resolveSlot (payload) {
  if (!payload) return null
  const byRun = findSlotByRunKey(payload.runKey)
  if (byRun) return byRun
  const id = payload.conversationId ?? payload.conversation_id
  if (id == null || id === '') return null
  return ensureSlot(id)
}

function isViewing (slot) {
  return slot && slot.key === slotKey(activeTaskId.value)
}

function bindView () {
  const slot = ensureSlot(activeTaskId.value)
  messages.value = slot.messages
  isProcessing.value = slot.isProcessing
  loopConfirm.value = slot.loopConfirm
  drainActive.value = slot.drainActive
  drainRisk.value = slot.drainRisk
  panelHint.value = slot.panelHint
  stoppedLocally.value = slot.stoppedLocally
  pendingSendPayload.value = slot.pendingSendPayload
  if (slot.isProcessing && slot.startedAtMs) {
    liveTimer.value = { conversationId: slot.key, startedAtMs: slot.startedAtMs }
    ensureLiveTimerTick()
  } else {
    liveTimer.value = null
  }
  slot.finishedUnseen = false
}

function syncSlotFromView (slot) {
  if (!isViewing(slot)) return
  slot.loopConfirm = loopConfirm.value
  slot.drainActive = drainActive.value
  slot.drainRisk = drainRisk.value
  slot.panelHint = panelHint.value
  slot.stoppedLocally = stoppedLocally.value
  slot.pendingSendPayload = pendingSendPayload.value
}

function markProcessing (slot, value) {
  const was = slot.isProcessing
  slot.isProcessing = value
  if (value) {
    slot.finishedUnseen = false
    slot.stoppedLocally = false
    if (!slot.startedAtMs) slot.startedAtMs = Date.now()
    ensureLiveTimerTick()
  } else if (was) {
    slot.startedAtMs = null
    slot.loopConfirm = null
    if (!isViewing(slot)) slot.finishedUnseen = true
  }
  if (isViewing(slot)) {
    isProcessing.value = value
    loopConfirm.value = slot.loopConfirm
    if (value) {
      liveTimer.value = { conversationId: slot.key, startedAtMs: slot.startedAtMs }
    } else {
      liveTimer.value = null
    }
  }
}

const runMarks = computed(() => {
  const active = slotKey(activeTaskId.value)
  const marks = {}
  Object.values(slots).forEach((slot) => {
    if (!slot.key || slot.key === DRAFT_TASK_ID || slot.key.startsWith('run:') || slot.key.startsWith('hold:')) return
    if (slot.isProcessing) marks[slot.key] = 'running'
    else if (slot.finishedUnseen && slot.key !== active) marks[slot.key] = 'done'
  })
  return marks
})

/** 当前会话进行中的那一轮。切会话不清，结束或点停止才丢。 */
const liveTimer = ref(null)
const liveTimerNowMs = ref(0)
let liveTimerTick = null

function isDraftConversationId (id) {
  return id == null || id === '' || String(id) === '-1' || String(id) === DRAFT_TASK_ID
}

function sameConversation (a, b) {
  if (isDraftConversationId(a) && isDraftConversationId(b)) return true
  return String(a) === String(b)
}

function formatLiveTimer (elapsedMs) {
  const totalSec = Math.max(0, Math.floor(Number(elapsedMs) / 1000))
  const hours = Math.floor(totalSec / 3600)
  const minutes = Math.floor((totalSec % 3600) / 60)
  const seconds = totalSec % 60
  if (hours > 0) {
    return minutes > 0 ? `已处理 ${hours}小时${minutes}分` : `已处理 ${hours}小时`
  }
  if (minutes > 0) {
    return seconds > 0 ? `已处理 ${minutes}分${seconds}秒` : `已处理 ${minutes}分`
  }
  return `已处理 ${totalSec}s`
}

function ensureLiveTimerTick () {
  if (liveTimerTick != null) return
  liveTimerTick = setInterval(() => {
    liveTimerNowMs.value = Date.now()
  }, 1000)
}

function clearLiveTimer () {
  liveTimer.value = null
  if (liveTimerTick != null) {
    clearInterval(liveTimerTick)
    liveTimerTick = null
  }
}

function startLiveTimer () {
  const startedAtMs = Date.now()
  liveTimer.value = {
    conversationId: activeTaskId.value,
    startedAtMs
  }
  liveTimerNowMs.value = startedAtMs
  ensureLiveTimerTick()
}

function rekeyLiveTimer (conversationId) {
  const slot = liveTimer.value
  if (!slot || !isDraftConversationId(slot.conversationId)) return
  if (isDraftConversationId(conversationId)) return
  liveTimer.value = { ...slot, conversationId }
}

function userMessageIndexes () {
  const indexes = []
  for (let i = 0; i < messages.value.length; i++) {
    if (messages.value[i].role === 'user') indexes.push(i)
  }
  return indexes
}

function hasAssistantAfter (userIndex) {
  for (let i = userIndex + 1; i < messages.value.length; i++) {
    const message = messages.value[i]
    if (message.role === 'user') return false
    if (!message.isHint) return true
  }
  return false
}

/** 回推一到就写入本轮 user。下一条已经发出、后面还没有助手时，写到倒数第二条。 */
function applyTurnTiming (durationMs) {
  const indexes = userMessageIndexes()
  if (!indexes.length) return
  const last = indexes[indexes.length - 1]
  if (!hasAssistantAfter(last) && indexes.length >= 2) {
    messages.value[indexes[indexes.length - 2]].duration_ms = durationMs
    return
  }
  messages.value[last].duration_ms = durationMs
}
const isProcessing = ref(false)
const visibleTurnRunning = computed(() => {
  const slot = liveTimer.value
  if (!slot || !isProcessing.value) return false
  return sameConversation(slot.conversationId, activeTaskId.value)
})
const liveTimerText = computed(() => {
  const slot = liveTimer.value
  if (!slot || !visibleTurnRunning.value) return ''
  return formatLiveTimer(liveTimerNowMs.value - slot.startedAtMs)
})
watch(activeTaskId, () => {
  bindView()
})
const loopConfirm = ref(null)
const stoppedLocally = ref(false)
const drainActive = ref(false)
const drainRisk = ref('none')
const pendingSendPayload = ref(null)
const DRAIN_HINT = '仍有工具在运行…'
const panelHint = ref('')
const pendingInput = ref('') // 保存待发送的消息（用于登录失败时恢复）
const receivedBackendMessages = ref(new Set()) // 保存已收到后端消息的用户消息ID（用于判断是否应该移除）

// 清除输入框的方法
const clearInput = () => {
  const event = new CustomEvent('clearInput')
  window.dispatchEvent(event)
}

function removeDrainHint () {
  for (let i = messages.value.length - 1; i >= 0; i--) {
    const m = messages.value[i]
    if (m && m.isHint && m.content === DRAIN_HINT) {
      messages.value.splice(i, 1)
      break
    }
  }
}

/** 用户点停止：计时马上消失。这一轮没有自然收尾，先保持展开，下一问再整轮收进「奋力工作的记录」 */
function handleUserStop () {
  clearLiveTimer()
  loopConfirm.value = null
  for (let i = messages.value.length - 1; i >= 0; i--) {
    const m = messages.value[i]
    if (m.role === 'user') break
    if (m.role === 'system' && !m.isHint) {
      m.aborted = true
    }
  }
  if (pendingSendPayload.value) {
    removeDrainHint()
    pendingSendPayload.value = null
    isProcessing.value = false
    return
  }
  stoppedLocally.value = true
  const stopSlot = ensureSlot(activeTaskId.value)
  stopSlot.stoppedLocally = true
  sendMessage('stopRequest', {
    conversationId: activeTaskId.value,
    runKey: stopSlot.runKey
  }).catch((err) => {
    console.error('停止请求失败:', err)
    isProcessing.value = false
  })
}

async function handleLoopIgnore () {
  const prev = loopConfirm.value
  loopConfirm.value = null
  try {
    const ignoreSlot = ensureSlot(activeTaskId.value)
    const res = await sendMessage('loopIgnore', {
      conversationId: activeTaskId.value,
      runKey: ignoreSlot.runKey
    })
    if (res && res.success === false) {
      loopConfirm.value = prev
    }
  } catch (err) {
    console.error('忽略循环确认失败:', err)
    loopConfirm.value = prev
  }
}

// 处理发送消息
const handleSend = async (content) => {
  const sendSlot = ensureSlot(activeTaskId.value)
  messages.value = sendSlot.messages
  if (!content.trim() || sendSlot.isProcessing) return

  const drainBlocks = drainActive.value && drainRisk.value === 'low'

  if (chatFile.hasBusy.value || chatFile.hasError.value) {
    console.warn('[App] 附件未就绪，跳过发送')
    return
  }

  const raw = content.trim()

  // 保存输入内容（用于登录失败时恢复）
  pendingInput.value = raw
  panelHint.value = ''

  // 立即设置处理状态，确保按钮显示停止图标。计时从这一点起跳
  sendSlot.runKey = `run-${Date.now()}`
  sendSlot.startedAtMs = Date.now()
  markProcessing(sendSlot, true)
  stoppedLocally.value = false
  syncSlotFromView(sendSlot)
  ensureLiveTimerTick()
  console.log('[App] 开始发送消息，设置 isProcessing = true')

  const attachmentsSnap = snapshotAttachments(chatAttachmentItems.value)

  // 气泡仅原文 + 附件卡片；附加段只进 sendPayload
  const userMessage = {
    id: Date.now(),
    role: 'user',
    content: raw,
    timestamp: new Date(),
    attachments: attachmentsSnap.length ? attachmentsSnap : undefined
  }
  console.log('[App] 添加用户消息:', { id: userMessage.id, content: userMessage.content.substring(0, 20), messageCount: messages.value.length })
  messages.value.push(userMessage)
  pendingUserPin.value = true
  pinUserToTopToken.value++
  receivedBackendMessages.value.add(userMessage.id)
  console.log('[App] 用户消息已添加，当前消息数量:', messages.value.length)

  let apiContent = isDesktopHost
    ? appendToUserContent(raw, selectedOpenFiles.value)
    : raw
  apiContent = appendChatAttachmentsToUserContent(apiContent, chatAttachmentItems.value)
  const sendPayload = { content: apiContent, runKey: sendSlot.runKey }
  // 附件已写入气泡与请求体，输入区立刻清空，不等模型回完
  chatFile.reset()

  if (drainBlocks) {
    messages.value.push({
      id: Date.now() + 1,
      role: 'system',
      content: DRAIN_HINT,
      isHint: true,
      timestamp: new Date()
    })
    pendingSendPayload.value = sendPayload
    return
  }

  // 发送到 C# 后端
  try {
    const response = await sendMessage('sendMessage', sendPayload)

    // 检查响应
    if (!response || !response.success) {
      if (response && response.requiresLogin) {
        // 需要登录，处理登录流程
        handleLoginRequired(response.userInput || content.trim())
      } else {
        // 其他错误，但不移除消息（因为可能已经收到后端消息）
        console.error('发送消息失败:', response?.message || '未知错误')
        // 不设置 isProcessing = false，等待后端的 requestStateChanged 消息
        pendingInput.value = ''
      }
    } else {
      // 消息发送成功，清除输入框
      console.log('[App] 消息发送成功，清除输入框')
      clearInput()
      pendingInput.value = ''
    }
  } catch (error) {
    console.error('发送消息失败:', error)
    // 整轮对话常超过桥接 30s 超时；气泡已上屏，宿主仍在跑，不要撤消息、不要清 isProcessing
    const timedOut = String(error?.message || '').includes('超时')
    if (timedOut || receivedBackendMessages.value.has(userMessage.id)) {
      console.log('[App] 发送等待结束但本轮仍在进行，保留气泡:', userMessage.id, error?.message)
      pendingInput.value = ''
      return
    }
    const index = messages.value.findIndex(m => m.id === userMessage.id)
    if (index >= 0) {
      messages.value.splice(index, 1)
    }
    markProcessing(sendSlot, false)
    pendingInput.value = ''
  }
}

// 处理需要登录的情况
const handleLoginRequired = async (userInput) => {
  console.log('需要登录，处理登录流程')
  
  // 1. 移除最后一条用户消息
  const lastMessage = messages.value[messages.value.length - 1]
  if (lastMessage && lastMessage.role === 'user') {
    messages.value.pop()
  }
  
  // 2. 恢复输入框内容
  if (userInput) {
    restoreInputValue(userInput)
  }
  
  // 3. 打开登录窗口
  try {
    await sendMessage('openLoginWindow', {})
  } catch (error) {
    console.error('打开登录窗口失败:', error)
  }
  
  markProcessing(ensureSlot(activeTaskId.value), false)
  pendingInput.value = ''
}

const todoBarTodos = ref([])
const todoBarVersion = ref(null)
const todoBarVisible = ref(false)
const todoBarExpanded = ref(false)
let todoBarHideTimer = null
let todoBarLastRequestId = null
let todoBarPreviousSnapshot = null

function normalizeTodos(raw) {
  let list = raw
  if (!Array.isArray(list) && list && typeof list === 'object') {
    list = Object.keys(list)
      .filter((k) => /^\d+$/.test(k))
      .sort((a, b) => Number(a) - Number(b))
      .map((k) => list[k])
  }
  if (!Array.isArray(list)) return []
  return list.map((item) => ({
    id: String(item?.id ?? ''),
    content: String(item?.content ?? ''),
    status: String(item?.status ?? 'pending')
  }))
}

function clearTodoBarHideTimer() {
  if (todoBarHideTimer != null) {
    clearTimeout(todoBarHideTimer)
    todoBarHideTimer = null
  }
}

function resetTodoProgressBar() {
  clearTodoBarHideTimer()
  todoBarTodos.value = []
  todoBarVersion.value = null
  todoBarVisible.value = false
  todoBarExpanded.value = false
  todoBarLastRequestId = null
  todoBarPreviousSnapshot = null
}

function todosAreAllCompleted(todos) {
  return Array.isArray(todos) && todos.length > 0 && todos.every((t) => t.status === 'completed')
}

function canShowTodoBar(todos) {
  if (!Array.isArray(todos) || todos.length === 0) return false
  if (todosAreAllCompleted(todos)) return true
  if (todos.some((t) => t.status === 'in_progress')) return true
  if (todos.some((t) => t.status === 'pending')) return true
  return false
}

function applyTodoBarTodos(todos, version) {
  clearTodoBarHideTimer()
  todoBarTodos.value = todos
  if (version != null && version !== '') {
    const v = Number(version)
    if (!Number.isNaN(v)) todoBarVersion.value = v
  }

  if (!canShowTodoBar(todos)) {
    todoBarVisible.value = false
    todoBarExpanded.value = false
    return
  }

  todoBarVisible.value = true

  if (todosAreAllCompleted(todos)) {
    todoBarHideTimer = setTimeout(() => {
      todoBarHideTimer = null
      resetTodoProgressBar()
    }, 10000)
  }
}

async function handleTodoListUpdated(payload, bag) {
  const requestId = payload?.requestId || payload?.request_id
  const conversationId = payload?.conversationId || payload?.conversation_id || bag?.key
  if (!requestId) {
    console.warn('[App] todoListUpdated missing requestId')
    return
  }

  if (bag && !isViewing(bag)) {
    try {
      await sendMessage('todoListReply', { requestId, ok: true, conversationId })
    } catch (err) {
      console.error('[App] todoListReply (background) failed:', err)
    }
    return
  }

  const todos = normalizeTodos(payload?.todos)
  const versionRaw = payload?.version
  const version = versionRaw == null || versionRaw === '' ? null : Number(versionRaw)

  // 乱序：旧 version 仍 ack，但不回退 UI
  if (
    version != null &&
    !Number.isNaN(version) &&
    todoBarVersion.value != null &&
    version < todoBarVersion.value
  ) {
    try {
      await nextTick()
      await sendMessage('todoListReply', { requestId, ok: true, conversationId })
    } catch (err) {
      console.error('[App] todoListReply (stale) failed:', err)
      try {
        await sendMessage('todoListReply', {
          requestId,
          ok: false,
          conversationId,
          error: err?.message || 'todoListReply failed'
        })
      } catch (e2) {
        console.error('[App] todoListReply stale error ack failed:', e2)
      }
    }
    return
  }

  todoBarPreviousSnapshot = {
    todos: todoBarTodos.value.slice(),
    version: todoBarVersion.value,
    visible: todoBarVisible.value,
    expanded: todoBarExpanded.value
  }
  todoBarLastRequestId = requestId
  applyTodoBarTodos(todos, version)

  try {
    await nextTick()
    await sendMessage('todoListReply', { requestId, ok: true, conversationId })
  } catch (err) {
    console.error('[App] todoListReply failed:', err)
    if (todoBarLastRequestId === requestId && todoBarPreviousSnapshot) {
      const prev = todoBarPreviousSnapshot
      clearTodoBarHideTimer()
      todoBarTodos.value = prev.todos
      todoBarVersion.value = prev.version
      todoBarVisible.value = prev.visible
      todoBarExpanded.value = prev.expanded
      if (prev.visible && todosAreAllCompleted(prev.todos)) {
        todoBarHideTimer = setTimeout(() => {
          todoBarHideTimer = null
          resetTodoProgressBar()
        }, 10000)
      }
    }
    try {
      await sendMessage('todoListReply', {
        requestId,
        ok: false,
        conversationId,
        error: err?.message || 'todoListReply failed'
      })
    } catch (e2) {
      console.error('[App] todoListReply error ack failed:', e2)
    }
  }
}

function handleTodoListRevert(payload) {
  const requestId = payload?.requestId || payload?.request_id
  if (!requestId) return
  if (todoBarLastRequestId !== requestId) return
  if (!todoBarPreviousSnapshot) {
    resetTodoProgressBar()
    return
  }
  const prev = todoBarPreviousSnapshot
  clearTodoBarHideTimer()
  todoBarTodos.value = prev.todos
  todoBarVersion.value = prev.version
  todoBarVisible.value = prev.visible
  todoBarExpanded.value = prev.expanded
  todoBarLastRequestId = null
  todoBarPreviousSnapshot = null
  if (prev.visible && todosAreAllCompleted(prev.todos)) {
    todoBarHideTimer = setTimeout(() => {
      todoBarHideTimer = null
      resetTodoProgressBar()
    }, 10000)
  }
}

/** 侧栏历史 → Vue 消息；C# 已带 segments 时直接用，否则从扁平字段补 thinking */
function mergeToolOutputText (oldSegs, newSegs) {
  if (!newSegs || !newSegs.length) return newSegs
  const textMap = new Map()
  const doneSet = new Set()
  const progressMap = new Map()
  for (const s of oldSegs || []) {
    if (s && s.type === 'toolCall' && s.toolCallId) {
      if (s.outputText) textMap.set(s.toolCallId, s.outputText)
      if (s.outputDone) doneSet.add(s.toolCallId)
      if (s.progressTotal > 0) {
        progressMap.set(s.toolCallId, {
          progressCurrent: s.progressCurrent,
          progressTotal: s.progressTotal
        })
      }
    }
  }
  if (textMap.size === 0 && doneSet.size === 0 && progressMap.size === 0) return newSegs
  for (const s of newSegs) {
    if (s && s.type === 'toolCall' && s.toolCallId) {
      if (textMap.has(s.toolCallId) && !s.outputText) {
        s.outputText = textMap.get(s.toolCallId)
      }
      if (doneSet.has(s.toolCallId)) {
        s.outputDone = true
      }
      const progress = progressMap.get(s.toolCallId)
      if (progress && !s.progressTotal) {
        s.progressCurrent = progress.progressCurrent
        s.progressTotal = progress.progressTotal
      }
    }
  }
  return newSegs
}

/** 工具进度、输出不带会话号。按 toolCallId 找到那条会话的消息，找不到就写眼前这条。 */
function messagesForToolCall (toolCallId) {
  if (toolCallId) {
    for (const slot of Object.values(slots)) {
      for (const msg of slot.messages) {
        if (!msg.segments) continue
        if (msg.segments.some((s) => s && s.type === 'toolCall' && s.toolCallId === toolCallId)) {
          return slot.messages
        }
      }
    }
  }
  return messages.value
}

function normalizeHistoryMessage(m) {
  if (!m || typeof m !== 'object') {
    return {
      id: Date.now(),
      role: 'system',
      content: '',
      segments: [],
      timestamp: new Date(),
      isStreaming: false,
      fromHistory: true
    }
  }

  const id = Number(m.id) || Date.now()
  const timestamp = m.timestamp ? new Date(m.timestamp) : new Date()
  const role = m.role || 'system'
  let content = m.content || ''
  if (role === 'user') {
    content = stripVisionPersistNotes(
      stripSelectedOpenFilesAppendix(stripChatAttachmentsAppendix(content))
    )
  }

  if (Array.isArray(m.segments) && m.segments.length > 0) {
    const segments = m.segments.map((seg) => {
      if (role === 'user' && seg?.type === 'text' && typeof seg.content === 'string') {
        return {
          ...seg,
          content: stripVisionPersistNotes(
            stripSelectedOpenFilesAppendix(stripChatAttachmentsAppendix(seg.content))
          )
        }
      }
      return seg
    })
    return {
      id,
      role,
      content,
      attachments: normalizeHistoryAttachments(m.attachments),
      segments,
      timestamp,
      duration_ms: Number.isFinite(Number(m.duration_ms)) ? Number(m.duration_ms) : undefined,
      isStreaming: false,
      isHint: !!m.isHint,
      fromHistory: true,
      aborted: !!m.aborted
    }
  }

  const reasoning = m.reasoningContent || m.reasoning_content || m.reasoning || ''
  const segments = []
  if (reasoning && String(reasoning).length > 0) {
    segments.push({
      type: 'thinking',
      content: String(reasoning),
      isComplete: true
    })
  }
  if (content) {
    segments.push({ type: 'text', content })
  }

  return {
    id,
    role,
    content,
    attachments: normalizeHistoryAttachments(m.attachments),
    segments,
    timestamp,
    duration_ms: Number.isFinite(Number(m.duration_ms)) ? Number(m.duration_ms) : undefined,
    isStreaming: false,
    isHint: !!m.isHint,
    fromHistory: true,
    aborted: !!m.aborted
  }
}

function isEditableContextTarget (target) {
  const el = target && target.nodeType === 1 ? target : target?.parentElement
  if (!el || typeof el.closest !== 'function') return false
  return !!el.closest('input, textarea, [contenteditable="true"]')
}

/** WebView 默认右键菜单。输入框里留着，方便复制粘贴；其余地方关掉。 */
function onShellContextMenu (event) {
  if (isEditableContextTarget(event.target)) return
  event.preventDefault()
}

// 监听来自 C# 的消息
onMounted(() => {
  window.addEventListener('contextmenu', onShellContextMenu, true)
  window.addEventListener('mousedown', onHistoryOutsidePointerDown, true)
  window.addEventListener('keydown', onConvSearchKeyDown, true)
  bindView()
  loadEmptyState()
  if (isDesktopHost) {
    refreshTaskList()
    refreshOpenFiles()
  }

  onMessage((data) => {
    console.log('收到 C# 消息:', data)
    const routedTypes = ['userMessage','roundStart','roundRewind','systemMessage','requestStateChanged','turnTiming','loopConfirm','toolDrainChanged','orchestratorMaxRoundsReached','panelHint','clearMessages','conversationHistory','todoListUpdated','todoListRevert']
    const bag = routedTypes.includes(data.type) ? (resolveSlot(data.data || data) || (data.type === 'clearMessages' ? ensureSlot((data.data || data).conversationId || activeTaskId.value) : null)) : null
    if (routedTypes.includes(data.type) && !bag) return

    
    if (data.type === 'userMessage') {
      // 用户消息已确认（后端已收到消息）
      // 标记已收到后端消息，这样即使 sendMessage 超时也不会删除用户消息
      const messageData = data.data || data
      // 尝试从确认消息中获取用户消息ID，如果找不到，标记所有用户消息
      if (messageData && messageData.id) {
        receivedBackendMessages.value.add(Number(messageData.id))
      } else if (data.id) {
        receivedBackendMessages.value.add(Number(data.id))
      }
      const lastUserMessage = bag.messages.filter(m => m.role === 'user').pop()
      if (lastUserMessage) {
        receivedBackendMessages.value.add(lastUserMessage.id)
      }
      console.log('[App] 收到用户消息确认，已标记为收到后端消息:', Array.from(receivedBackendMessages.value))
      // 不清除输入框和isProcessing状态，等待后端的requestStateChanged消息来管理
      // 输入框会在发送成功时清除，isProcessing会在后端开始处理时设置为true
      if (isViewing(bag)) {
        clearInput()
        pendingInput.value = ''
      }
    } else if (data.type === 'roundStart' || data.type === 'roundRewind') {
      const payload = data.data || data
      const messageId = Number(payload.id) || 0
      if (messageId) {
        if (!bag.accumulators.has(messageId)) {
          bag.accumulators.set(messageId, new ToolCallAccumulator())
        }
        const acc = bag.accumulators.get(messageId)
        if (data.type === 'roundStart') acc.markRoundStart()
        else acc.rewindRound()
      }
    } else if (data.type === 'systemMessage') {
      // 系统消息（AI 回复）
      // 消息数据可能在 data.data 中（如果 C# 发送的是 { type: "systemMessage", data: {...} }）
      // 也可能直接在 data 中（如果 C# 发送的是 { type: "systemMessage", content: ... }）
      const messageData = data.data || data

      // 确保 messageId 是数字类型（C# 发送的是 long，需要转换为 number）
      const messageId = Number(messageData.id) || Date.now()
      const messageContent = messageData.content || ''
      const reasoningContent = messageData.reasoningContent || messageData.reasoning_content || ''
      const isStreaming = messageData.isStreaming || false
      const isUpdate = messageData.isUpdate !== undefined ? messageData.isUpdate : (data.isUpdate !== undefined ? data.isUpdate : false)
      const toolCallsDelta = messageData.toolCallsDelta
      const finishReason = messageData.finishReason || messageData.finish_reason || null

      if (!bag.accumulators.has(messageId)) {
        bag.accumulators.set(messageId, new ToolCallAccumulator())
      }
      const acc = bag.accumulators.get(messageId)
      // thinking 按到达顺序插入时间线（多轮工具时落在当轮，不永久置顶）
      if (reasoningContent) {
        acc.feedReasoningFromCumulative(String(reasoningContent), messageContent)
      }
      if (toolCallsDelta && toolCallsDelta.length) {
        acc.feedDeltaToolCalls(toolCallsDelta)
      }
      if (finishReason) {
        if (finishReason === 'tool_calls' || finishReason === 'function_call') {
          acc.feedFinishReason(finishReason, messageContent)
        } else {
          acc.feedFinishReason(finishReason)
        }
      }
      if (!isStreaming) {
        acc.markStreamComplete()
      }

      // 标记已收到后端消息（系统消息说明后端已经处理了用户消息）
      // 找到最后一条用户消息并标记
      const lastUserMessage = bag.messages.filter(m => m.role === 'user').pop()
      if (lastUserMessage) {
        receivedBackendMessages.value.add(lastUserMessage.id)
        console.log('[App] 收到系统消息，标记用户消息已收到后端响应:', lastUserMessage.id)
      }
      
      console.log('[App] 处理系统消息:', { 
        messageId, 
        messageContent: messageContent ? messageContent.substring(0, 20) : '(空)', 
        contentLength: messageContent ? messageContent.length : 0,
        isStreaming, 
        isUpdate
      })
      
      // 查找现有消息（确保ID类型一致，且角色是system）
      console.log('[App] 查找系统消息，ID:', messageId, '当前消息列表:', bag.messages.map(m => ({ id: m.id, role: m.role, content: m.content?.substring(0, 20) })))
      const index = bag.messages.findIndex(m => Number(m.id) === messageId && m.role === 'system')
      const segments = mergeToolOutputText(
        index >= 0 ? bag.messages[index].segments : null,
        acc.buildSegments(messageContent)
      )
      
      if (index >= 0) {
        // 更新现有消息（流式更新）
        console.log('[App] 更新现有消息，索引:', index, '消息ID:', messageId, '角色:', bag.messages[index].role)
        // 只有当新内容不为空，或者现有内容为空时才更新（避免空内容覆盖非空内容）
        if (messageContent || segments.length > 0 || !bag.messages[index].content) {
          bag.messages[index].content = messageContent
          bag.messages[index].segments = segments
          bag.messages[index].isStreaming = isStreaming
          bag.messages[index].timestamp = new Date(messageData.timestamp || data.timestamp || Date.now())
          console.log('[App] 消息已更新，segments:', segments.length, 'content长度:', messageContent.length)
        }
      } else {
        // 空正文也要占位：调工具时首包常为空，丢掉则后续增量对不上，切会话才能从库里看到
        console.log('[App] 创建新消息，内容长度:', messageContent.length)
        const newMessage = {
          id: messageId,
          role: 'system',
          content: messageContent,
          segments,
          timestamp: new Date(messageData.timestamp || data.timestamp || Date.now()),
          isStreaming: isStreaming,
          isHint: !!messageData.isHint
        }
        bag.messages.push(newMessage)
        console.log('[App] 消息已添加，当前消息数量:', bag.messages.length, '添加后消息列表:', bag.messages.map(m => ({ id: m.id, role: m.role, content: m.content?.substring(0, 20) })))
      }
      
      // 定期检查消息列表，确保用户消息没有被意外删除
      console.log('[App] 当前所有消息:', bag.messages.map(m => ({ id: m.id, role: m.role, contentLength: m.content?.length || 0 })))

      // 注意：isProcessing状态由requestStateChanged消息控制，不在此处设置
    } else if (data.type === 'requiresLogin') {
      // 认证过期，需要登录
      handleLoginRequired(data.userInput || pendingInput.value)
    } else if (data.type === 'turnTiming') {
      const payload = data.data || data
      const durationMs = Number(payload.duration_ms)
      if (!Number.isFinite(durationMs) || durationMs < 0) {
        return
      }
      const shown = messages.value
      messages.value = bag.messages
      applyTurnTiming(durationMs)
      if (!isViewing(bag)) messages.value = shown
    } else if (data.type === 'loopConfirm') {
      const payload = data.data || data
      const repeats = Number(payload.repeats)
      bag.loopConfirm = {
        repeats: Number.isFinite(repeats) ? repeats : 0,
        steps: Array.isArray(payload.steps) ? payload.steps : []
      }
      if (isViewing(bag)) loopConfirm.value = bag.loopConfirm
    } else if (data.type === 'requestStateChanged') {
      // 请求状态变化（开始/停止处理）
      const stateData = data.data || data
      const newState = stateData.isProcessing !== undefined ? stateData.isProcessing : (data.isProcessing !== undefined ? data.isProcessing : false)
      console.log('[App] 收到requestStateChanged消息，准备改变状态:', {
        旧状态: isProcessing.value,
        新状态: newState,
        stateData,
        data
      })
      if (bag.stoppedLocally && newState) {
        return
      }
      if (bag.drainActive && bag.drainRisk === 'high' && !newState) {
        return
      }
      if (newState) {
        bag.stoppedLocally = false
      }
      if (bag.pendingSendPayload && !newState) {
        return
      }
      markProcessing(bag, newState)
      console.log('[App] 状态已改变，当前isProcessing:', bag.isProcessing)
    } else if (data.type === 'toolDrainChanged') {
      const payload = data.data || data
      const endedHigh = !payload.active && (payload.risk === 'high' || bag.drainRisk === 'high')
      bag.drainActive = !!payload.active
      bag.drainRisk = payload.risk || 'none'
      if (isViewing(bag)) {
        drainActive.value = bag.drainActive
        drainRisk.value = bag.drainRisk
      }
      if (endedHigh) {
        markProcessing(bag, false)
      }
      if (!payload.active && pendingSendPayload.value) {
        const queued = pendingSendPayload.value
        pendingSendPayload.value = null
        removeDrainHint()
        markProcessing(bag, true)
        bag.stoppedLocally = false
        sendMessage('sendMessage', queued).catch((err) => {
          console.error('排队发送失败:', err)
          markProcessing(bag, false)
        })
      }
    } else if (data.type === 'orchestratorMaxRoundsReached') {
      const payload = data.data || data
      const maxRounds = payload.maxRounds
      bag.panelHint = typeof maxRounds === 'number' && maxRounds > 0
        ? `本轮工具调用已达上限（${maxRounds} 轮），可发送新消息继续`
        : '本轮工具调用已达上限，可发送新消息继续'
      if (isViewing(bag)) panelHint.value = bag.panelHint
    } else if (data.type === 'panelHint') {
      const payload = data.data || data
      bag.panelHint = payload.message || ''
      if (isViewing(bag)) panelHint.value = bag.panelHint
    } else if (data.type === 'clearMessages') {
      console.log('[App] 清空消息列表')
      const payload = data.data || data
      let target = bag
      if (isDraftConversationId(payload.conversationId) && payload.conversationId != null && payload.conversationId !== '') {
        const draft = slots[DRAFT_TASK_ID]
        if (draft && draft.isProcessing) {
          const holdKey = draft.runKey ? `run:${draft.runKey}` : `hold:${Date.now()}`
          delete slots[DRAFT_TASK_ID]
          draft.key = holdKey
          slots[holdKey] = draft
        }
        target = ensureSlot(DRAFT_TASK_ID)
        target.isProcessing = false
        target.startedAtMs = null
        target.loopConfirm = null
        target.stoppedLocally = false
        target.pendingSendPayload = null
        target.drainActive = false
        target.drainRisk = 'none'
        target.runKey = null
        activeTaskId.value = DRAFT_TASK_ID
      }
      target.messages.splice(0, target.messages.length)
      target.panelHint = ''
      target.accumulators.clear()
      if (isViewing(target) || target.key === DRAFT_TASK_ID && activeTaskId.value === DRAFT_TASK_ID) {
        bindView()
      }
      // 待发送附件与打开文件芯片一样：切会话 / 新建不清除，只在发送后 reset
      resetTodoProgressBar()
      loadEmptyState()
      if (pendingRestoreDraftInput != null) {
        const text = pendingRestoreDraftInput
        pendingRestoreDraftInput = null
        clearStashedDraftInput()
        nextTick(() => restoreInputBox(text))
      }
    } else if (data.type === 'todoListUpdated') {
      handleTodoListUpdated(data.data || data, bag)
    } else if (data.type === 'openFilesUpdated') {
      const payload = data.data || data
      const items = payload?.items
      if (Array.isArray(items)) {
        openFiles.value = items
      }
    } else if (data.type === 'todoListRevert') {
      handleTodoListRevert(data.data || data)
    } else if (data.type === 'conversationHistory') {
      // 加载对话历史（C# 载荷在 data.data.messages）
      const payload = data.data || data
      const raw = payload.messages || []
      if (bag.isProcessing) {
        if (payload.conversationId && payload.conversationId !== '-1' && isViewing(bag)) {
          activeTaskId.value = payload.conversationId
        }
        return
      }
      bag.accumulators.clear()
      bag.panelHint = ''
      panelHint.value = isViewing(bag) ? '' : panelHint.value
      resetTodoProgressBar()
      const history = raw.map((m) => normalizeHistoryMessage(m))
      bag.messages.splice(0, bag.messages.length, ...history)
      bag.finishedUnseen = false
      if (isViewing(bag)) messages.value = bag.messages
      if (
        liveTimer.value
        && payload.conversationId
        && sameConversation(liveTimer.value.conversationId, payload.conversationId)
        && !isProcessing.value
      ) {
        clearLiveTimer()
      }
      if (payload.conversationId && payload.conversationId !== '-1') {
        activeTaskId.value = payload.conversationId
        // 保留 draftSlotVisible：从新对话点进历史后，列表顶仍显示「新对话」
      }
      if (!bag.messages.length) {
        loadEmptyState()
      } else {
        pendingUserPin.value = false
        pinToLatestToken.value++
      }
    } else if (data.type === 'conversationIdChanged') {
      const payload = data.data || data
      if (payload?.conversationId && payload.conversationId !== '-1') {
        const nextKey = String(payload.conversationId)
        const slot = findSlotByRunKey(payload.runKey)
          || (isDraftConversationId(payload.previousId) ? slots[DRAFT_TASK_ID] : null)
        const viewing = !!(slot && isViewing(slot))
        if (slot && slot.key !== nextKey) {
          delete slots[slot.key]
          slot.key = nextKey
          slots[nextKey] = slot
        }
        if (viewing) {
          rekeyLiveTimer(payload.conversationId)
          activeTaskId.value = payload.conversationId
        }
        // 仅在未挂「新对话」入口时清理（例如当前草稿首次落成正式会话）
        if (!draftSlotVisible.value) {
          clearStashedDraftInput()
        }
        if (isDesktopHost) refreshTaskList()
      }
    } else if (data.type === 'conversationTitleUpdated') {
      const payload = data.data || data
      const id = payload?.conversationId ?? payload?.conversation_id
      const title = payload?.title
      if (id != null && title) {
        const item = taskList.value.find((t) => String(t.id) === String(id))
        if (item) {
          item.title = title
        } else if (isDesktopHost) {
          refreshTaskList()
        }
      }
    } else if (data.type === 'hostChatDragHint') {
      const payload = data.data || data
      if (!payload || payload.active !== true) {
        chatDragDepth = 0
        chatDragOver.value = false
      } else {
        const scale = window.devicePixelRatio || 1
        const x = Number(payload.x || 0) / scale
        const y = Number(payload.y || 0) / scale
        const el = document.querySelector('.chat-container')
        const rect = el ? el.getBoundingClientRect() : null
        chatDragOver.value = !!(rect && x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom)
      }
    } else if (data.type === 'hostChatLocalPath') {
      const payload = data.data || data
      const fileName = payload.fileName || payload.file_name || ''
      const localPath = payload.localPath || payload.local_path || ''
      logHostDebug(`宿主本机路径 name=${fileName} localPath=${localPath || '(空)'}`)
      chatFile.applyLocalPathByName(fileName, localPath)
    } else if (data.type === 'hostChatDocumentUploaded') {
      // WebView2 宿主拦截拖放后已 multipart 上传，前端从 process 继续（重复命中则跳过 process，仅 by-document）
      const payload = data.data || data
      const uuid = payload.storageDocUuid || payload.storage_doc_uuid
      const fileName = payload.fileName || payload.file_name
      const fileSize = typeof payload.fileSize === 'number' ? payload.fileSize : payload.file_size
      const skipProcess = payload.skipProcess === true || payload.skip_process === true
      const localPath = payload.localPath || payload.local_path || ''
      logHostDebug(`宿主上传回传 name=${fileName || ''} localPath=${localPath || '(空)'} uuid=${uuid || ''}`)
      if (uuid) {
        chatFile.startFromHostUploadedDocument(uuid, fileName, fileSize, skipProcess, localPath).then((result) => {
          if (result === 'limit') showAttachLimitHint()
        })
      }
    } else if (data.type === 'hostFileDropError') {
      const payload = data.data || data
      const msg = payload.message || '拖放上传失败'
      console.warn('[App] hostFileDropError:', msg)
      panelHint.value = msg
      setTimeout(() => {
        if (panelHint.value === msg) panelHint.value = ''
      }, 2000)
    } else if (data.type === 'toolOutput') {
      const payload = data.data || data
      const toolCallId = payload.tool_call_id || payload.toolCallId
      const text = payload.text
      if (toolCallId && text) {
        for (const msg of messagesForToolCall(toolCallId)) {
          if (!msg.segments) continue
          const seg = msg.segments.find(
            (s) => s && s.type === 'toolCall' && s.toolCallId === toolCallId
          )
          if (seg) {
            seg.outputText = (seg.outputText || '') + text
            break
          }
        }
      }
    } else if (data.type === 'toolOutputDone') {
      const payload = data.data || data
      const toolCallId = payload.tool_call_id || payload.toolCallId
      if (toolCallId) {
        for (const msg of messagesForToolCall(toolCallId)) {
          if (!msg.segments) continue
          const seg = msg.segments.find(
            (s) => s && s.type === 'toolCall' && s.toolCallId === toolCallId
          )
          if (seg) {
            seg.outputDone = true
            break
          }
        }
      }
    } else if (data.type === 'toolProgress') {
      const payload = data.data || data
      const toolCallId = payload.tool_call_id || payload.toolCallId
      const current = Number(payload.current)
      const total = Number(payload.total)
      if (toolCallId && total > 1) {
        for (const msg of messagesForToolCall(toolCallId)) {
          if (!msg.segments) continue
          const seg = msg.segments.find(
            (s) => s && s.type === 'toolCall' && s.toolCallId === toolCallId
          )
          if (seg) {
            seg.progressCurrent = current
            seg.progressTotal = total
            break
          }
        }
      }
    } else if (data.type === 'clientToolResult') {
      const payload = data.data || data
      const toolCallId = payload.tool_call_id || payload.toolCallId
      if (toolCallId) {
        for (const msg of messagesForToolCall(toolCallId)) {
          if (!msg.segments) continue
          const seg = msg.segments.find(
            (s) => s && s.type === 'toolCall' && s.toolCallId === toolCallId
          )
          if (seg) {
            seg.result = {
              success: payload.success,
              error: payload.error,
              data: payload.data || {}
            }
            break
          }
        }
      }
    } else if (data.type === 'layoutModeChanged') {
      const payload = data.data || data
      const mode = payload?.mode
      if (isDesktopHost) applyLayoutMode(mode)
    } else if (data.type === 'authChanged') {
      if (isDesktopHost) {
        clearApiConfigCache()
        draftSlotVisible.value = false
        clearAllDraftInput()
        refreshTaskList()
      }
    }
  })
})

onUnmounted(() => {
  window.removeEventListener('contextmenu', onShellContextMenu, true)
  window.removeEventListener('mousedown', onHistoryOutsidePointerDown, true)
  window.removeEventListener('keydown', onConvSearchKeyDown, true)
  hideConvSearchMiss()
  clearTodoBarHideTimer()
  clearLiveTimer()
})

// 恢复输入框内容（通过事件传递给 ChatInput）
const restoreInputValue = (value) => {
  // 触发自定义事件，让 ChatInput 组件恢复输入值
  const event = new CustomEvent('restoreInput', { detail: { value } })
  window.dispatchEvent(event)
}
</script>

<style scoped>
.app-shell {
  display: flex;
  height: 100%;
  max-height: 100%;
  width: 100%;
  overflow: hidden;
  overflow-anchor: none;
  background-color: #f7f7f5;
  box-sizing: border-box;
}

/* WorkBuddy：顶栏/侧栏同色一体框；主区圆角浮层与空态同色灰底（有消息后也不变白） */
.app-shell.host-desktop {
  background: #f0f0f0;
  padding: 0 10px 10px 0;
}

.app-shell.host-desktop :deep(.task-sidebar) {
  background: #f0f0f0;
  border-right: none;
  /* 侧栏贴底，主区单独留底边距；底栏不再额外垫高 */
  margin-bottom: -10px;
  padding-bottom: 4px;
}

.chat-container {
  position: relative;
  display: flex;
  flex-direction: column;
  height: 100%;
  max-height: 100%;
  width: 100%;
  min-width: 0;
  min-height: 0;
  flex: 1;
  overflow: hidden;
  overflow-anchor: none;
  background-color: #f7f7f5;
}

.app-shell.host-desktop .chat-container {
  height: auto;
  align-self: stretch;
  min-height: 0;
  background: #f7f7f5;
  border-radius: 14px;
  overflow: hidden;
}

.chat-title-bar {
  flex-shrink: 0;
  box-sizing: border-box;
  width: 100%;
  padding: 14px 20px 6px;
  background: #f7f7f5;
  display: flex;
  align-items: center;
  gap: 12px;
}

.chat-title-bar :deep(.conv-title) {
  min-width: 0;
  flex: 1 1 auto;
}

.chat-title-bar :deep(.conv-title.is-editing) {
  flex: 0 0 25%;
  width: 25%;
  min-width: 160px;
}

.conv-search-miss {
  position: absolute;
  z-index: 20;
  top: 52px;
  left: 50%;
  transform: translateX(-50%);
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 8px 14px;
  border-radius: 10px;
  background: #fff;
  box-shadow: 0 6px 20px rgba(0, 0, 0, 0.12);
  font-size: 13px;
  color: #1f1e1c;
  white-space: nowrap;
}

.conv-search-miss-icon {
  width: 16px;
  height: 16px;
  border-radius: 50%;
  background: #3b82f6;
  color: #fff;
  font-size: 11px;
  font-weight: 700;
  line-height: 16px;
  text-align: center;
  flex-shrink: 0;
}


/* 缩小版：聊天区铺满标题栏下方（无工作台留白与圆角） */
.app-shell.host-desktop.layout-compact {
  padding: 0;
  background: #f7f7f5;
}

.app-shell.host-desktop.layout-compact .chat-container {
  border-radius: 0;
  background: #f7f7f5;
}

.compact-chrome {
  position: relative;
  flex-shrink: 0;
}

.app-shell.host-desktop :deep(.chat-messages),
.app-shell.host-desktop :deep(.chat-header),
.app-shell.host-desktop :deep(.todo-progress-card),
.app-shell.host-desktop :deep(.todo-progress-list) {
  background-color: #f7f7f5;
}

/* 输入区外层与聊天面板同色，仅内层圆角输入框为白 */
.app-shell.host-desktop :deep(.chat-input-container) {
  background-color: #f7f7f5;
}

/* 完整版：消息 / 空态 / 输入框居中收窄，对齐元宝阅读栏 */
.app-shell.host-desktop:not(.layout-compact) {
  --chat-col-max: 800px;
  --chat-col-gutter: 40px;
}

.app-shell.host-desktop:not(.layout-compact) :deep(.chat-messages) {
  padding-left: var(--chat-col-gutter);
  padding-right: var(--chat-col-gutter);
}

.app-shell.host-desktop:not(.layout-compact) :deep(.chat-turn-user) {
  margin-left: 0;
  margin-right: 0;
  padding-left: 0;
  padding-right: 0;
}

.app-shell.host-desktop:not(.layout-compact) :deep(.chat-input-container--desktop) {
  padding-left: var(--chat-col-gutter);
  padding-right: var(--chat-col-gutter);
}

.app-shell.host-desktop:not(.layout-compact) :deep(.todo-progress-anchor) {
  padding-left: var(--chat-col-gutter);
  padding-right: var(--chat-col-gutter);
}

.app-shell.host-desktop:not(.layout-compact) .panel-hint {
  padding-left: var(--chat-col-gutter);
  padding-right: var(--chat-col-gutter);
}

.app-shell.host-desktop:not(.layout-compact) :deep(.chat-main-column),
.app-shell.host-desktop:not(.layout-compact) :deep(.todo-progress-card) {
  max-width: var(--chat-col-max);
}

/* 空状态与有消息时同灰底；仅推荐气泡为白（桌面端） */
.app-shell.host-desktop :deep(.chat-empty-state) {
  background-color: #f7f7f5;
  /* 缩小版：与 .chat-input-container--desktop 左右 10px 对齐 */
  padding-left: 10px;
  padding-right: 10px;
}

.app-shell.host-desktop:not(.layout-compact) :deep(.chat-empty-state) {
  padding-left: var(--chat-col-gutter);
  padding-right: var(--chat-col-gutter);
}

.app-shell.host-desktop :deep(.chat-empty-state .recommendations) {
  margin-bottom: 4px;
  width: 100%;
  box-sizing: border-box;
}

.app-shell.host-desktop :deep(.chat-empty-state .rec-item) {
  appearance: none;
  -webkit-appearance: none;
  background-color: #ffffff !important;
  background: #ffffff !important;
  border-color: #e8e8e8;
}

.app-shell.host-desktop :deep(.chat-empty-state .rec-item:hover:not(:disabled)) {
  background-color: #ffffff !important;
  background: #ffffff !important;
  border-color: #d9d9d9;
}

.panel-hint {
  flex-shrink: 0;
  padding: 10px 16px 12px;
  margin-bottom: 4px;
  font-size: 12px;
  line-height: 1.5;
  color: #999;
  text-align: center;
}

.chat-drop-hint {
  position: absolute;
  inset: 12px;
  z-index: 20;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 14px;
  text-align: center;
  font-size: 14px;
  color: #333;
  background: rgba(255, 255, 255, 0.92);
  border: 2px dashed #1890ff;
  border-radius: 10px;
  pointer-events: none;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
}
</style>

<!-- 全局隐藏滚动条（仍可滚轮/触控滚动）；不用 scoped，避免 WebView2 伪元素匹配失败 -->
<style>
html,
body,
#app {
  height: 100%;
  max-height: 100%;
  margin: 0;
  overflow: hidden;
  overflow-anchor: none;
  overscroll-behavior: none;
}

.app-shell.host-desktop,
.app-shell.host-desktop * {
  scrollbar-width: none;
  -ms-overflow-style: none;
}

.app-shell.host-desktop *:not(.md-table-wrap)::-webkit-scrollbar {
  display: none !important;
  width: 0 !important;
  height: 0 !important;
  background: transparent !important;
}

/* 宽表格用标准细滚动条。不要再写 ::-webkit-scrollbar，否则 WebView2 会画回带左右箭头的系统条。 */
.app-shell.host-desktop .md-table-wrap {
  scrollbar-width: thin;
  scrollbar-color: #c4c4c4 transparent;
  -ms-overflow-style: auto;
}
</style>

