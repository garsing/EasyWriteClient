<template>
  <aside class="task-sidebar" :class="{ collapsed: collapsed }">
    <div class="sidebar-top">
      <div v-if="!collapsed" class="brand">易写</div>
      <button
        type="button"
        class="icon-btn sidebar-toggle-btn"
        :title="collapsed ? '展开侧栏' : '收起侧栏'"
        :aria-label="collapsed ? '展开侧栏' : '收起侧栏'"
        @click="$emit('toggle')"
      >
        <img
          :src="sidebarToggleIcon"
          alt=""
          class="sidebar-toggle-icon"
          :class="{ collapsed: collapsed }"
          aria-hidden="true"
        />
      </button>
    </div>

    <!-- 上部：新建任务、知识库；图标与插件 ChatHeader 同一套 -->
    <button
      v-if="!collapsed"
      type="button"
      class="new-task-btn"
      @click="$emit('new-task')"
    >
      <img :src="addIcon" alt="" class="new-task-icon-img" aria-hidden="true" />
      新建任务
    </button>
    <button
      v-if="!collapsed"
      type="button"
      class="new-task-btn"
      @click="handleOpenKnowledgeBase"
    >
      <img :src="knowledgeBaseIcon" alt="" class="new-task-icon-img" aria-hidden="true" />
      知识库
    </button>
    <button
      v-if="collapsed"
      type="button"
      class="icon-btn new-task-icon"
      title="新建任务"
      aria-label="新建任务"
      @click="$emit('new-task')"
    >
      <img :src="addIcon" alt="新建任务" class="new-task-icon-img" />
    </button>
    <button
      v-if="collapsed"
      type="button"
      class="icon-btn new-task-icon"
      title="知识库"
      aria-label="知识库"
      @click="handleOpenKnowledgeBase"
    >
      <img :src="knowledgeBaseIcon" alt="知识库" class="new-task-icon-img" />
    </button>

    <!-- 新建任务与历史任务之间：打开文件（只读列表） -->
    <div v-if="!collapsed" class="open-files-section">
      <div class="section-header">
        <button
          type="button"
          class="section-header-toggle"
          :aria-expanded="openFilesExpanded"
          :title="openFilesExpanded ? '收起打开文件' : '展开打开文件'"
          @click="openFilesExpanded = !openFilesExpanded"
        >
          <span class="section-title">打开文件（{{ openFilesCount }}）</span>
        </button>
        <button
          type="button"
          class="open-files-refresh"
          title="重新检测已打开的文件"
          aria-label="刷新打开文件"
          :disabled="refreshingOpenFiles"
          @click="handleRefreshOpenFiles"
        >
          <img :src="refreshIcon" alt="" class="open-files-refresh-icon" aria-hidden="true" />
        </button>
        <button
          type="button"
          class="section-chevron-btn"
          :aria-expanded="openFilesExpanded"
          :aria-label="openFilesExpanded ? '收起打开文件' : '展开打开文件'"
          @click="openFilesExpanded = !openFilesExpanded"
        >
          <span class="section-chevron" :class="{ open: openFilesExpanded }" aria-hidden="true">›</span>
        </button>
      </div>

      <div class="open-files-list-clip" :class="{ open: openFilesExpanded }">
        <div class="open-files-list-clip-inner">
          <div class="open-files-list">
            <div
              v-for="group in openFileGroups"
              :key="group.key"
              class="open-file-group"
            >
              <div class="open-file-group-header-row">
                <button
                  type="button"
                  class="open-file-group-header"
                  :aria-expanded="isAppGroupExpanded(group.key)"
                  @click="toggleAppGroup(group.key)"
                >
                  <span
                    class="open-file-group-chevron"
                    :class="{ open: isAppGroupExpanded(group.key) }"
                    aria-hidden="true"
                  >›</span>
                  <img
                    :src="group.icon"
                    alt=""
                    class="open-file-app-icon"
                    aria-hidden="true"
                  />
                  <span class="open-file-group-label">{{ group.label }}</span>
                  <span class="open-file-group-count">{{ group.items.length }}</span>
                </button>
                <button
                  type="button"
                  class="open-file-group-add"
                  :aria-label="'新建' + group.label"
                  title="新建"
                  @click.stop="onCreatePlusClick($event, group)"
                >+</button>
              </div>
              <div
                v-show="isAppGroupExpanded(group.key)"
                class="open-file-group-children"
              >
                <div
                  v-for="item in group.items"
                  :key="item.id || item.displayName"
                  class="open-file-item open-file-child"
                  :class="{ selected: isOpenFileSelected(item) }"
                  @click="onOpenFileClick(item)"
                  @mouseenter="showHoverTip($event, openFileTooltip(item))"
                  @mouseleave="hideHoverTip"
                  @contextmenu.prevent="openFileContextMenu($event, item)"
                >
                  <img
                    :src="resolveOpenFileTypeIcon(item)"
                    alt=""
                    class="open-file-app-icon"
                    aria-hidden="true"
                  />
                  <span class="open-file-name">{{ item.displayName || '未命名文档' }}</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!--
      任务区整体高度固定；展开/折叠只改内部列表，标题栏纵向位置不变
    -->
    <div v-if="!collapsed" class="tasks-section">
      <button
        type="button"
        class="section-header"
        :aria-expanded="tasksExpanded"
        :title="tasksExpanded ? '收起历史任务' : '展开历史任务'"
        @click="tasksExpanded = !tasksExpanded"
      >
        <span class="section-title">任务</span>
        <span class="section-chevron" :class="{ open: tasksExpanded }" aria-hidden="true">›</span>
      </button>

      <div class="task-list-clip" :class="{ open: tasksExpanded }">
        <div class="task-list-clip-inner">
          <div class="task-list" @scroll.passive="onTaskListScroll">
            <div v-if="loading && !tasks.length" class="hint">加载中…</div>
            <div v-else-if="!isLoggedIn" class="hint empty">暂无对话</div>
            <div v-else-if="error && !tasks.length" class="hint error">{{ error }}</div>
            <div v-else-if="!tasks.length" class="hint empty">暂无对话</div>
            <div
              v-for="item in visibleTasks"
              :key="item.id"
              class="task-item"
              :class="{ active: String(item.id) === String(activeId), draft: !!item.isDraft, editing: isEditingTask(item) }"
              role="button"
              :tabindex="isEditingTask(item) ? -1 : 0"
              @mouseenter="showHoverTip($event, taskTooltip(item))"
              @mouseleave="hideHoverTip"
              @click="onTaskItemClick(item)"
              @keydown.enter.prevent="onTaskItemClick(item)"
              @contextmenu.prevent="openTaskContextMenu($event, item)"
            >
              <input
                v-if="isEditingTask(item)"
                v-model="editingTitle"
                class="task-title-input"
                type="text"
                :aria-label="'重命名 ' + (item.title || '未命名任务')"
                @click.stop
                @mousedown.stop
                @keydown.enter.stop.prevent="commitTaskRename"
                @keydown.esc.stop.prevent="commitTaskRename"
                @blur="commitTaskRename"
                @contextmenu.prevent
              />
              <span v-else class="task-title">{{ item.title || '未命名任务' }}</span>
              <img v-if="runMark(item) === 'running'" class="run-mark run-mark--spin" :src="loadingIcon" alt="正在跑" />
              <span v-else-if="runMark(item) === 'done'" class="run-mark run-mark--dot" aria-label="已跑完" />
              <span v-if="!item.isDraft" class="task-time">{{ formatRelativeTime(item.last_message_at || item.updated_at) }}</span>
            </div>
            <div v-if="loadingMore" class="hint">加载更多…</div>
          </div>
        </div>
      </div>
    </div>

    <!-- 底栏整条可点 → 设置（与插件 ChatHeader 同一入口） -->
    <button
      type="button"
      class="sidebar-footer"
      :class="{ collapsed: collapsed }"
      :title="footerTitle"
      :aria-label="footerTitle"
      @click="handleOpenSettings"
    >
      <img :src="userIcon" alt="" class="user-avatar-img" />
      <span v-if="!collapsed" class="user-name">{{ displayUsername }}</span>
    </button>

    <!-- 浮动完整内容提示（避开列表 overflow 裁切；WebView2 下比原生 title 可靠） -->
    <div
      v-if="hoverTip.visible && hoverTip.text"
      class="sidebar-hover-tip"
      :style="{
        top: hoverTip.top + 'px',
        left: hoverTip.left + 'px',
        maxWidth: hoverTip.maxWidth + 'px'
      }"
    >{{ hoverTip.text }}</div>

    <div
      v-if="taskMenu.visible"
      class="open-file-ctx-menu task-rename-menu"
      :style="{ top: taskMenu.top + 'px', left: taskMenu.left + 'px' }"
      @mousedown.stop
    >
      <button type="button" class="open-file-ctx-item task-rename-item" @click="startTaskRename">
        <img :src="renameMenuIcon" alt="" class="task-rename-icon" aria-hidden="true" />
        重命名
      </button>
      <button type="button" class="open-file-ctx-item task-rename-item" @click="copyConversationId">
        <img :src="copySessionIdIcon" alt="" class="task-rename-icon" aria-hidden="true" />
        复制会话ID
      </button>
      <div class="task-rename-sep" aria-hidden="true"></div>
      <button type="button" class="open-file-ctx-item task-rename-item task-delete-item" @click="openTaskDeleteConfirm">
        <span
          class="task-delete-icon"
          :style="deleteIconMaskStyle"
          aria-hidden="true"
        ></span>
        删除
      </button>
    </div>

    <div
      v-if="deleteConfirm.visible"
      class="task-delete-confirm"
      :class="deleteConfirm.side"
      :style="{ top: deleteConfirm.top + 'px', left: deleteConfirm.left + 'px' }"
      @mousedown.stop
    >
      <div class="task-delete-title">删除任务?</div>
      <p class="task-delete-desc">删除后，这些任务将从你的所有设备中移除，且无法恢复。</p>
      <div class="task-delete-actions">
        <button type="button" class="task-delete-cancel" @click="closeDeleteConfirm">取消</button>
        <button type="button" class="task-delete-ok" @click="confirmTaskDelete">确认</button>
      </div>
    </div>

    <!-- 打开文件右键菜单：文档可「打开文件夹」；均可「复制名称」 -->
    <div
      v-if="ctxMenu.visible"
      class="open-file-ctx-menu"
      :style="{ top: ctxMenu.top + 'px', left: ctxMenu.left + 'px' }"
      @mousedown.stop
    >
      <button
        v-if="ctxMenu.canOpenFolder"
        type="button"
        class="open-file-ctx-item"
        :disabled="!ctxMenu.hasPath"
        @click="handleOpenContainingFolder"
      >
        打开文件夹
      </button>
      <button
        type="button"
        class="open-file-ctx-item"
        @click="handleCopyOpenFileName"
      >
        复制名称
      </button>
      <button
        v-if="ctxMenu.showHistory"
        type="button"
        class="open-file-ctx-item"
        @click="handleToggleHistory"
      >
        历史记录
      </button>
    </div>

    <div
      v-if="historyMenu.visible"
      class="open-file-ctx-menu open-file-history-menu"
      :style="{ top: historyMenu.top + 'px', left: historyMenu.left + 'px' }"
      @mousedown.stop
    >
      <div v-if="!historyMenu.items.length" class="open-file-history-empty">无智能体操作历史记录</div>
      <button
        v-for="row in historyMenu.items"
        :key="row.timestamp"
        type="button"
        class="open-file-ctx-item open-file-history-row"
        @click="handleRestoreHistory(row)"
        @mouseenter="showHistoryHover($event, row)"
        @mouseleave="hideHistoryHover"
      >
        <span class="open-file-history-dot" :class="{ on: row.current }"></span>
        <span class="open-file-history-name">{{ row.label }}</span>
      </button>
    </div>

    <div
      v-if="historyHover.visible && (historyHover.when || historyHover.note || historyHover.groups.length || historyHover.footer)"
      class="sidebar-hover-tip open-file-history-hover"
      :style="{
        top: historyHover.top + 'px',
        left: historyHover.left + 'px',
        maxWidth: historyHover.maxWidth + 'px'
      }"
    >
      <div v-if="historyHover.when" class="open-file-history-when">{{ historyHover.when }}</div>
      <div v-if="historyHover.note" class="open-file-history-note">{{ historyHover.note }}</div>
      <div v-for="(block, i) in historyHover.groups" :key="i" class="open-file-history-op">
        <div class="open-file-history-op-title">{{ block.title }}</div>
        <div v-for="(line, j) in block.lines" :key="j" class="open-file-history-op-line">{{ line }}</div>
      </div>
      <div v-if="historyHover.footer" class="open-file-history-op-foot">{{ historyHover.footer }}</div>
    </div>

    <div
      v-if="createMenu.visible"
      class="open-file-ctx-menu"
      :style="{ top: createMenu.top + 'px', left: createMenu.left + 'px' }"
      @mousedown.stop
    >
      <button
        v-for="kind in createMenu.kinds"
        :key="kind.key"
        type="button"
        class="open-file-ctx-item open-file-create-kind"
        @click="handleCreateNew(kind.key)"
      >
        <img
          :src="kind.icon"
          alt=""
          class="open-file-app-icon"
          aria-hidden="true"
        />
        <span>{{ kind.label }}</span>
      </button>
    </div>
  </aside>
</template>

<script setup>
import { computed, ref, nextTick, onMounted, onUnmounted } from 'vue'
import { formatRelativeTime, prepareRenameTitle } from '../services/conversationsApi.js'
import { useWebViewBridge } from '../composables/useWebViewBridge'
import addIcon from '../assets/images/add.png'
import knowledgeBaseIcon from '../assets/images/knowledge_base.png'
import sidebarToggleIcon from '../assets/images/sidebar-toggle.png'
import userIcon from '../assets/images/avatar.png'
import refreshIcon from '../assets/images/refresh.png'
import renameMenuIcon from '../assets/images/rename-menu.png'
import copySessionIdIcon from '../assets/images/copy-session-id.png'
import deleteTaskIcon from '../assets/images/delete-task.png'
import loadingIcon from '../assets/images/loading-spin.png'
import { openFileSelectionKey } from '../utils/selectedOpenFiles.js'
import { getToolAlias } from '../utils/toolAlias.js'
import { listPersistentOpenFileGroups, resolveOpenFileAppGroupKey, resolveOpenFileTypeIcon } from '../utils/openFileAppIcon.js'

const BROWSER_OPEN_FILE_GROUPS = new Set(['chrome', 'edge', 'yiwrite'])

function isBrowserOpenFile (item) {
  return BROWSER_OPEN_FILE_GROUPS.has(resolveOpenFileAppGroupKey(item))
}

const props = defineProps({
  collapsed: { type: Boolean, default: false },
  tasks: { type: Array, default: () => [] },
  openFiles: { type: Array, default: () => [] },
  selectedOpenFileIds: { type: Array, default: () => [] },
  activeId: { type: [String, Number], default: null },
  loading: { type: Boolean, default: false },
  loadingMore: { type: Boolean, default: false },
  hasMore: { type: Boolean, default: false },
  error: { type: String, default: '' },
  runMarks: { type: Object, default: () => ({}) }
})

function runMark (item) {
  if (!item || item.isDraft) return ''
  return props.runMarks[String(item.id)] || ''
}

const emit = defineEmits(['toggle', 'new-task', 'select', 'select-open-file', 'load-more', 'refresh-open-files', 'rename', 'delete'])

const { sendMessage, onMessage } = useWebViewBridge()

/** 历史任务列表是否展开（点「任务」标题收起/展开） */
const tasksExpanded = ref(true)
/** 打开文件列表是否展开；默认展开，不持久化 */
const openFilesExpanded = ref(true)
const refreshingOpenFiles = ref(false)
/** 应用分组展开态：key → boolean；缺省视为展开 */
const appGroupExpanded = ref({})

const isLoggedIn = ref(false)
const username = ref('')

const displayUsername = computed(() => {
  if (isLoggedIn.value && username.value) return username.value
  return '未登录'
})

const visibleTasks = computed(() => (isLoggedIn.value ? props.tasks : []))

const openFileGroups = computed(() => listPersistentOpenFileGroups(props.openFiles))

function isAppGroupExpanded (key) {
  const map = appGroupExpanded.value
  if (Object.prototype.hasOwnProperty.call(map, key)) {
    return !!map[key]
  }
  return true
}

function toggleAppGroup (key) {
  const cur = isAppGroupExpanded(key)
  appGroupExpanded.value = { ...appGroupExpanded.value, [key]: !cur }
}

const footerTitle = computed(() => {
  const name = displayUsername.value
  return name && name !== '未登录' ? `${name} · 设置` : '设置'
})

async function refreshUsername () {
  try {
    const res = await sendMessage('getCurrentUser', {})
    if (!res?.success) return
    isLoggedIn.value = !!res.isLoggedIn
    username.value = res.username || ''
  } catch (e) {
    console.warn('[TaskSidebar] getCurrentUser failed:', e?.message || e)
  }
}

const hoverTip = ref({
  visible: false,
  text: '',
  top: 0,
  left: 0,
  maxWidth: 240
})

const ctxMenu = ref({
  visible: false,
  top: 0,
  left: 0,
  path: '',
  hasPath: false,
  canOpenFolder: false,
  showHistory: false,
  channelId: '',
  displayName: ''
})

const historyMenu = ref({
  visible: false,
  top: 0,
  left: 0,
  channelId: '',
  items: []
})

const historyHover = ref({
  visible: false,
  when: '',
  note: '',
  groups: [],
  footer: '',
  top: 0,
  left: 0,
  maxWidth: 280
})
let historyHoverToken = 0

const createMenu = ref({
  visible: false,
  top: 0,
  left: 0,
  suite: '',
  kinds: [],
  plusRect: null
})

const taskMenu = ref({
  visible: false,
  top: 0,
  left: 0,
  id: null,
  title: ''
})

const editingId = ref(null)
const editingTitle = ref('')
const editingOriginal = ref('')
let taskRenameLock = false

const deleteConfirm = ref({
  visible: false,
  id: null,
  top: 0,
  left: 0,
  side: 'arrow-left'
})

const deleteIconMaskStyle = {
  WebkitMaskImage: `url(${deleteTaskIcon})`,
  maskImage: `url(${deleteTaskIcon})`
}

let createFailTipTimer = null
const CREATE_FAIL_TIP_MS = 2500

async function handleRefreshOpenFiles () {
  if (refreshingOpenFiles.value) return
  refreshingOpenFiles.value = true
  try {
    const res = await sendMessage('refreshOpenFiles', {})
    const items = res?.items ?? res?.data?.items
    if (Array.isArray(items)) emit('refresh-open-files', items)
  } catch (e) {
    console.warn('[TaskSidebar] 刷新打开文件失败:', e?.message || e)
  } finally {
    refreshingOpenFiles.value = false
  }
}

function onTaskListScroll (e) {
  if (!props.hasMore || props.loadingMore || props.loading) return
  const el = e.target
  if (!el) return
  if (el.scrollHeight - el.scrollTop - el.clientHeight < 48) {
    emit('load-more')
  }
}

const openFilesCount = computed(() =>
  Array.isArray(props.openFiles) ? props.openFiles.length : 0
)

function isOpenFileSelected (item) {
  const id = openFileSelectionKey(item)
  return (props.selectedOpenFileIds || []).some((x) => String(x) === String(id))
}

function onOpenFileClick (item) {
  hideHoverTip()
  closeFileContextMenu()
  closeCreateMenu()
  emit('select-open-file', item)
}

/** Hover 仅展示完整文件名（不显示路径） */
function openFileTooltip (item) {
  return (item?.displayName || '未命名文档').trim()
}

function taskTooltip (item) {
  return (item?.title || '未命名任务').trim()
}

function isEditingTask (item) {
  return editingId.value != null && String(item?.id) === String(editingId.value)
}

function closeTaskMenu () {
  taskMenu.value = {
    visible: false,
    top: 0,
    left: 0,
    id: null,
    title: ''
  }
}

function closeDeleteConfirm () {
  deleteConfirm.value = {
    visible: false,
    id: null,
    top: 0,
    left: 0,
    side: 'arrow-left'
  }
}

function openTaskDeleteConfirm (event) {
  const id = taskMenu.value.id
  const el = event.currentTarget
  const rect = el && typeof el.getBoundingClientRect === 'function'
    ? el.getBoundingClientRect()
    : { top: taskMenu.value.top, left: taskMenu.value.left, right: taskMenu.value.left + 96, bottom: taskMenu.value.top + 32 }
  closeTaskMenu()
  if (id == null) return
  const boxW = 280
  const boxH = 148
  let left = rect.right + 8
  let top = rect.top - 8
  let side = 'arrow-left'
  if (left + boxW > window.innerWidth - 8) {
    left = Math.max(8, rect.left - boxW - 8)
    side = 'arrow-right'
  }
  if (top + boxH > window.innerHeight - 8) {
    top = Math.max(8, window.innerHeight - boxH - 8)
  }
  deleteConfirm.value = { visible: true, id, top, left, side }
}

function confirmTaskDelete () {
  const id = deleteConfirm.value.id
  closeDeleteConfirm()
  if (id == null) return
  emit('delete', { id })
}

function onTaskItemClick (item) {
  if (isEditingTask(item)) return
  hideHoverTip()
  closeTaskMenu()
  emit('select', item)
}

function openTaskContextMenu (event, item) {
  if (item?.isDraft) return
  hideHoverTip()
  closeFileContextMenu()
  closeCreateMenu()
  closeDeleteConfirm()
  const menuW = 160
  const menuH = 128
  let left = event.clientX
  let top = event.clientY
  if (left + menuW > window.innerWidth - 8) {
    left = Math.max(8, window.innerWidth - menuW - 8)
  }
  if (top + menuH > window.innerHeight - 8) {
    top = Math.max(8, window.innerHeight - menuH - 8)
  }
  taskMenu.value = {
    visible: true,
    top,
    left,
    id: item.id,
    title: item.title || ''
  }
}

async function startTaskRename () {
  const id = taskMenu.value.id
  const title = taskMenu.value.title || ''
  closeTaskMenu()
  if (id == null) return
  editingId.value = String(id)
  editingTitle.value = title
  editingOriginal.value = title
  await nextTick()
  const el = document.querySelector('.task-sidebar .task-title-input')
  if (!el) return
  el.focus()
  el.select()
}

function commitTaskRename () {
  if (editingId.value == null || taskRenameLock) return
  taskRenameLock = true
  const id = editingId.value
  const previous = editingOriginal.value
  const title = prepareRenameTitle(editingTitle.value, previous)
  editingId.value = null
  editingTitle.value = ''
  editingOriginal.value = ''
  emit('rename', { id, title, previous })
  taskRenameLock = false
}

function showHoverTip (event, text) {
  if (editingId.value != null) return
  const content = (text || '').trim()
  if (!content) {
    hideHoverTip()
    return
  }

  const el = event.currentTarget
  if (!el || typeof el.getBoundingClientRect !== 'function') {
    return
  }

  const rect = el.getBoundingClientRect()
  const sidebar = el.closest('.task-sidebar')
  const sidebarRect = sidebar?.getBoundingClientRect()
  const left = sidebarRect ? sidebarRect.left + 8 : rect.left
  const maxWidth = Math.max(160, (sidebarRect?.width || 240) - 16)
  const gap = 6
  let top = rect.bottom + gap
  // 靠近视口底部时改到条目上方
  const estimatedHeight = Math.min(120, 24 + content.split('\n').length * 16)
  if (top + estimatedHeight > window.innerHeight - 8) {
    top = Math.max(8, rect.top - estimatedHeight - gap)
  }

  hoverTip.value = {
    visible: true,
    text: content,
    top,
    left,
    maxWidth
  }
}

function hideHoverTip () {
  hoverTip.value = {
    ...hoverTip.value,
    visible: false,
    text: ''
  }
}

function hideHistoryHover () {
  historyHoverToken += 1
  historyHover.value = {
    ...historyHover.value,
    visible: false,
    when: '',
    note: '',
    groups: [],
    footer: ''
  }
}

function closeHistoryMenu () {
  hideHistoryHover()
  historyMenu.value = {
    visible: false,
    top: 0,
    left: 0,
    channelId: '',
    items: []
  }
}

function closeFileContextMenu () {
  closeHistoryMenu()
  ctxMenu.value = {
    ...ctxMenu.value,
    visible: false,
    path: '',
    hasPath: false,
    canOpenFolder: false,
    showHistory: false,
    channelId: '',
    displayName: ''
  }
}

function closeCreateMenu () {
  createMenu.value = {
    ...createMenu.value,
    visible: false,
    suite: '',
    kinds: [],
    plusRect: null
  }
}

function closeSidebarPopovers () {
  closeFileContextMenu()
  closeCreateMenu()
  closeTaskMenu()
  closeDeleteConfirm()
  hideCreateFailTip()
}

function clearCreateFailTipTimer () {
  if (createFailTipTimer) {
    clearTimeout(createFailTipTimer)
    createFailTipTimer = null
  }
}

function hideCreateFailTip () {
  clearCreateFailTipTimer()
  hideHoverTip()
}

function placeMenuNearRect (rect, menuW, menuH) {
  let left = rect.right - menuW
  let top = rect.bottom + 4
  if (left < 8) left = 8
  if (left + menuW > window.innerWidth - 8) {
    left = Math.max(8, window.innerWidth - menuW - 8)
  }
  if (top + menuH > window.innerHeight - 8) {
    top = Math.max(8, rect.top - menuH - 4)
  }
  return { top, left }
}

function onCreatePlusClick (event, group) {
  hideHoverTip()
  closeFileContextMenu()
  clearCreateFailTipTimer()
  const key = group?.key || ''
  if (createMenu.value.visible && createMenu.value.suite === key) {
    closeCreateMenu()
    return
  }
  const kinds = Array.isArray(group?.createKinds) ? group.createKinds : []
  const el = event.currentTarget
  const rect = el && typeof el.getBoundingClientRect === 'function'
    ? el.getBoundingClientRect()
    : { top: event.clientY, left: event.clientX, right: event.clientX, bottom: event.clientY }
  const pos = placeMenuNearRect(rect, 168, 8 + 36 * Math.max(kinds.length, 1))
  createMenu.value = {
    visible: true,
    top: pos.top,
    left: pos.left,
    suite: key,
    kinds,
    plusRect: {
      top: rect.top,
      left: rect.left,
      right: rect.right,
      bottom: rect.bottom
    }
  }
}

function showCreateFailTip (plusRect, message) {
  const content = (message || '新建失败').trim()
  const rect = plusRect || { top: 8, left: 8, right: 40, bottom: 32 }
  const gap = 6
  const estimatedHeight = Math.min(160, 24 + Math.ceil(content.length / 16) * 16)
  const sidebar = document.querySelector('.task-sidebar')
  const sidebarRect = sidebar?.getBoundingClientRect()
  const left = sidebarRect ? sidebarRect.left + 8 : rect.left
  const maxWidth = Math.max(160, (sidebarRect?.width || 240) - 16)
  let top = rect.bottom + gap
  if (top + estimatedHeight > window.innerHeight - 8) {
    top = Math.max(8, rect.top - estimatedHeight - gap)
  }
  hoverTip.value = {
    visible: true,
    text: content,
    top,
    left,
    maxWidth
  }
  clearCreateFailTipTimer()
  createFailTipTimer = setTimeout(() => {
    hideCreateFailTip()
  }, CREATE_FAIL_TIP_MS)
}

async function handleCreateNew (kindKey) {
  const group = kindKey || ''
  const plusRect = createMenu.value.plusRect
  closeCreateMenu()
  if (!group) return
  try {
    const res = await sendMessage('createOpenFile', { group })
    if (res && res.success === false) {
      showCreateFailTip(plusRect, res.message || '新建失败')
    }
  } catch (e) {
    showCreateFailTip(plusRect, e?.message || '新建失败')
  }
}

function openFileContextMenu (event, item) {
  hideHoverTip()
  closeCreateMenu()
  closeTaskMenu()
  closeDeleteConfirm()
  const path = (item?.fullPath || item?.full_path || '').trim()
  const browser = isBrowserOpenFile(item)
  const canOpenFolder = !browser
  const showHistory = !browser
  const displayName = (item?.displayName || '未命名文档').trim()
  const menuW = 140
  const itemCount = (canOpenFolder ? 1 : 0) + 1 + (showHistory ? 1 : 0)
  const menuH = 8 + 36 * itemCount
  let left = event.clientX
  let top = event.clientY
  if (left + menuW > window.innerWidth - 8) {
    left = Math.max(8, window.innerWidth - menuW - 8)
  }
  if (top + menuH > window.innerHeight - 8) {
    top = Math.max(8, window.innerHeight - menuH - 8)
  }
  ctxMenu.value = {
    visible: true,
    top,
    left,
    path,
    hasPath: !!path,
    canOpenFolder,
    showHistory,
    channelId: (item?.channelId || item?.channel_id || '').trim(),
    displayName
  }
}

function historyWhenLabel (timestamp, stamps) {
  const match = /^(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})(.*)$/.exec(timestamp || '')
  if (!match) return timestamp || ''
  const year = Number(match[1])
  const month = Number(match[2])
  const day = Number(match[3])
  const clock = `${match[4]}:${match[5]}:${match[6]}`
  const collision = stamps.filter((ts) => String(ts).startsWith(`${match[1]}${match[2]}${match[3]}_${match[4]}${match[5]}${match[6]}`)).length > 1
  const clockText = collision && match[7] ? `${clock}${match[7]}` : clock
  const now = new Date()
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate())
  const that = new Date(year, month - 1, day)
  const diffDays = Math.round((today.getTime() - that.getTime()) / 86400000)
  let dayText = `${month}月${day}日`
  if (diffDays === 0) dayText = '今天'
  else if (diffDays === 1) dayText = '昨天'
  else if (year !== now.getFullYear()) dayText = `${year}年${month}月${day}日`
  return `${dayText} ${clockText}`
}

function historyParseArguments (raw) {
  try {
    const parsed = JSON.parse(raw || '{}')
    return parsed && typeof parsed === 'object' ? parsed : null
  } catch (e) {
    return null
  }
}

function historyPlainText (value) {
  if (value == null) return ''
  if (typeof value === 'string') return value.replace(/\s+/g, ' ').trim()
  if (typeof value !== 'object') return String(value).trim()
  const direct = value.text || value.content || value.new || value.insert || value.sentence
  if (typeof direct === 'string' && direct.trim()) return direct.replace(/\s+/g, ' ').trim()
  const start = typeof value.start === 'string' ? value.start.trim() : ''
  const end = typeof value.end === 'string' ? value.end.trim() : ''
  if (start && end && start !== end) return `${start}…${end}`
  return start || end || ''
}

function historyActionBody (parsed, type) {
  if (!parsed) return ''
  const detail = parsed.detail && typeof parsed.detail === 'object' ? parsed.detail : {}
  if (type === 'insert') {
    return historyPlainText(detail.insert ?? parsed.insert ?? detail.new ?? parsed.new)
  }
  if (type === 'replace') {
    return historyPlainText(detail.new ?? parsed.new ?? detail.replace ?? parsed.replace)
  }
  if (type === 'delete') {
    return historyPlainText(
      detail.deletion ?? parsed.deletion ?? detail.delete ?? parsed.delete ?? detail.text ?? parsed.text
    )
  }
  return ''
}

function historyClip (text) {
  const body = (text || '').trim()
  if (body.length <= 20) return body
  return `${body.slice(0, 20)}…`
}

function historyOpLine (op) {
  const parsed = historyParseArguments(op?.arguments)
  if (!parsed) return ''
  const type = String(parsed.type || parsed.action || '').toLowerCase()
  const body = historyClip(historyActionBody(parsed, type))
  if (type === 'delete') return body ? `删除：${body}` : '删除'
  if (type === 'insert' || type === 'replace') return body
  return ''
}

function historyGroups (operations) {
  const groups = []
  ;(operations || []).forEach((op) => {
    const tool = op?.tool || ''
    const last = groups[groups.length - 1]
    if (last && last.tool === tool) last.ops.push(op)
    else groups.push({ tool, ops: [op] })
  })
  return groups
}

async function historyRowLabel (operations, baseline) {
  if (baseline === 'origin') return '原始版本'
  if (baseline === 'before') return '修改前'
  const seen = []
  historyGroups(operations).forEach((group) => {
    if (group.tool && !seen.includes(group.tool)) seen.push(group.tool)
  })
  const aliases = []
  for (const tool of seen.slice(0, 2)) {
    aliases.push(await getToolAlias(tool))
  }
  if (!aliases.length) return '等操作'
  return `${aliases.join('、')}等操作`
}

async function historyHoverBlocks (row) {
  const ops = Array.isArray(row?.operations) ? row.operations : []
  const groups = []
  let index = 1
  for (const group of historyGroups(ops)) {
    const alias = await getToolAlias(group.tool)
    const lines = []
    let sub = 1
    group.ops.slice(0, 3).forEach((op) => {
      const line = historyOpLine(op)
      if (!line) return
      lines.push(`（${sub}）${line}`)
      sub += 1
    })
    groups.push({ title: `${index}. ${alias}：`, lines })
    index += 1
  }
  return { groups, footer: `等${ops.length}个操作` }
}

async function handleToggleHistory (event) {
  if (historyMenu.value.visible && historyMenu.value.channelId === ctxMenu.value.channelId) {
    closeHistoryMenu()
    return
  }
  const channelId = ctxMenu.value.channelId
  const anchor = event.currentTarget?.getBoundingClientRect?.() || {
    top: ctxMenu.value.top,
    right: ctxMenu.value.left + 140,
    bottom: ctxMenu.value.top + 32
  }
  let items = []
  try {
    const res = await sendMessage('listUserCheckpoints', { channelId })
    if (res && res.success === false) {
      showCreateFailTip(anchor, res.message || '读取历史失败')
      return
    }
    const raw = Array.isArray(res?.items) ? res.items : []
    const stamps = raw.map((row) => row.timestamp)
    items = []
    for (const row of raw) {
      const operations = row.operations || []
      const baseline = row.baseline || ''
      items.push({
        timestamp: row.timestamp,
        current: !!row.current,
        operations,
        baseline,
        when: historyWhenLabel(row.timestamp, stamps),
        label: await historyRowLabel(operations, baseline)
      })
    }
  } catch (e) {
    showCreateFailTip(anchor, e?.message || '读取历史失败')
    return
  }
  const menuW = items.length ? 280 : 220
  const menuH = 8 + 36 * Math.max(items.length, 1)
  let left = anchor.right + 4
  let top = anchor.top
  if (left + menuW > window.innerWidth - 8) {
    left = Math.max(8, anchor.left - menuW - 4)
  }
  if (top + menuH > window.innerHeight - 8) {
    top = Math.max(8, window.innerHeight - menuH - 8)
  }
  historyMenu.value = { visible: true, top, left, channelId, items }
}

async function showHistoryHover (event, row) {
  const token = ++historyHoverToken
  const el = event.currentTarget
  const baseline = row?.baseline || ''
  const blocks = baseline
    ? { groups: [], footer: '', note: '智能体修改前的稿' }
    : await historyHoverBlocks(row)
  if (token !== historyHoverToken || !el || typeof el.getBoundingClientRect !== 'function') return
  const rect = el.getBoundingClientRect()
  const gap = 8
  const maxWidth = 280
  let left = rect.right + gap
  if (left + 160 > window.innerWidth - 8) {
    left = Math.max(8, rect.left - maxWidth - gap)
  }
  historyHover.value = {
    visible: true,
    when: row?.when || '',
    note: blocks.note || '',
    groups: blocks.groups,
    footer: blocks.footer,
    top: rect.top,
    left,
    maxWidth
  }
}

async function handleRestoreHistory (row) {
  const channelId = historyMenu.value.channelId
  const anchor = {
    top: historyMenu.value.top,
    left: historyMenu.value.left,
    right: historyMenu.value.left + 160,
    bottom: historyMenu.value.top + 28
  }
  try {
    const res = await sendMessage('restoreUserCheckpoint', {
      channelId,
      timestamp: row.timestamp
    })
    if (res && res.success === false) {
      showCreateFailTip(anchor, res.message || '切换失败')
      return
    }
    closeFileContextMenu()
  } catch (e) {
    showCreateFailTip(anchor, e?.message || '切换失败')
  }
}

function fallbackCopyText (text) {
  const ta = document.createElement('textarea')
  ta.value = text
  ta.setAttribute('readonly', '')
  ta.style.position = 'fixed'
  ta.style.left = '-9999px'
  document.body.appendChild(ta)
  ta.select()
  try {
    document.execCommand('copy')
  } finally {
    document.body.removeChild(ta)
  }
}

async function copyConversationId () {
  const id = taskMenu.value.id
  closeTaskMenu()
  if (id == null || id === '') return
  const text = String(id)
  try {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      await navigator.clipboard.writeText(text)
    } else {
      fallbackCopyText(text)
    }
  } catch (e) {
    try {
      fallbackCopyText(text)
    } catch (err) {
      console.warn('[TaskSidebar] 复制会话ID失败:', err?.message || e)
    }
  }
}

async function handleCopyOpenFileName () {
  const name = (ctxMenu.value.displayName || '').trim()
  closeFileContextMenu()
  if (!name) return
  try {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      await navigator.clipboard.writeText(name)
    } else {
      fallbackCopyText(name)
    }
  } catch (e) {
    try {
      fallbackCopyText(name)
    } catch (err) {
      console.warn('[TaskSidebar] 复制名称失败:', err?.message || e)
    }
  }
}

async function handleOpenContainingFolder () {
  const path = (ctxMenu.value.path || '').trim()
  closeFileContextMenu()
  if (!path) {
    console.warn('[TaskSidebar] 未保存文档无路径，无法打开文件夹')
    return
  }
  try {
    const res = await sendMessage('openContainingFolder', { path })
    if (res && res.success === false) {
      console.warn('[TaskSidebar] 打开文件夹失败:', res.message || res)
    }
  } catch (e) {
    console.error('[TaskSidebar] 打开文件夹失败:', e)
  }
}

function onGlobalPointerDown (e) {
  if (e.target?.closest?.('.task-delete-confirm')) return
  if (deleteConfirm.value.visible) closeDeleteConfirm()
  if (editingId.value != null && !e.target?.closest?.('.task-title-input')) {
    commitTaskRename()
  }
  if (e.target?.closest?.('.open-file-ctx-menu')) return
  if (e.target?.closest?.('.open-file-group-add')) {
    closeFileContextMenu()
    closeTaskMenu()
    hideCreateFailTip()
    return
  }
  closeFileContextMenu()
  closeCreateMenu()
  closeTaskMenu()
  hideCreateFailTip()
}

function onGlobalKeyDown (e) {
  if (e.key !== 'Escape') return
  if (deleteConfirm.value.visible) {
    closeDeleteConfirm()
    return
  }
  if (editingId.value != null) {
    commitTaskRename()
    return
  }
  closeFileContextMenu()
  closeCreateMenu()
  closeTaskMenu()
  hideCreateFailTip()
}

function onAuthChanged () {
  refreshUsername()
}

let offAuthChanged = null

onMounted(() => {
  window.addEventListener('mousedown', onGlobalPointerDown, true)
  window.addEventListener('keydown', onGlobalKeyDown, true)
  window.addEventListener('blur', closeSidebarPopovers)
  window.addEventListener('resize', closeSidebarPopovers)
  window.addEventListener('scroll', closeSidebarPopovers, true)
  offAuthChanged = onMessage((data) => {
    if (data?.type === 'authChanged') onAuthChanged()
  })
  refreshUsername()
})

onUnmounted(() => {
  window.removeEventListener('mousedown', onGlobalPointerDown, true)
  window.removeEventListener('keydown', onGlobalKeyDown, true)
  window.removeEventListener('blur', closeSidebarPopovers)
  window.removeEventListener('resize', closeSidebarPopovers)
  window.removeEventListener('scroll', closeSidebarPopovers, true)
  clearCreateFailTipTimer()
  if (typeof offAuthChanged === 'function') offAuthChanged()
  commitTaskRename()
})

async function handleOpenKnowledgeBase () {
  try {
    const res = await sendMessage('openKnowledgeBase', {})
    if (res && res.success === false) {
      console.warn('[TaskSidebar] 打开知识库失败:', res.message || res)
    }
    await refreshUsername()
  } catch (e) {
    console.error('[TaskSidebar] 打开知识库失败:', e)
  }
}

async function handleOpenSettings () {
  try {
    if (!isLoggedIn.value) {
      await sendMessage('openLoginWindow', {})
    } else {
      await sendMessage('openSettings', {})
    }
    await refreshUsername()
  } catch (e) {
    console.error('[TaskSidebar] 打开设置失败:', e)
  }
}
</script>

<style scoped>
.task-sidebar {
  width: 260px;
  flex-shrink: 0;
  display: flex;
  flex-direction: column;
  background: #f0f0f0;
  border-right: none;
  min-height: 0;
  transition: width 0.18s ease;
}

.task-sidebar.collapsed {
  width: 48px;
  align-items: center;
}

.sidebar-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 14px 12px 8px;
  gap: 8px;
  flex-shrink: 0;
}

.task-sidebar.collapsed .sidebar-top {
  flex-direction: column;
  padding: 12px 0;
}

.brand {
  font-family: "Segoe UI", "Microsoft YaHei UI", sans-serif;
  font-size: 18px;
  font-weight: 700;
  color: #1f1e1c;
  letter-spacing: 0.02em;
}

.icon-btn {
  border: none;
  background: transparent;
  color: #5c5a55;
  width: 32px;
  height: 32px;
  border-radius: 6px;
  cursor: pointer;
  font-size: 16px;
  line-height: 1;
}

.icon-btn:hover {
  background: rgba(0, 0, 0, 0.06);
}

.sidebar-toggle-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
}

.sidebar-toggle-icon {
  width: 18px;
  height: 18px;
  object-fit: contain;
  display: block;
}

.sidebar-toggle-icon.collapsed {
  transform: scaleX(-1);
}

.new-task-btn {
  margin: 4px 12px 0;
  border: none;
  background: transparent;
  border-radius: 8px;
  padding: 10px 12px;
  text-align: left;
  cursor: pointer;
  font-size: 14px;
  color: #1f1e1c;
  display: flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

.new-task-btn:hover {
  background: rgba(0, 0, 0, 0.04);
}

.new-task-icon-img {
  width: 18px;
  height: 18px;
  object-fit: contain;
  flex-shrink: 0;
  display: block;
}

.new-task-icon {
  margin-top: 4px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}

.new-task-icon .new-task-icon-img {
  width: 22px;
  height: 22px;
}

/* 打开文件吃掉顶栏/历史任务/用户按钮之外的剩余高度 */
.open-files-section {
  flex: 1 1 auto;
  min-height: 36px;
  display: flex;
  flex-direction: column;
  padding: 8px 8px 0;
  min-width: 0;
}

/* 历史任务区约 42%；折叠只藏列表，flex-basis 不塌 */
.tasks-section {
  flex: 0 0 42%;
  max-height: 42%;
  min-height: 36px;
  display: flex;
  flex-direction: column;
  padding: 0 8px 4px;
}

.sidebar-footer {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  gap: 8px;
  width: 100%;
  margin: 0;
  border: none;
  background: transparent;
  padding: 8px 12px 8px;
  min-height: 0;
  line-height: 1;
  cursor: pointer;
  text-align: left;
  font: inherit;
  color: inherit;
  box-sizing: border-box;
  border-radius: 8px;
}

.sidebar-footer:hover {
  background: rgba(0, 0, 0, 0.04);
}

.sidebar-footer.collapsed {
  justify-content: center;
  padding: 8px 0;
  border-radius: 0;
}

.user-avatar-img {
  width: 28px;
  height: 28px;
  object-fit: contain;
  display: block;
  border-radius: 50%;
  flex-shrink: 0;
}

.user-name {
  flex: 1;
  min-width: 0;
  font-size: 14px;
  font-weight: 600;
  color: #1f1e1c;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  line-height: 1.2;
}

.section-header {
  display: flex;
  align-items: center;
  gap: 4px;
  width: 100%;
  margin: 0;
  padding: 4px 6px 4px 10px;
  flex-shrink: 0;
  user-select: none;
}

button.section-header {
  justify-content: space-between;
  border: none;
  background: transparent;
  padding: 8px 10px 6px;
  cursor: pointer;
  border-radius: 6px;
  font: inherit;
  color: inherit;
}

.section-header-toggle,
.section-chevron-btn,
.open-files-refresh {
  border: none;
  background: transparent;
  font: inherit;
  color: inherit;
  cursor: pointer;
}

.section-header-toggle {
  flex: 1;
  min-width: 0;
  display: flex;
  align-items: center;
  margin: 0;
  padding: 4px 0;
  text-align: left;
  border-radius: 6px;
}

.section-chevron-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 22px;
  padding: 0;
  border-radius: 6px;
}

.open-files-refresh:hover:not(:disabled) {
  background: rgba(0, 0, 0, 0.04);
}

.open-files-refresh {
  flex-shrink: 0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 22px;
  margin: 0;
  padding: 0;
  border-radius: 6px;
}

.open-files-refresh-icon {
  width: 11px;
  height: 11px;
  object-fit: contain;
  display: block;
}

.open-files-refresh:disabled {
  cursor: default;
}

.open-files-refresh:disabled .open-files-refresh-icon {
  opacity: 0.45;
}

.section-title {
  font-size: 12px;
  font-weight: 600;
  color: #6b6963;
  letter-spacing: 0.02em;
}

.section-chevron {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 1em;
  font-size: 14px;
  font-weight: 600;
  color: #9a978f;
  line-height: 1;
  transform: rotate(0deg);
  transition: transform 0.18s ease;
}

/* 收起 ›；展开旋转 90° 朝下 */
.section-chevron.open {
  transform: rotate(90deg);
}

/* 手风琴：在固定任务区内向上收起列表，标题位置不动 */
.task-list-clip,
.open-files-list-clip {
  flex: 1 1 auto;
  min-height: 0;
  display: grid;
  grid-template-rows: 0fr;
  transition: grid-template-rows 0.22s ease;
}

.task-list-clip.open,
.open-files-list-clip.open {
  grid-template-rows: 1fr;
}

.task-list-clip-inner,
.open-files-list-clip-inner {
  overflow: hidden;
  min-height: 0;
}

.open-files-list {
  overflow-y: auto;
  max-height: 100%;
  min-height: 0;
  padding-bottom: 8px;
  scrollbar-width: none;
  -ms-overflow-style: none;
}

.open-files-list::-webkit-scrollbar {
  display: none;
  width: 0;
  height: 0;
}

.open-file-item {
  width: 100%;
  padding: 8px 10px;
  border-radius: 8px;
  margin-bottom: 1px;
  min-width: 0;
  cursor: pointer;
  user-select: none;
  display: flex;
  align-items: center;
  gap: 8px;
}

.open-file-item:hover {
  background: rgba(0, 0, 0, 0.04);
}

.open-file-item.selected {
  background: #e4e2dc;
}

.open-file-item.selected:hover {
  background: #e4e2dc;
}

.open-file-app-icon {
  width: 16px;
  height: 16px;
  object-fit: contain;
  flex-shrink: 0;
  display: block;
}

.open-file-group {
  margin-bottom: 4px;
  min-width: 0;
}

.open-file-group-header-row {
  display: flex;
  align-items: center;
  min-width: 0;
  gap: 2px;
}

.open-file-group-header {
  display: flex;
  align-items: center;
  gap: 6px;
  flex: 1;
  min-width: 0;
  margin: 0;
  border: none;
  background: transparent;
  padding: 6px 8px;
  border-radius: 8px;
  cursor: pointer;
  font: inherit;
  color: inherit;
  text-align: left;
  box-sizing: border-box;
}

.open-file-group-add {
  flex-shrink: 0;
  width: 22px;
  height: 22px;
  margin: 0 6px 0 0;
  padding: 0;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: #9a978f;
  font: inherit;
  font-size: 16px;
  line-height: 1;
  cursor: pointer;
}

.open-file-group-add:hover {
  background: rgba(0, 0, 0, 0.06);
  color: #1f1e1c;
}

.open-file-group-header:hover {
  background: rgba(0, 0, 0, 0.04);
}

.open-file-group-chevron {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 12px;
  flex-shrink: 0;
  font-size: 12px;
  font-weight: 600;
  color: #9a978f;
  line-height: 1;
  transform: rotate(0deg);
  transition: transform 0.18s ease;
}

.open-file-group-chevron.open {
  transform: rotate(90deg);
}

.open-file-group-label {
  flex: 1;
  min-width: 0;
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  padding-bottom: 1px;
  color: #3d3c38;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.open-file-group-count {
  flex-shrink: 0;
  font-size: 11px;
  color: #9a978f;
  font-variant-numeric: tabular-nums;
}

.open-file-group-children {
  /* 对齐套件标题：chevron 12 + gap 6 + 图标 16 + gap 6，文件图标落在套件名下方 */
  padding-left: 40px;
  min-width: 0;
}

.open-file-item.open-file-child {
  padding: 6px 10px 6px 8px;
  gap: 6px;
}

.open-file-ctx-item.open-file-create-kind {
  display: flex;
  align-items: center;
  gap: 8px;
}

.sidebar-hover-tip {
  position: fixed;
  z-index: 1000;
  box-sizing: border-box;
  padding: 6px 8px;
  border-radius: 6px;
  background: #2c2c2c;
  color: #f5f5f5;
  font-size: 12px;
  line-height: 1.4;
  white-space: pre-wrap;
  word-break: break-all;
  pointer-events: none;
  box-shadow: 0 2px 10px rgba(0, 0, 0, 0.18);
}

.open-file-ctx-menu {
  position: fixed;
  z-index: 1100;
  min-width: 128px;
  padding: 4px;
  border-radius: 8px;
  background: #ffffff;
  border: 1px solid rgba(0, 0, 0, 0.08);
  box-shadow: 0 4px 16px rgba(0, 0, 0, 0.12);
}

.open-file-ctx-item {
  display: block;
  width: 100%;
  border: none;
  background: transparent;
  text-align: left;
  padding: 8px 10px;
  border-radius: 6px;
  font: inherit;
  font-size: 13px;
  color: #1f1e1c;
  cursor: pointer;
}

.open-file-ctx-item:hover:not(:disabled) {
  background: rgba(0, 0, 0, 0.06);
}

.open-file-ctx-item:disabled {
  color: #9a978f;
  cursor: not-allowed;
}

.task-rename-menu {
  display: flex;
  flex-direction: column;
  min-width: 0;
  width: max-content;
}

.task-rename-sep {
  height: 1px;
  margin: 4px 8px;
  background: rgba(0, 0, 0, 0.08);
}

.task-delete-item {
  color: #d64545;
}

.task-delete-icon {
  width: 16px;
  height: 16px;
  flex-shrink: 0;
  display: block;
  background-color: #d64545;
  -webkit-mask-repeat: no-repeat;
  mask-repeat: no-repeat;
  -webkit-mask-position: center;
  mask-position: center;
  -webkit-mask-size: contain;
  mask-size: contain;
}

.task-delete-confirm {
  position: fixed;
  z-index: 1200;
  width: 280px;
  box-sizing: border-box;
  padding: 16px 16px 14px;
  border-radius: 12px;
  background: #fff;
  box-shadow: 0 8px 28px rgba(0, 0, 0, 0.16);
}

.task-delete-title {
  font-size: 16px;
  font-weight: 700;
  color: #1f1e1c;
  line-height: 1.3;
}

.task-delete-desc {
  margin: 8px 0 16px;
  font-size: 13px;
  line-height: 1.5;
  color: #6b6963;
}

.task-delete-actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
}

.task-delete-cancel,
.task-delete-ok {
  border-radius: 8px;
  padding: 6px 16px;
  font: inherit;
  font-size: 14px;
  cursor: pointer;
}

.task-delete-cancel {
  border: 1px solid #d9d9d9;
  background: #fff;
  color: #1f1e1c;
}

.task-delete-ok {
  border: none;
  background: #d64545;
  color: #fff;
}

.task-rename-item {
  display: flex;
  align-items: center;
  gap: 8px;
  width: auto;
  white-space: nowrap;
}

.task-rename-icon {
  width: 16px;
  height: 16px;
  object-fit: contain;
  flex-shrink: 0;
  display: block;
}

.open-file-history-menu {
  min-width: 72px;
}

.open-file-history-empty {
  padding: 8px 12px;
  font-size: 13px;
  line-height: 1.2;
  text-align: center;
  color: #9a978f;
  white-space: nowrap;
  cursor: default;
  user-select: none;
}

.open-file-history-row {
  display: flex;
  align-items: center;
  gap: 6px;
  max-width: 280px;
}

.open-file-history-dot {
  width: 8px;
  height: 8px;
  border-radius: 50%;
  flex-shrink: 0;
  background: transparent;
}

.open-file-history-dot.on {
  background: #1890ff;
}

.open-file-history-name {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.open-file-history-hover {
  z-index: 1200;
  white-space: pre-wrap;
}

.open-file-history-when {
  color: #69b1ff;
}

.open-file-history-when + .open-file-history-note,
.open-file-history-when + .open-file-history-op,
.open-file-history-op + .open-file-history-op,
.open-file-history-op-foot {
  margin-top: 4px;
}

.open-file-history-op-title {
  color: #f5f5f5;
  font-weight: 600;
}

.open-file-history-note,
.open-file-history-op-line,
.open-file-history-op-foot {
  color: #bdbdbd;
  font-weight: 400;
}

.open-file-name {
  flex: 1;
  min-width: 0;
  font-size: 13px;
  line-height: 20px;
  padding-bottom: 2px;
  color: #1f1e1c;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.task-list {
  overflow-y: auto;
  max-height: 100%;
  min-height: 0;
  padding-bottom: 12px;
  display: flex;
  flex-direction: column;
  gap: 8px;
  scrollbar-width: none;
  -ms-overflow-style: none;
}

.task-list::-webkit-scrollbar {
  display: none;
  width: 0;
  height: 0;
}

.task-item {
  width: 100%;
  border: none;
  background: transparent;
  text-align: left;
  padding: 9px 10px;
  border-radius: 8px;
  cursor: pointer;
  margin-bottom: 0;
  display: flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
  font: inherit;
  color: inherit;
  box-sizing: border-box;
  user-select: none;
}

.task-title-input {
  flex: 1;
  min-width: 0;
  height: 24px;
  margin: 0;
  padding: 0 6px;
  border: 1px solid #3b82f6;
  border-radius: 6px;
  background: #fff;
  font: inherit;
  font-size: 13px;
  line-height: 22px;
  color: #1f1e1c;
  outline: none;
  box-sizing: border-box;
  user-select: text;
  cursor: text;
}

.task-title-input::selection {
  background: #3b82f6;
  color: #fff;
}

.task-item:hover {
  background: rgba(0, 0, 0, 0.04);
}

.task-item.active {
  background: #e4e2dc;
}

.task-item.active .task-title {
  font-weight: 700;
}

.run-mark {
  flex-shrink: 0;
}

.run-mark--spin {
  width: 16px;
  height: 16px;
  display: block;
  animation: run-spin 1.6s linear infinite;
}

.run-mark--dot {
  width: 8px;
  height: 8px;
  border-radius: 50%;
  background: #3b82f6;
}

@keyframes run-spin {
  to { transform: rotate(360deg); }
}

.task-title {
  flex: 1;
  min-width: 0;
  font-size: 13px;
  color: #1f1e1c;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.task-time {
  flex-shrink: 0;
  font-size: 11px;
  color: #9a978f;
  white-space: nowrap;
}

.hint {
  padding: 12px 10px;
  font-size: 12px;
  color: #8a877f;
}

.hint.empty {
  color: #999;
}

.hint.error {
  color: #b42318;
}
</style>
