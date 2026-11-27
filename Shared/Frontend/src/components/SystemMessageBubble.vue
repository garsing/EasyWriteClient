<template>
  <div class="system-message" :class="{ 'system-message--hint': message.isHint, 'system-message--compact': compact }">
    <div v-if="message.isHint" class="hint-text">{{ message.content }}</div>
    <div v-else class="message-content">
      <div class="message-text">
        <template
          v-for="(segment, index) in displaySegments"
          :key="segmentKey(segment, index)"
        >
          <ThinkingBox
            v-if="segment.type === 'thinking'"
            :content="segment.content"
            :is-complete="segment.isComplete"
            :live="isLiveFold(index)"
          />
          <ClampedTextSegment
            v-else-if="segment.type === 'text'"
            :content="segment.content"
            :clamped="isClampedText(segment, index)"
            :svg-pending="!!message.isStreaming"
            :svg-live="isLiveFold(index)"
          />
          <ToolCallBoxDisplayRule
            v-else-if="segment.type === 'toolCall'"
            :tool-name="segment.toolName"
            :content="segment.content"
            :is-complete="segment.isComplete"
            :live="isLiveFold(index)"
            :result="segment.result"
            :output-text="segment.outputText"
            :output-done="segment.outputDone"
            :progress-current="segment.progressCurrent"
            :progress-total="segment.progressTotal"
          />
          <ToolRunFold
            v-else-if="segment.type === 'toolRun'"
            :segments="segment.segments"
            :busy="isLiveFold(index)"
          />
        </template>
      </div>
      <div v-if="showStreamingSpinner" class="streaming-indicator">
        <img class="streaming-spin" :src="loadingIcon" alt="正在回复" />
      </div>
    </div>
  </div>
</template>

<script setup>
import { computed } from 'vue'
import loadingIcon from '../assets/images/loading-spin.png'
import ToolCallBoxDisplayRule from './ToolCallBoxDisplayRule.vue'
import ToolRunFold from './ToolRunFold.vue'
import ThinkingBox from './ThinkingBox.vue'
import ClampedTextSegment from './ClampedTextSegment.vue'
import { groupToolRuns, toolRunKey } from '../utils/toolRunGroup'
import { hasPendingSvg } from '../utils/svgFence'

const props = defineProps({
  message: {
    type: Object,
    required: true
  },
  /** 嵌在「奋力工作的记录」里：去掉外层左右 padding */
  compact: {
    type: Boolean,
    default: false
  },
  /** 归档过程正文：全部按未确认收尾（限高 + 灰字） */
  forceProcess: {
    type: Boolean,
    default: false
  },
  /** 当前轮：连续工具收成折叠。归档进奋力工作后不要开 */
  groupTools: {
    type: Boolean,
    default: false
  }
})

function isBlankText (content) {
  return !content || !String(content).replace(/\s/g, '')
}

const messageSegments = computed(() => {
  if (props.message.segments && props.message.segments.length > 0) {
    return props.message.segments.filter((s) => {
      if (!s || s.type === 'todoList') return false
      if (s.type === 'text' && isBlankText(s.content)) return false
      return true
    })
  }
  if (!props.message.content) return []
  return [{ type: 'text', content: props.message.content }]
})

const displaySegments = computed(() => {
  if (!props.groupTools) return messageSegments.value
  return groupToolRuns(messageSegments.value)
})

/** 最后一个工具卡下标；没有工具则为 -1。其前的正文都限高 */
const lastToolIndex = computed(() => {
  const segs = messageSegments.value
  for (let i = segs.length - 1; i >= 0; i--) {
    if (segs[i].type === 'toolCall') return i
  }
  return -1
})

function isClampedText (segment, index) {
  if (props.forceProcess) return true
  if (props.groupTools) return !!segment.clamped
  // 仅当后面已经出现工具调用，才把这段改成过程灰字；流式尾段保持终稿字体
  return lastToolIndex.value > index
}

/**
 * 只闪当前最后一个还在跑的折叠栏。
 * 正文已经往下写、且不是半截 SVG 时，前面的思考和工具不再闪。
 * 收组只闪组标题，组里的条目不单独闪。
 */
const liveFoldIndex = computed(() => {
  if (!props.message.isStreaming) return -1
  const segs = displaySegments.value
  for (let i = segs.length - 1; i >= 0; i--) {
    const seg = segs[i]
    if (!seg) continue
    if (seg.type === 'text') {
      if (hasPendingSvg(seg.content)) return i
      return -1
    }
    if (seg.type === 'thinking') {
      if (seg.isComplete === false) return i
      return -1
    }
    if (seg.type === 'toolCall' || seg.type === 'toolRun') return i
  }
  return -1
})

function isLiveFold (index) {
  return liveFoldIndex.value === index
}

function segmentKey (segment, index) {
  if (segment.type === 'toolRun') return toolRunKey(segment, index)
  if (segment.type === 'toolCall') return `tool-${segment.startIndex}`
  if (segment.type === 'thinking') return `thinking-${segment.startIndex ?? index}`
  return `text-${index}`
}

function endsWithCompletedTool (segs) {
  const last = segs.length ? segs[segs.length - 1] : null
  if (!last) return false
  if (last.type === 'toolCall' && last.isComplete) return true
  if (last.type === 'toolRun') {
    const inner = last.segments || []
    const tail = inner.length ? inner[inner.length - 1] : null
    return !!(tail && tail.type === 'toolCall' && tail.isComplete)
  }
  return false
}

// 工具卡已出齐后不再在卡后挂加载点（整轮仍 isStreaming 时的误导）
const showStreamingSpinner = computed(() => {
  if (!props.message.isStreaming) return false
  if (endsWithCompletedTool(displaySegments.value)) return false
  return true
})
</script>

<style scoped>
.system-message {
  display: flex;
  justify-content: flex-start;
  min-width: 0;
  max-width: 100%;
  width: 100%;
  margin-bottom: 4px;
}

.system-message--hint {
  justify-content: center;
}

.system-message--compact .message-content {
  padding: 0;
}

.hint-text {
  padding: 4px 14px 8px;
  font-size: 14px;
  line-height: 1.5;
  color: #999;
  text-align: center;
}

.message-content {
  min-width: 0;
  max-width: 100%;
  width: 100%;
  box-sizing: border-box;
  background-color: transparent;
  color: #333;
  padding: 10px 14px;
  word-wrap: break-word;
}

.message-text {
  min-width: 0;
  max-width: 100%;
  font-family: "Segoe UI", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif;
  font-size: 14px;
  font-weight: 500;
  line-height: 1.8;
}

.message-text :deep(p) {
  margin: 0 0 8px 0;
}

.message-text :deep(.text-segment-inner p:last-child) {
  margin-bottom: 0;
}

.message-text :deep(p:empty),
.message-text :deep(p:has(> br:only-child)) {
  display: none;
}

/* 工具卡与限高盒紧贴，避免 4px margin 叠出缝 */
.message-text :deep(.tool-call-box) {
  margin-top: 0;
  margin-bottom: 0;
}

/* 行内 `code`：字形与正文一致，只靠浅灰底提示 */
.message-text :deep(code) {
  font-family: inherit;
  font-size: inherit;
  font-weight: inherit;
  line-height: inherit;
  color: inherit;
  background-color: #ececec;
  padding: 0 4px;
  border-radius: 3px;
}

.message-text :deep(pre) {
  background-color: #f5f5f5;
  padding: 10px;
  border-radius: 4px;
  overflow-x: auto;
  margin: 8px 0;
  font-family: Consolas, "Courier New", monospace;
  font-size: 13px;
  font-weight: 400;
}

.message-text :deep(pre code) {
  background-color: transparent;
  padding: 0;
  font-family: inherit;
  font-size: inherit;
  font-weight: inherit;
}

.streaming-indicator {
  margin-top: 8px;
  display: flex;
  align-items: center;
}

.streaming-spin {
  width: 16px;
  height: 16px;
  display: block;
  animation: streaming-spin 1.6s linear infinite;
}

@keyframes streaming-spin {
  to { transform: rotate(360deg); }
}
</style>
