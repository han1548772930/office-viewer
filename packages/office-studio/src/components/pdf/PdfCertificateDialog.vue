<script setup lang="ts">
import { Alert, Descriptions, DescriptionsItem, Empty, Modal, Spin, Tag } from 'antdv-next'
import { ref, shallowRef, watch } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfNativeSignatureReport } from '../../features/pdf/pdf-native-client.ts'

const props = defineProps<{ request?: Readonly<{ pdf: FPdf; revision: number }> }>()
const emit = defineEmits<{ close: []; closed: [] }>()
const reports = shallowRef<readonly PdfNativeSignatureReport[]>([])
const busy = ref(false)
const error = ref('')
const statuses = {
  valid: { title: '签名字节与公钥校验通过', color: 'green' },
  modified: { title: '签署后产生了新修订', color: 'orange' },
  invalid: { title: '签名校验失败', color: 'red' },
  unsupported: { title: '签名格式无法校验', color: 'default' },
}
const trust = { authorityPinned: '证书链已连接到宿主指定的颁发机构（未检查吊销与可信时间）', pinned: '签署证书与宿主指纹一致（未检查证书链与吊销）', untrusted: '未建立证书信任', invalid: '证书无效', unsupported: '证书格式无法校验', notEvaluated: '证书信任尚未校验' }

watch(() => props.request, (request, _previous, cleanup) => {
  reports.value = []
  error.value = ''
  busy.value = !!request
  if (!request) return
  const controller = new AbortController()
  cleanup(() => controller.abort())
  void request.pdf.getDigitalSignaturesAsync({ signal: controller.signal }).then(values => {
    if (!controller.signal.aborted && request.pdf.getRevision() === request.revision) reports.value = values
  }).catch(reason => {
    if (!controller.signal.aborted) error.value = reason instanceof Error ? reason.message : 'PDF 签名检查失败。'
  }).finally(() => { if (!controller.signal.aborted) busy.value = false })
}, { immediate: true })
</script>

<template>
  <Modal :open="!!request" title="PDF 数字签名" :width="620" :footer="null"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" @cancel="emit('close')">
    <div class="pdf-certificate-report" aria-live="polite" :aria-busy="busy">
      <Spin v-if="busy" tip="正在检查原始文件中的签名" />
      <Alert v-else-if="error" :title="error" type="error" show-icon />
      <Empty v-else-if="!reports.length" description="原始文件没有证书签名" />
      <Descriptions v-for="item in reports" :key="item.id" :title="item.fieldName || 'PDF 签名'" :column="1" size="small" bordered>
        <DescriptionsItem label="校验结果"><Tag :color="statuses[item.status].color">{{ statuses[item.status].title }}</Tag></DescriptionsItem>
        <DescriptionsItem label="信任状态">{{ trust[item.trust] }}</DescriptionsItem>
        <DescriptionsItem v-if="item.signerName || item.certSubject" label="签署人">{{ item.signerName || item.certSubject }}</DescriptionsItem>
        <DescriptionsItem v-if="item.certIssuer" label="颁发者">{{ item.certIssuer }}</DescriptionsItem>
        <template v-if="item.certificate">
          <DescriptionsItem label="证书 SHA-256">{{ item.certificate.fingerprintSha256 }}</DescriptionsItem>
          <DescriptionsItem label="证书有效期">{{ new Date(item.certificate.notBefore * 1000).toLocaleString() }} – {{ new Date(item.certificate.notAfter * 1000).toLocaleString() }}</DescriptionsItem>
        </template>
        <DescriptionsItem v-if="item.trust === 'authorityPinned'" label="颁发机构 SHA-256">{{ item.authorityFingerprint }}</DescriptionsItem>
        <DescriptionsItem v-if="item.signingTime" label="签署时间">{{ item.signingTime }}</DescriptionsItem>
        <DescriptionsItem v-if="item.detail" label="详情">{{ item.detail }}</DescriptionsItem>
      </Descriptions>
    </div>
  </Modal>
</template>

<style scoped>
.pdf-certificate-report { display: grid; gap: 12px; max-height: 65vh; overflow: auto; overflow-wrap: anywhere; }
</style>
