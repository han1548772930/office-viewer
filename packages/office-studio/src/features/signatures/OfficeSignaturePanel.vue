<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, Descriptions, DescriptionsItem, Divider, Empty, Form, FormItem, Input, InputNumber, Select, Space, Spin, Tag, Upload } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { officeSignatureStore } from './office-signature-store.ts'
import { officeSignaturePrivateKeyBytes } from './office-signature-key-input.ts'
import { OFFICE_CRL_COUNT_LIMIT, OFFICE_CRL_FILE_LIMIT, OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT } from './office-signature-types.ts'
import { OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT, OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT } from './office-signature-external-references.ts'

const props = defineProps<{ studio: OfficeStudio; unitId: string }>()
const store = officeSignatureStore(props.studio.pinia)
const model = computed(() => props.studio.getWorkbookModel(props.unitId) ?? props.studio.getDocumentModel(props.unitId))
const source = computed(() => model.value?.nativeSignature)
const state = computed(() => store.units[props.unitId])
const currentReport = computed(() => state.value?.packageSha256 === source.value?.packageSha256)
const certificate = shallowRef<File>(), privateKey = shallowRef<File>()
const trustedCertificate = shallowRef<File>(), trustedTimestampCertificate = shallowRef<File>(), revocationFiles = shallowRef<File[]>([])
const revocationIssuerCertificate = shallowRef<File>()
const ocspFiles = shallowRef<File[]>([])
const externalReferenceFiles = shallowRef(new Map<string, File>())
const requireRevocation = ref(false)
const ocspResponderUrl = ref('')
const timestampAuthorityUrl = ref('')
const archiveAuthorityUrl = ref('')
const purpose = ref(''), algorithm = ref('http://www.w3.org/2001/04/xmldsig-more#rsa-sha256')
const password = ref('')
const keyFormat = ref<'pkcs8' | 'pkcs12'>('pkcs8'), keyNumber = ref(1)
const error = ref(''), pending = ref(false), selected = ref<string>()
let controller: AbortController | undefined, disposed = false
const busy = computed(() => pending.value || state.value?.busy)
const permissions = computed(() => {
  const allowed = (action: 'add' | 'remove' | 'archive') => { try { props.studio.assertNativeSignatureWriteAllowed(props.unitId, action); return true } catch { return false } }
  return { add: allowed('add'), remove: allowed('remove'), archive: allowed('archive') }
})
const reports = computed(() => currentReport.value ? state.value?.signatures ?? [] : [])
const report = computed(() => reports.value.find(item => item.partName === selected.value) ?? reports.value[0])
const externalReferenceUris = computed(() => [...new Set([
  ...(report.value?.missingExternalReferences ?? []),
  ...externalReferenceFiles.value.keys(),
])])
watch(() => props.unitId, () => {
  controller?.abort()
  externalReferenceFiles.value = new Map()
}, { flush: 'sync' })
const labels = { valid: '有效且受信任', invalid: '无效', untrusted: '签名完整，证书未受信任', unsupported: '算法或证书条件暂未支持' }
const revocationLabels = { notChecked: '未检查', good: '没有发现吊销', revoked: '已吊销', unknown: '无法确认' }
const timestampLabels = { notVerified: '未验证', trusted: '已验证', untrusted: '颁发者未受信任', invalid: '无效', unsupported: '格式或算法暂未支持' }
const validationReferenceLabels = { matched: '摘要匹配', unresolved: '缺少匹配的证书或吊销证据', invalid: '引用损坏', unsupported: '格式或算法暂未支持' }
const validationTimeLabels = { signatureAndReferences: '签名及证据时间戳', references: '证据引用时间戳', archive: '归档时间戳' }
const algorithms = [
  { label: 'RSA / SHA-256', value: 'http://www.w3.org/2001/04/xmldsig-more#rsa-sha256' },
  { label: 'RSA-PSS / SHA-256', value: 'http://www.w3.org/2007/05/xmldsig-more#sha256-rsa-MGF1' },
  { label: 'ECDSA / SHA-256', value: 'http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256' },
  { label: 'ECDSA / SHA-384', value: 'http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384' },
  { label: 'ECDSA / SHA-512', value: 'http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512' },
]
function choose(file: File, kind: 'certificate' | 'key' | 'trusted' | 'tsa' | 'crl' | 'crlIssuer' | 'ocsp') {
  const maximum = kind === 'crl' ? OFFICE_CRL_FILE_LIMIT
    : kind === 'ocsp' ? OFFICE_OCSP_RESPONSE_LIMIT : kind === 'key' && keyFormat.value === 'pkcs12' ? 1024 * 1024 : 256 * 1024
  if (!file.size || file.size > maximum) { error.value = `文件为空或超过 ${maximum / 1024} KiB。`; return Upload.LIST_IGNORE }
  if (kind === 'crl' && revocationFiles.value.length >= OFFICE_CRL_COUNT_LIMIT) {
    error.value = `最多可选 ${OFFICE_CRL_COUNT_LIMIT} 份吊销列表。`; return Upload.LIST_IGNORE
  }
  if (kind === 'ocsp' && ocspFiles.value.length >= OFFICE_OCSP_COUNT_LIMIT) {
    error.value = `最多可选 ${OFFICE_OCSP_COUNT_LIMIT} 份 OCSP 回执。`; return Upload.LIST_IGNORE
  }
  if (kind === 'certificate') certificate.value = file
  else if (kind === 'trusted') trustedCertificate.value = file
  else if (kind === 'tsa') trustedTimestampCertificate.value = file
  else if (kind === 'crlIssuer') revocationIssuerCertificate.value = file
  else if (kind === 'crl') revocationFiles.value = [...revocationFiles.value, file]
  else if (kind === 'ocsp') ocspFiles.value = [...ocspFiles.value, file]
  else privateKey.value = file
  error.value = ''; return Upload.LIST_IGNORE
}
function setExternalReference(uri: string, file?: File) {
  const files = new Map(externalReferenceFiles.value)
  if (file) files.set(uri, file)
  else files.delete(uri)
  const size = [...files.values()].reduce((total, value) => total + value.size, 0)
  if (files.size > OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT || size > OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT) {
    error.value = `包外引用最多可选 ${OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT} 份文件，总大小不超过 ${OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT / 1024 / 1024} MiB。`
  } else {
    externalReferenceFiles.value = files
    error.value = ''
  }
  return Upload.LIST_IGNORE
}
async function readVerificationSources(signal: AbortSignal) {
  const selectedReferences = [...externalReferenceFiles.value]
  const trustedCertificates = trustedCertificate.value ? [new Uint8Array(await trustedCertificate.value.arrayBuffer())] : undefined
  signal.throwIfAborted()
  const trustedTimestampCertificates = trustedTimestampCertificate.value ? [new Uint8Array(await trustedTimestampCertificate.value.arrayBuffer())] : undefined
  signal.throwIfAborted()
  const revocationIssuerCertificates = revocationIssuerCertificate.value ? [new Uint8Array(await revocationIssuerCertificate.value.arrayBuffer())] : undefined
  const readFiles = async (files: readonly File[]): Promise<Uint8Array[]> => {
    const results: Uint8Array[] = []
    for (const file of files) {
      signal.throwIfAborted()
      results.push(new Uint8Array(await file.arrayBuffer()))
    }
    signal.throwIfAborted()
    return results
  }
  const revocationLists = await readFiles(revocationFiles.value), ocspResponses = await readFiles(ocspFiles.value)
  const externalBytes = await readFiles(selectedReferences.map(([, file]) => file))
  const externalReferences = selectedReferences.map(([uri], index) => ({ uri, bytes: externalBytes[index]! }))
  return { trustedCertificates, trustedTimestampCertificates, revocationIssuerCertificates, revocationLists, ocspResponses, externalReferences,
    ocspResponderUrl: ocspResponderUrl.value.trim() || undefined, requireRevocation: requireRevocation.value }
}
async function run(action: 'verify' | 'sign' | 'remove' | 'remove-all' | 'archive') {
  if (busy.value) return
  const task = new AbortController(); controller = task; pending.value = true; error.value = ''
  const unitId = props.unitId, studio = props.studio
  let raw: Uint8Array | undefined, key: Uint8Array | undefined
  let passwordBytes: Uint8Array | undefined
  try {
    if (action === 'verify') {
      const sources = await readVerificationSources(task.signal)
      await studio.verifyOfficeSignatures(unitId, { signal: task.signal, ...sources })
    }
    else if (action === 'archive') {
      const partName = report.value?.partName, timestampAuthorityUrl = archiveAuthorityUrl.value.trim()
      const original = source.value
      if (!partName || !timestampAuthorityUrl || !original?.partNames.includes(partName)) {
        throw new Error('请选择已有签名并填写归档时间戳服务地址。')
      }
      studio.assertNativeSignatureWriteAllowed(unitId, 'archive')
      const sources = await readVerificationSources(task.signal)
      if (source.value?.packageSha256 !== original.packageSha256) throw new Error('签名文件已改变，请重新验证。')
      await studio.archiveOfficeSignature(unitId, { partName, timestampAuthorityUrl }, { signal: task.signal, ...sources })
    } else if (action === 'sign') {
      if (!privateKey.value || keyFormat.value !== 'pkcs12' && !certificate.value) throw new Error('请选择签名密钥及相应证书。')
      studio.assertNativeSignatureWriteAllowed(unitId, 'add')
      const format = keyFormat.value, keyIndex = keyNumber.value - 1
      const selectedFile = privateKey.value
      const tsa = timestampAuthorityUrl.value.trim() || undefined
      const sources = await readVerificationSources(task.signal)
      const certificates = format === 'pkcs12' ? undefined : new Uint8Array(await certificate.value!.arrayBuffer())
      task.signal.throwIfAborted()
      raw = new Uint8Array(await selectedFile.arrayBuffer()); task.signal.throwIfAborted()
      key = format === 'pkcs12' ? raw : officeSignaturePrivateKeyBytes(raw)
      passwordBytes = new TextEncoder().encode(password.value); password.value = ''
      await studio.addOfficeSignature(unitId, { certificates, privateKey: key, privateKeyPassword: passwordBytes, keyFormat: format,
        pkcs12KeyIndex: format === 'pkcs12' ? keyIndex : undefined, purpose: purpose.value, signatureAlgorithm: algorithm.value,
        timestampAuthorityUrl: tsa }, { signal: task.signal, ...sources })
      if (!disposed) { privateKey.value = undefined; certificate.value = undefined }
    } else await studio.removeOfficeSignatures(unitId, action === 'remove' && report.value ? [report.value.partName] : undefined, { signal: task.signal })
  } catch (failure) {
    if (!disposed && !task.signal.aborted) error.value = failure instanceof Error ? failure.message : String(failure)
  } finally {
    key?.fill(0); raw?.fill(0); passwordBytes?.fill(0)
    if (controller === task) { controller = undefined; pending.value = false }
  }
}
onBeforeUnmount(() => {
  disposed = true; controller?.abort(); privateKey.value = undefined; certificate.value = undefined; password.value = ''
  trustedCertificate.value = undefined; trustedTimestampCertificate.value = undefined; revocationIssuerCertificate.value = undefined; revocationFiles.value = []
  ocspFiles.value = []
  externalReferenceFiles.value = new Map()
})
const date = (seconds: number) => new Date(seconds * 1000).toLocaleString()
</script>
<template>
  <div class="office-signature-panel">
    <Alert v-if="error" type="error" show-icon :title="error" />
    <Alert v-if="source?.graphErrors.length" type="error" show-icon title="签名关系损坏" :description="source.graphErrors.join('；')" />
    <Form v-if="source || timestampAuthorityUrl.trim()" layout="vertical" :disabled="busy">
      <FormItem label="信任锚（DER 或 PEM）" name="trustedCertificate">
        <Space wrap>
          <Upload accept=".cer,.crt,.der,.pem" :file-list="[]" :before-upload="file => choose(file, 'trusted')" :disabled="busy"><Button :disabled="busy">选择信任锚</Button></Upload>
          <Button v-if="trustedCertificate" type="link" @click="trustedCertificate = undefined">清除</Button>
        </Space>
        {{ trustedCertificate?.name }}
      </FormItem>
      <FormItem label="证书吊销列表（DER 或 PEM）" name="revocationLists">
        <Space wrap>
          <Upload multiple accept=".crl,.der,.pem" :file-list="[]" :before-upload="file => choose(file, 'crl')" :disabled="busy"><Button :disabled="busy">选择 CRL</Button></Upload>
          <Button v-if="revocationFiles.length" type="link" @click="revocationFiles = []">清除</Button>
        </Space>
        {{ revocationFiles.map(file => file.name).join('、') }}
      </FormItem>
      <FormItem label="OCSP 回执（DER）" name="ocspResponses">
        <Space wrap>
          <Upload multiple accept=".ocsp,.rsp,.der" :file-list="[]" :before-upload="file => choose(file, 'ocsp')" :disabled="busy"><Button :disabled="busy">选择 OCSP 回执</Button></Upload>
          <Button v-if="ocspFiles.length" type="link" @click="ocspFiles = []">清除</Button>
        </Space>
        {{ ocspFiles.map(file => file.name).join('、') }}
      </FormItem>
      <FormItem label="OCSP 响应地址" name="ocspResponderUrl"><Input v-model:value="ocspResponderUrl" type="url" :maxlength="2048" /></FormItem>
      <FormItem label="时间戳颁发者信任锚（DER 或 PEM）" name="trustedTimestampCertificate">
        <Space wrap>
          <Upload accept=".cer,.crt,.der,.pem" :file-list="[]" :before-upload="file => choose(file, 'tsa')" :disabled="busy"><Button :disabled="busy">选择信任锚</Button></Upload>
          <Button v-if="trustedTimestampCertificate" type="link" @click="trustedTimestampCertificate = undefined">清除</Button>
        </Space>
        {{ trustedTimestampCertificate?.name }}
      </FormItem>
      <FormItem label="吊销证据签发者证书（DER 或 PEM）" name="revocationIssuerCertificate">
        <Space wrap>
          <Upload accept=".cer,.crt,.der,.pem" :file-list="[]" :before-upload="file => choose(file, 'crlIssuer')" :disabled="busy"><Button :disabled="busy">选择证书</Button></Upload>
          <Button v-if="revocationIssuerCertificate" type="link" @click="revocationIssuerCertificate = undefined">清除</Button>
        </Space>
        {{ revocationIssuerCertificate?.name }}
      </FormItem>
      <FormItem name="requireRevocation"><Checkbox v-model:checked="requireRevocation">要求证书链通过吊销检查</Checkbox></FormItem>
      <FormItem v-for="uri in externalReferenceUris" :key="uri" label="包外签名引用" :extra="uri">
        <Space wrap>
          <Upload :file-list="[]" :before-upload="file => setExternalReference(uri, file)" :disabled="busy">
            <Button :disabled="busy">{{ externalReferenceFiles.has(uri) ? '更换文件' : '选择文件' }}</Button>
          </Upload>
          <Button v-if="externalReferenceFiles.has(uri)" type="link" @click="setExternalReference(uri)">清除</Button>
          <span>{{ externalReferenceFiles.get(uri)?.name }}</span>
        </Space>
      </FormItem>
    </Form>
    <Space wrap>
      <Button :disabled="busy" @click="run('verify')">验证签名</Button>
      <Button danger :disabled="busy || !permissions.remove || !source || (!source.partNames.length && !source.graphErrors.length)" @click="run('remove-all')">移除全部签名并允许编辑</Button>
      <Button v-if="pending" @click="controller?.abort()">取消</Button>
    </Space>
    <Spin v-if="busy" :tip="state?.progress?.message ?? '正在处理数字签名'" />
    <Alert v-if="state && !busy && !currentReport" type="info" title="内容或签名来源已变化，请重新验证。" />
    <Empty v-if="!busy && !reports.length" description="尚无签名验证结果" />
    <template v-if="reports.length">
      <Form layout="vertical">
        <FormItem label="签名" name="signature"><Select v-model:value="selected" :placeholder="reports[0]?.partName" :options="reports.map(item => ({ value: item.partName, label: item.certificates[item.signerCertificateIndex ?? 0]?.subject ?? item.partName }))" /></FormItem>
      </Form>
      <template v-if="report">
        <Tag :color="report.status === 'valid' ? 'success' : report.status === 'invalid' ? 'error' : 'warning'">{{ labels[report.status] }}</Tag>
        <Descriptions :column="1" size="small" bordered>
          <DescriptionsItem label="签署目的">{{ report.purpose || '未填写' }}</DescriptionsItem>
          <DescriptionsItem label="签署时间">{{ report.signingTime || '未提供' }}</DescriptionsItem>
          <DescriptionsItem label="验证时间">{{ report.verifiedAt }}</DescriptionsItem>
          <DescriptionsItem label="内容完整性">{{ report.integrityValid && report.coverageComplete ? '引用与内容覆盖检查通过' : '未通过' }}</DescriptionsItem>
          <DescriptionsItem label="可信时间戳">{{ report.trustedTimestamp ?? timestampLabels[report.timestampTrust] }}</DescriptionsItem>
          <DescriptionsItem v-if="report.validationReferences" label="长期验证证据引用">{{ validationReferenceLabels[report.validationReferences] }}</DescriptionsItem>
          <DescriptionsItem v-for="(stamp, index) in report.validationTimestamps" :key="index"
            :label="validationTimeLabels[stamp.kind]">
            {{ stamp.time ?? timestampLabels[stamp.trust] }}{{ stamp.authority ? ` · ${stamp.authority}` : '' }}
          </DescriptionsItem>
          <DescriptionsItem v-if="report.timestampAuthority" label="时间戳颁发者">{{ report.timestampAuthority }}</DescriptionsItem>
          <DescriptionsItem label="证书吊销状态">{{ revocationLabels[report.revocation] }}</DescriptionsItem>
        </Descriptions>
        <Descriptions v-for="(cert, index) in report.certificates" :key="cert.fingerprintSha256" :title="`证书 ${index + 1}`" :column="1" size="small" bordered>
          <DescriptionsItem label="主体">{{ cert.subject }}</DescriptionsItem><DescriptionsItem label="颁发者">{{ cert.issuer }}</DescriptionsItem>
          <DescriptionsItem label="有效期">{{ date(cert.notBefore) }} — {{ date(cert.notAfter) }}</DescriptionsItem>
          <DescriptionsItem label="SHA-256 指纹">{{ cert.fingerprintSha256 }}</DescriptionsItem>
        </Descriptions>
        <Alert v-if="report.errors.length" type="warning" :title="report.errors.join('；')" />
        <Form v-if="permissions.archive && report.integrityValid && report.coverageComplete && report.cryptographicValid === true"
          layout="vertical" :disabled="busy">
          <FormItem label="归档时间戳服务地址" name="archiveAuthorityUrl">
            <Input v-model:value="archiveAuthorityUrl" type="url" :maxlength="2048" />
          </FormItem>
          <Button :disabled="busy || !archiveAuthorityUrl.trim() || !trustedTimestampCertificate" @click="run('archive')">
            {{ report.validationTimestamps?.some(stamp => stamp.kind === 'archive') ? '续签归档时间戳' : '添加归档时间戳' }}
          </Button>
        </Form>
        <Button danger :disabled="busy || !permissions.remove" @click="run('remove')">移除此签名</Button>
      </template>
    </template>
    <Divider>添加数字签名</Divider>
    <Form layout="vertical" :disabled="busy || !permissions.add">
      <FormItem label="密钥格式" name="keyFormat"><Select v-model:value="keyFormat" :options="[{ value: 'pkcs8', label: '证书与 PKCS8 私钥' }, { value: 'pkcs12', label: 'PFX / PKCS12 证书包' }]" @change="privateKey = undefined; password = ''" /></FormItem>
      <FormItem v-if="keyFormat === 'pkcs8'" label="证书（DER 或 PEM）" name="certificate"><Upload accept=".cer,.crt,.der,.pem" :file-list="[]" :before-upload="file => choose(file, 'certificate')" :disabled="busy || !permissions.add"><Button :disabled="busy || !permissions.add">选择证书</Button></Upload> {{ certificate?.name }}</FormItem>
      <FormItem :label="keyFormat === 'pkcs12' ? '证书包（PFX / PKCS12）' : '私钥（PKCS8）'" name="privateKey"><Upload :accept="keyFormat === 'pkcs12' ? '.pfx,.p12' : '.p8,.pk8,.der,.pem,.key'" :file-list="[]" :before-upload="file => choose(file, 'key')" :disabled="busy || !permissions.add"><Button :disabled="busy || !permissions.add">选择文件</Button></Upload> {{ privateKey?.name }}</FormItem>
      <FormItem v-if="keyFormat === 'pkcs12'" label="签名密钥序号" name="keyNumber" extra="含多个私钥时选择对应序号，默认使用第一个。"><InputNumber v-model:value="keyNumber" :min="1" :max="16" :precision="0" /></FormItem>
      <FormItem label="签名算法" name="algorithm"><Select v-model:value="algorithm" :options="algorithms" /></FormItem>
      <FormItem label="私钥密码（加密文件）" name="password"><Input.Password v-model:value="password" autocomplete="off" :maxlength="1024" /></FormItem>
      <FormItem label="签署目的" name="purpose"><Input v-model:value="purpose" :maxlength="2048" /></FormItem>
      <FormItem label="时间戳服务地址" name="timestampAuthorityUrl"><Input v-model:value="timestampAuthorityUrl" type="url" :maxlength="2048" /></FormItem>
      <Button type="primary" :disabled="busy || !permissions.add || !privateKey || keyFormat === 'pkcs8' && !certificate
        || !!timestampAuthorityUrl.trim() && !trustedTimestampCertificate" @click="run('sign')">签署文件</Button>
    </Form>
  </div>
</template>
<style scoped>
.office-signature-panel { display: flex; flex-direction: column; gap: 12px; overflow-wrap: anywhere; }
</style>
