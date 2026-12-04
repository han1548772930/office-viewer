<script setup lang="ts">
import { Button, Collapse, Modal } from 'antdv-next'
import notice from '../../../third_party/onlyoffice-csv-separator/NOTICE?raw'
import license from '../../../third_party/onlyoffice-csv-separator/LICENSE?raw'
import attribution from '../../../third_party/onlyoffice-csv-separator/ATTRIBUTION?raw'
import xmlNotice from '../../../third_party/onlyoffice-xml-data/NOTICE?raw'
import externalLinksNotice from '../../../third_party/onlyoffice-external-links/NOTICE?raw'
import externalLinksWebLicense from '../../../third_party/onlyoffice-external-links/WEB_APPS_LICENSE?raw'
import spellingNotice from '../../../third_party/onlyoffice-document-spelling/NOTICE?raw'

defineProps<{ open: boolean }>()
const emit = defineEmits<{ 'update:open': [value: boolean] }>()
const items = [{ key: 'source', label: '来源与修改说明 / Source and modifications', content: notice },
  { key: 'xml-source', label: 'XML 导入来源与修改 / XML source and modifications', content: xmlNotice },
  { key: 'external-links-source', label: '工作簿链接来源与修改 / Workbook links source and modifications', content: externalLinksNotice },
  { key: 'spelling-source', label: '拼写引擎与词典 / Spelling engine and dictionaries', content: spellingNotice },
  { key: 'web-license', label: 'ONLYOFFICE Web Apps 许可证与附加条款 / License and additional terms', content: externalLinksWebLicense },
  { key: 'attribution', label: '原作者与来源 / Attribution', content: attribution },
  { key: 'license', label: 'AGPLv3 许可证 / License', content: license }]
</script>

<template>
  <Modal :open="open" title="开源声明 / Open source notices" :width="760" @cancel="emit('update:open', false)">
    <p>CSV 分隔符声明识别、XML 工作簿导入和工作簿外链含 ONLYOFFICE 移植或适配代码。原作者：Ascensio System SIA。相关代码按附带的 AGPLv3 及适用附加条款提供，不提供担保。拼写引擎及词典的独立条款见下方。</p>
    <Button type="link" href="https://github.com/cryptpad/onlyoffice-x2t-wasm/blob/17bd0351dd86be42e98382086938e18969a4e7ab/core/OOXML/Binary/Sheets/Reader/CSVReader.cpp" target="_blank" rel="noopener noreferrer">查看原始源码 / Original source</Button>
    <Button type="link" href="https://github.com/cryptpad/onlyoffice-x2t-wasm/tree/17bd0351dd86be42e98382086938e18969a4e7ab/core/OOXML/Binary/Sheets/Reader/XMLReader" target="_blank" rel="noopener noreferrer">XML 导入原始源码</Button>
    <Collapse :items="items" :default-active-key="['source']">
      <template #contentRender="{ item }"><pre class="legal-notice-text">{{ item.content }}</pre></template>
    </Collapse>
    <template #footer><Button type="primary" @click="emit('update:open', false)">关闭 / Close</Button></template>
  </Modal>
</template>

<style scoped>
.legal-notice-text { max-height: 45vh; overflow: auto; white-space: pre-wrap; overflow-wrap: anywhere; font: inherit; margin: 0; }
</style>
