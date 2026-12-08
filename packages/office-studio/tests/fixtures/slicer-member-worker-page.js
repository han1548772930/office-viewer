import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createSlicerMemberWorkerRuntime } from './slicer-member-worker-runtime.js'

window.slicerMemberWorkerFixture = createSlicerMemberWorkerRuntime()
document.querySelector('#status').textContent = 'ready'
