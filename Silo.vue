<template>
  <div class="silo-page">
    <!-- Page Header -->
    <div class="silo-header">
      <div class="header-left">
        <!-- <div class="header-icon">
          <i class="ki-duotone ki-cube-2 fs-1">
            <span class="path1"></span>
            <span class="path2"></span>
            <span class="path3"></span>
          </i>
        </div> -->
        <div>
          <h1 class="page-title">Silo</h1>
          <p class="page-subtitle">Equipment Licensing &amp; Permit Registry</p>
          <p class="page-subtitle">Surat Izin Layak Operasi</p>
        </div>
        <!-- search bar -->
        <div class="search-bar">
          <el-input v-model="search" placeholder="Search" @input="onSearch" />
        </div>
      </div>
      <div class="header-right">
        <div class="export-group">
          <!-- add new silo -->
           <!-- <button class="export-btn export-csv" @click="addnew" :disabled="loading">
            <i class="ki-duotone ki-plus-square fs-4">
              <span class="path1"></span>
              <span class="path2"></span>
            </i>
            Add New
          </button> -->
          <button
            type="button"
            class="btn btn-sm btn-primary fw-semibold d-flex align-items-center gap-2 px-4"
            data-bs-toggle="dropdown"
            style="border-radius: 8px; min-width: 115px"
          >
            <KTIcon icon-name="file-down" icon-class="fs-5" />
            Action
            <KTIcon icon-name="down" icon-class="fs-6 ms-auto" />
          </button>
          <div
            class="dropdown-menu dropdown-menu-end mt-3 shadow-lg border-0"
            style="min-width: 250px; border-radius: 12px"
          >
            <div
              class="dropdown-header fw-bold text-primary px-4 py-2 border-bottom"
              style="
                border-radius: 12px 12px 0 0;
                background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
              "
            >
              <KTIcon icon-name="file-down" icon-class="fs-3 me-2" />
              Options
            </div>

            <button
              type="button"
              class="dropdown-item d-flex align-items-center px-4 py-3"
              style="
                border-radius: 8px;
                margin: 4px 8px;
                width: calc(100% - 16px);
                transition: all 0.2s;
              "
              @click="addnew"
            >
              <div class="d-flex align-items-center w-100">
                <div class="bg-info bg-opacity-10 rounded-circle p-2 me-3">
                  <KTIcon icon-name="file-down" icon-class="fs-3 text-info" />
                </div>
                <div class="flex-grow-1">
                  <div class="fw-semibold text-dark">Add New</div>
                  <small class="text-muted">Add new silo</small>
                </div>
                <div class="bg-info bg-opacity-10 rounded px-2 py-1">
                  <small class="text-info fw-bold">form</small>
                </div>
              </div>
            </button>

            <button
              type="button"
              class="dropdown-item d-flex align-items-center px-4 py-3"
              style="
                border-radius: 8px;
                margin: 4px 8px;
                width: calc(100% - 16px);
                transition: all 0.2s;
              "
              @click="triggerFileUpload"
            >
              <div class="d-flex align-items-center w-100">
                <KTIcon icon-name="file-up" icon-class="fs-3 text-warning" />
                <div class="flex-grow-1">
                  <div class="fw-semibold text-dark">Import Excel</div>
                  <small class="text-muted">Upload Excel file to import data</small>
                </div>
                <div class="bg-warning bg-opacity-10 rounded px-2 py-1">
                  <small class="text-warning fw-bold">IMPORT</small>
                </div>
              </div>
            </button>

            <button
              type="button"
              class="dropdown-item d-flex align-items-center px-4 py-3"
              style="
                border-radius: 8px;
                margin: 4px 8px;
                width: calc(100% - 16px);
                transition: all 0.2s;
              "
              @click="exportCSV"
            >
              <div class="d-flex align-items-center w-100">
                <div class="bg-info bg-opacity-10 rounded-circle p-2 me-3">
                  <KTIcon icon-name="file-down" icon-class="fs-3 text-info" />
                </div>
                <div class="flex-grow-1">
                  <div class="fw-semibold text-dark">Export Budget</div>
                  <small class="text-muted">Download as CSV file</small>
                </div>
                <div class="bg-info bg-opacity-10 rounded px-2 py-1">
                  <small class="text-info fw-bold">CSV</small>
                </div>
              </div>
            </button>

            <button
              type="button"
              class="dropdown-item d-flex align-items-center px-4 py-3"
              style="
                border-radius: 8px;
                margin: 4px 8px;
                width: calc(100% - 16px);
                transition: all 0.2s;
              "
              @click="exportExcel"
            >
              <div class="d-flex align-items-center w-100">
                <div class="bg-success bg-opacity-10 rounded-circle p-2 me-3">
                  <KTIcon
                    icon-name="file-down"
                    icon-class="fs-3 text-success"
                  />
                </div>
                <div class="flex-grow-1">
                  <div class="fw-semibold text-dark">Export Budget</div>
                  <small class="text-muted">Download as Excel file</small>
                </div>
                <div class="bg-success bg-opacity-10 rounded px-2 py-1">
                  <small class="text-success fw-bold">EXCEL</small>
                </div>
              </div>
            </button>
          </div>

          <!-- Input file disembunyikan -->
          <input 
            type="file" 
            ref="fileInput" 
            accept=".xlsx, .xls" 
            style="display: none" 
            @change="handleFileUpload" 
          />

        </div>
      </div>
    </div>

    <!-- Add/Edit Silo Modal -->
    <el-dialog
      v-model="showAddModal"
      title="Silo Permit Form"
      width="500px"
      :before-close="closeModal"
    >
      <el-form
        :model="formData"
        ref="formRef"
        label-position="top"
        class="permit-form"
        >
        <!-- :rules="rules" -->
        <el-row :gutter="20">
          <el-col :span="12">
            <el-form-item label="Classification" prop="classification">
              <el-input v-model="formData.classification" placeholder="e.g. Pressure Vessel" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Permit Name" prop="permit_name">
              <el-input v-model="formData.permit_name" placeholder="e.g. Boiler Operating" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Sub" prop="sub">
              <el-input v-model="formData.sub" placeholder="e.g. Boiler Sub" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Brand" prop="brand">
              <el-input v-model="formData.brand" placeholder="e.g. Mitsubishi" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Class Code" prop="class_code">
              <el-input v-model="formData.class_code" placeholder="e.g. CL-001" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Class Sequence Code" prop="class_seq_code">
              <el-input v-model="formData.class_seq_code" placeholder="e.g. 001" />
            </el-form-item>
          </el-col>
        
          <!-- <el-col :span="12">
            <el-form-item label="License Sequence Number" prop="licen_seq_num">
              <el-input v-model="formData.licen_seq_num" placeholder="e.g. 12345" />
            </el-form-item>
          </el-col> -->
        
          <el-col :span="12">
            <el-form-item label="License Number" prop="licen_num">
              <el-input v-model="formData.licen_num" placeholder="e.g. LIC-2024-001" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Entity Number" prop="entity_num">
              <el-input v-model="formData.entity_num" placeholder="e.g. ENT-001" />
            </el-form-item>
          </el-col>
        
          <el-col :span="12">
            <el-form-item label="Serial Number" prop="serial_num">
              <el-input v-model="formData.serial_num" placeholder="e.g. SN-0001" />
            </el-form-item>
          </el-col>
          
          <el-col :span="12">
            <el-form-item label="Year" prop="year">
              <el-date-picker
              v-model="formData.year"
              type="year"
              placeholder="Select year"
              value-format="YYYY"
              style="width: 100%"
              />
            </el-form-item>
          </el-col>
          
          <el-col :span="12">
            <el-form-item label="Area" prop="area">
              <el-input v-model="formData.area" placeholder="e.g. Plant A" />
            </el-form-item>
          </el-col>
          
          <el-col :span="12">
            <el-form-item label="Last Inspect" prop="last_inspect">
              <el-date-picker
              v-model="formData.last_inspect"
              type="date"
              placeholder="Select date"
              value-format="YYYY-MM-DD"
              style="width: 100%"
              />
            </el-form-item>
          </el-col>
          
          <el-col :span="12">
            <el-form-item label="Expiry Date" prop="expiry_date">
              <el-date-picker
              v-model="formData.expiry_date"
              type="date"
              placeholder="Select date"
              value-format="YYYY-MM-DD"
              style="width: 100%"
              />
            </el-form-item>
          </el-col>
          

          <!-- upload file -->
          <el-col :span="12">
            <el-form-item label="Upload Certificate File">
              <el-upload
                v-if="formData.id"
                :action="`${apiBase()}/silo/upload-cert`"
                method="put"
                :data="{ silo_id: formData.id }"
                :on-success="handleUploadSuccess"
                :on-error="handleUploadError"
                :before-upload="beforeUpload"
                :show-file-list="false"
                accept=".pdf,.doc,.docx,.jpg,.png"
              >
                <el-button type="primary">Upload File</el-button>
              </el-upload>
              <div v-else style="color: #999; font-size: 12px;">
                Save silo first to enable file upload
              </div>
            </el-form-item>
          </el-col>

          <!-- file cert path -->
          <el-col :span="12">
            <el-form-item label="Certificate File Path">
              <div style="display: flex; gap: 10px; align-items: center;">
                <el-input
                  :model-value="formData.file_cert_path?.split('/').pop()"
                  placeholder="Path will be set after upload"
                  readonly
                  style="flex: 1;"
                />
                <el-button
                  v-if="formData.file_cert_path"
                  type="primary"
                  @click="downloadFile"
                >
                  Download
                </el-button>
              </div>
            </el-form-item>
          </el-col>

        </el-row>
      </el-form>
      
      <template #footer>
        <span class="dialog-footer">
          <div v-if="formData.id" style="float: left">
            <el-button type="danger" @click="deleteSilo">Delete Silo</el-button>
          </div>
          <el-button @click="closeModal">Cancel</el-button>
          <el-button type="primary" @click="submitSilo">Save Silo</el-button>
        </span>
      </template>
    </el-dialog>

     

    <!-- Stats Bar -->
    <div class="stats-bar">
      <div class="stat-item">
        <span class="stat-value">{{ totalRows }}</span>
        <span class="stat-label">Total Records</span>
      </div>
      <div class="stat-divider"></div>
      <div class="stat-item">
        <span class="stat-value">{{ activePermits }}</span>
        <span class="stat-label">Active Permits</span>
      </div>
      <div class="stat-divider"></div>
      <div class="stat-item">
        <span class="stat-value">{{ expiringSoon }}</span>
        <span class="stat-label">Expiring Soon</span>
      </div>
      <div class="stat-divider"></div>
      <div class="stat-item">
        <span class="stat-value">{{ uniqueClasses }}</span>
        <span class="stat-label">Classifications</span>
      </div>
    </div>

    <!-- belah jadi 2, 1 pie chart di kiri, 1 bar chart di kanan -->
      <div class="charts-container">
        <div class="chart-item">
          <div ref="pieChart" class="chart"></div>
        </div>
        <div class="chart-item">
          <div ref="barChart" class="chart"></div>
        </div>
      </div>

    <!-- AG-Grid Table -->
    <div class="grid-wrapper">
      <!-- Loading Overlay -->
      <div v-if="loading" class="loading-overlay">
        <div class="spinner"></div>
        <span>Loading data...</span>
      </div>

      <!-- Error State -->
      <div v-if="error" class="error-state">
        <i class="ki-duotone ki-cross-circle fs-2x text-danger">
          <span class="path1"></span>
          <span class="path2"></span>
        </i>
        <p>{{ error }}</p>
        <button class="retry-btn" @click="loadData">Retry</button>
      </div>

      <ag-grid-vue
        v-if="!error"
        ref="gridRef"
        @cell-clicked="onCellClicked"
        class="ag-theme-quartz silo-grid"
        :rowData="rowData"
        :columnDefs="columnDefs"
        :defaultColDef="defaultColDef"
        :pagination="true"
        :paginationPageSize="15"
        :paginationPageSizeSelector="[10, 15, 25, 50, 100]"
        :animateRows="true"
        :rowSelection="'multiple'"
        :suppressRowClickSelection="true"
        :enableCellTextSelection="true"
        :tooltipShowDelay="300"
        @grid-ready="onGridReady"
        @row-double-clicked="(params: any) => params.data && loadDetail(params.data.id)"
        />
    </div>
  </div>


</template>

<script setup lang="ts">
import { ref, computed, onMounted, watch } from "vue";
import { AgGridVue } from "ag-grid-vue3";
import { ModuleRegistry, AllCommunityModule } from "ag-grid-community";
import { AllEnterpriseModule, IntegratedChartsModule, LicenseManager } from "ag-grid-enterprise";
import type { ColDef, GridApi, GridReadyEvent } from "ag-grid-community";
import axios from "axios";
import { ElMessage } from "element-plus";

const apiBase = () => {
  const apiUrl = import.meta.env.VITE_APP_API_URL || "http://localhost:8080/api/v1";
  return apiUrl.endsWith("/") ? apiUrl.slice(0, -1) : apiUrl;
};

// import chart
import { AgChartsEnterpriseModule } from "ag-charts-enterprise";
import { AgCharts } from "ag-charts-enterprise";


// AG Grid license key (same as other pages)
LicenseManager.setLicenseKey(
  "Using_this_{AG_Charts_and_AG_Grid}_Enterprise_key_{AG-074138}_in_excess_of_the_licence_granted_is_not_permitted___Please_report_misuse_to_legal@ag-grid.com___For_help_with_changing_this_key_please_contact_info@ag-grid.com___{PT._TANJUNGENIM_LESTARI_PULP_AND_PAPER}_is_granted_a_{Multiple_Applications}_Developer_License_for_{1}_Front-End_JavaScript_developer___All_Front-End_JavaScript_developers_need_to_be_licensed_in_addition_to_the_ones_working_with_{AG_Charts_and_AG_Grid}_Enterprise___This_key_has_been_granted_a_Deployment_License_Add-on_for_{1}_Production_Environment___This_key_works_with_{AG_Charts_and_AG_Grid}_Enterprise_versions_released_before_{14_March_2026}____[v3]_[0102]_MTc3MzQ0NjQwMDAwMA==67eceb0207812c8d90c02c3bb3985568"
);

ModuleRegistry.registerModules([
  AllEnterpriseModule,
  IntegratedChartsModule.with(AgChartsEnterpriseModule),
]);

// excel import
const fileInput = ref<HTMLInputElement | null>(null);

const triggerFileUpload = () => {
  fileInput.value?.click();
};

const handleFileUpload = async (event: any) => {
  const file = event.target.files[0];
  if (!file) return;

  const formData = new FormData();
  formData.append("file", file);

  try {
    const response = await axios.post(`${apiBase()}/silo/import`, formData, {
      headers: { "Content-Type": "multipart/form-data" }
    });
    
    alert("Import sukses!");
    // Panggil fungsi untuk reload tabel kamu di sini
    loadData(); 
  } catch (error) {
    console.error("Import Error:", error);
    alert("Gagal import excel. Cek console (F12) untuk detailnya.");
  }
  
  // Reset input agar bisa upload file yang sama lagi
  event.target.value = null;
};

// pop up add new silo
// State untuk mengontrol pop-up dan form
const showAddModal = ref(false);

// Fungsi untuk MEMBUKA pop-up (Sambungkan ke tombol Add New Anda)
const addnew = () => {
  showAddModal.value = true;
};

// Fungsi untuk MENUTUP pop-up dan mengosongkan isian
const closeModal = () => {
  showAddModal.value = false;
  formData.value = {
    id: null,
    classification: "",
    permit_name: "",
    sub: "",
    brand: "",
    class_code: "",
    class_seq_code: "",
    // licen_seq_num: "",
    licen_num: "",
    entity_num: "",
    serial_num: "",
    year: "",
    area: "",
    last_inspect: "",
    expiry_date: "",
    file_cert_path: ""
  };
  formRef.value?.clearValidate();
};

// Fungsi untuk MENYIMPAN data
const submitSilo = async () => {
  const valid = await formRef.value?.validate().catch(() => false);
  if (!valid) return;

  try {
    const base = apiBase();

    const formatToDate = (dateStr: string) => {
      if (!dateStr) return null;
      return dateStr.includes("T") ? dateStr : `${dateStr}T00:00:00Z`;
    };

    const payload = {
      ...formData.value,
      year: parseInt(formData.value.year as string) || 0,
      last_inspect: formatToDate(formData.value.last_inspect),
      expiry_date: formatToDate(formData.value.expiry_date)
    };

    console.log("Payload yang akan dikirim:", payload);

    if (payload.id) {
      // UPDATE
      await axios.put(`${base}/silo/update`, payload);
      console.log("Data berhasil diupdate ke database!");
    } else {
      // CREATE
      const res = await axios.post(`${base}/silo/create`, payload);
      // Ambil id yang baru dibuat dari response dan update formData
      if (res.data?.data?.id) {
        formData.value.id = res.data.data.id;
        ElMessage.success('Silo created! You can now upload certificate file.');
      }
      console.log("Data berhasil disimpan ke database!");
      return; // Don't close modal after create, let user upload file
    }

    // Close modal hanya untuk UPDATE
    closeModal();
    loadData();
  } catch (err) {
    console.error("Gagal menyimpan data ke database:", err);
    alert("Gagal menyimpan data! Cek console browser untuk detailnya.");
  }
};

// Fungsi untuk MENGHAPUS data
const deleteSilo = async () => {
  // Validasi form sebelum submit
  if (!formData.value.id) {
    alert("Tidak ada data yang dipilih untuk dihapus.");
    return;
  }
  // Konfirmasi sebelum menghapus
  // const confirmDelete = confirm(`Yakin ingin menghapus izin: ${formData.value.permit_name}?`);
  // if (!confirmDelete) {
  //   return; // Jika pengguna membatalkan, hentikan proses
  // }
  // hapus data
  try {
    const base = apiBase();
    await axios.delete(`${base}/silo/${formData.value.id}`); // Kirim DELETE request + ID
    console.log("Data berhasil dihapus!");
    closeModal();
    loadData(); // Refresh tabel
  } catch (err) {
    console.error("Gagal menghapus data:", err);
    alert("Gagal menghapus data! Cek console browser untuk detailnya.");
  }
};

// loadDetail untuk double click row
const loadDetail = async (id: any) => {
  const data = rowData.value.find((row: any) => row.id === id);

  if (!data) {
    alert("Data tidak ditemukan untuk edit.");
    return;
  }

  formData.value = {
    id: data.id,
    classification: data.classification || "",
    permit_name: data.permit_name || "",
    sub: data.sub || "",
    brand: data.brand || "",
    class_code: data.class_code || "",
    class_seq_code: data.class_seq_code || "",
    // licen_seq_num: data.licen_seq_num || "",
    licen_num: data.licen_num || "",
    entity_num: data.entity_num || "",
    serial_num: data.serial_num || "",
    year: data.year ? String(data.year) : "",
    area: data.area || "",
    last_inspect: data.last_inspect ? data.last_inspect.substring(0, 10) : "",
    expiry_date: data.expiry_date ? data.expiry_date.substring(0, 10) : "",
    file_cert_path: data.file_cert_path || ""
  };
  showAddModal.value = true;
};


const onCellClicked = async (event: any) => {
  if (event.colDef.headerName === "Action") {
    // Deteksi tombol mana yang diklik
    const action = event.event.target.getAttribute('data-action');

    if (action === "edit") {
      // Logika Edit (Sama persis seperti sebelumnya)
      formData.value = {
        id: event.data.id,
        classification: event.data.classification || "",
        permit_name: event.data.permit_name || "",
        sub: event.data.sub || "",
        brand: event.data.brand || "",
        class_code: event.data.class_code || "",
        class_seq_code: event.data.class_seq_code || "",
        // licen_seq_num: event.data.licen_seq_num || "",
        licen_num: event.data.licen_num || "",
        entity_num: event.data.entity_num || "",
        serial_num: event.data.serial_num || "",
        year: event.data.year ? String(event.data.year) : "",
        area: event.data.area || "",
        last_inspect: event.data.last_inspect ? event.data.last_inspect.substring(0, 10) : "",
        expiry_date: event.data.expiry_date ? event.data.expiry_date.substring(0, 10) : "",
        file_cert_path: event.data.file_cert_path || ""
      };
      showAddModal.value = true;

    } else if (action === "delete") {
      // Logika Delete
      // const confirmDelete = confirm(`Yakin ingin menghapus izin: ${event.data.permit_name}?`);
      
      // if (confirmDelete) {
        try {
          const base = apiBase();
          await axios.delete(`${base}/silo/${event.data.id}`); // Kirim DELETE request + ID
          console.log("Data berhasil dihapus!");
          loadData(); // Refresh tabel
          
        } catch (err) {
          console.error("Gagal menghapus:", err);
          alert("Gagal menghapus data!");
        }
      // }
    }
  }
};



// Register AG-Grid modules
ModuleRegistry.registerModules([AllCommunityModule, AllEnterpriseModule]);

// Set enterprise license key from env
const agLicenseKey = import.meta.env.VITE_AG_LICENSE_KEY;
if (agLicenseKey) {
  LicenseManager.setLicenseKey(agLicenseKey);
}

// ─── required ──────────────────────────────────────────────────
const formRef = ref();
const formData = ref<{
  id: string | null;
  classification: string;
  permit_name: string;
  sub: string;
  brand: string;
  class_code: string;
  class_seq_code: string;
  // licen_seq_num: string;
  licen_num: string;
  entity_num: string;
  serial_num: string;
  year: string;
  area: string;
  last_inspect: string;
  expiry_date: string;
  file_cert_path: string;
}>({
  id: null,
  classification: '',
  permit_name: '',
  sub: '',
  brand: '',
  class_code: '',
  class_seq_code: '',
  // licen_seq_num: '',
  licen_num: '',
  entity_num: '',
  serial_num: '',
  year: '',
  area: '',
  last_inspect: '',
  expiry_date: '',
  file_cert_path: ''
});

const rules = ref({
  classification: [
    { required: true, message: 'Classification wajib diisi', trigger: 'blur' }
  ],
  permit_name: [
    { required: true, message: 'Permit Name wajib diisi', trigger: 'blur' }
  ],
  sub: [
    { required: true, message: 'Sub wajib diisi', trigger: 'blur' }
  ],
  brand: [
    { required: true, message: 'Brand wajib diisi', trigger: 'blur' }
  ],
  class_code: [
    { required: true, message: 'Class Code wajib diisi', trigger: 'blur' }
  ],
  class_seq_code: [
    { required: true, message: 'Class Sequence Code wajib diisi', trigger: 'blur' }
  ],
  // licen_seq_num: [
  //   { required: true, message: 'License Sequence Number wajib diisi', trigger: 'blur' }
  // ],
  licen_num: [
    { required: true, message: 'License Number wajib diisi', trigger: 'blur' }
  ],
  entity_num: [
    { required: true, message: 'Entity Number wajib diisi', trigger: 'blur' }
  ],
  serial_num: [
    { required: true, message: 'Serial Number wajib diisi', trigger: 'blur' }
  ],
  year: [
    { required: true, message: 'Year wajib diisi', trigger: 'blur' }
  ],
  area: [
    { required: true, message: 'Area wajib diisi', trigger: 'blur' }
  ],
  last_inspect: [
    { required: true, message: 'Last Inspect wajib diisi', trigger: 'blur' }
  ],
  expiry_date: [
    { required: true, message: 'Expiry Date wajib diisi', trigger: 'blur' }
  ]
});

// ─── Types ───────────────────────────────────────────────────────────────────
interface SiloRecord {
  id: string;
  classification: string;
  class_code: string;
  permit_name: string;
  sub: string;
  class_seq_code: string;
  // licen_seq_num: string;
  licen_num: string;
  entity_num: string;
  serial_num: string;
  brand: string;
  year: number;
  area: string;
  last_inspect: string | null;
  expiry_date: string | null;
  file_cert_path: string;
}

// ─── State ───────────────────────────────────────────────────────────────────
const rowData = ref<SiloRecord[]>([]);
const loading = ref(true);
const error = ref("");
const gridApi = ref<GridApi | null>(null);
const search = ref("");

// ─── search  ───────────────────────────────────────────────────────
const onSearch = () => {
  if (gridApi.value) {
    gridApi.value.setGridOption("quickFilterText", search.value);
  }
};

// ─── Upload Methods ───────────────────────────────────────────────────────
const handleUploadSuccess = (response: any, file: any) => {
  if (response.success) {
    formData.value.file_cert_path = response.file_path;
    ElMessage.success('File uploaded successfully');
  }
};

const handleUploadError = (error: any) => {
  ElMessage.error('Upload failed');
  console.error(error);
};

const beforeUpload = (file: any) => {
  const isValidType = ['application/pdf', 'application/msword', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'image/jpeg', 'image/png'].includes(file.type);
  if (!isValidType) {
    ElMessage.error('Invalid file type');
    return false;
  }
  const isLt10M = file.size / 1024 / 1024 < 10;
  if (!isLt10M) {
    ElMessage.error('File size must be less than 10MB');
    return false;
  }
  return true;
};

// ─── Download File ───────────────────────────────────────────────────────
const downloadFile = () => {
  if (!formData.value.file_cert_path) {
    ElMessage.warning('No file to download');
    return;
  }
  
  // Extract filename from path (e.g., "./uploads/file.pdf" -> "file.pdf")
  const fileName = formData.value.file_cert_path.split('/').pop() || 'certificate';
  
  // Build download URL - extract base from apiBase() and construct to /uploads endpoint
  const baseApiUrl = apiBase(); // e.g., "http://localhost:8080/api/v1"
  const baseUrl = baseApiUrl.substring(0, baseApiUrl.lastIndexOf('/api'));
  const downloadUrl = `${baseUrl}/uploads/${fileName}`;
  
  // Open in new tab or trigger download
  const link = document.createElement('a');
  link.href = downloadUrl;
  link.download = fileName;
  link.target = '_blank';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
};

// ─── Column Definitions ───────────────────────────────────────────────────────
const defaultColDef: ColDef = {
  sortable: true,
  filter: true,
  resizable: true,
  floatingFilter: true,
  minWidth: 100,
};

const columnDefs = ref<ColDef[]>([
  {
    field: "classification",
    headerName: "Classification",
    minWidth: 180,
    // pinned: "left",
  },
  {
    field: "class_code",
    headerName: "Class Code",
    minWidth: 160,
  },
  {
    field: "permit_name",
    headerName: "Permit Name",
    minWidth: 220,
    tooltipField: "permit_name",
  },
  {
    field: "sub",
    headerName: "Sub",
    maxWidth: 100,
  },
  {
    field: "class_seq_code",
    headerName: "Class Seq Code",
    minWidth: 180,
  },
  // {
  //   field: "licen_seq_num",
  //   headerName: "Licen Seq Num",
  //   minWidth: 180,
  // },
  {
    field: "licen_num",
    headerName: "Licen Num",
    minWidth: 180,
  },
  {
    field: "entity_num",
    headerName: "Entity Num",
    minWidth: 180,
  },
  {
    field: "serial_num",
    headerName: "Serial Num",
    minWidth: 180,
  },
  {
    field: "brand",
    headerName: "Brand",
    minWidth: 180,
    cellRenderer: (params: any) =>
      `<span style="font-weight:600">${params.value || "-"}</span>`,
  },
  {
    field: "year",
    headerName: "Year",
    minWidth: 180,
    filter: "agNumberColumnFilter",
    type: "numericColumn",
  },
  {
    field: "area",
    headerName: "Area",
    minWidth: 180,
  },
  {
    field: "last_inspect",
    headerName: "Last Inspect",
    minWidth: 130,
    valueFormatter: (params: any) => formatDate(params.value),
    cellRenderer: (params: any) => {
      if (!params.value) return '<span style="color:#9ca3af">—</span>';
      return `<span style="color:#6366f1;font-weight:500">${formatDate(params.value)}</span>`;
    },
  },
  {
    field: "expiry_date",
    headerName: "Expiry Date",
    minWidth: 130,
    valueFormatter: (params: any) => formatDate(params.value),
    cellRenderer: (params: any) => {
      if (!params.value) return '<span style="color:#9ca3af">—</span>';
      const date = new Date(params.value);
      const now = new Date();
      const diffDays = Math.ceil(
        (date.getTime() - now.getTime()) / (1000 * 60 * 60 * 24)
      );
      let color = "#10b981"; // green = ok
      if (diffDays < 0) color = "#ef4444"; // red = expired
      else if (diffDays <= 90) color = "#f59e0b"; // amber = expiring soon
      return `<span style="color:${color};font-weight:600">${formatDate(params.value)}</span>`;
    },
  },
  {
    headerName: "Action",
    minWidth: 180,
    cellRenderer: (params: any) => {
      return `
        <button data-action="edit" class="btn btn-sm btn-primary" style="margin-right: 5px;">Edit</button>
        <button data-action="delete" class="btn btn-sm btn-danger">Delete</button>
      `;
    },
  }
]);


// ─── Computed Stats ───────────────────────────────────────────────────────────
const totalRows = computed(() => rowData.value.length);

const activePermits = computed(() => {
  const now = new Date();
  return rowData.value.filter((r) => {
    if (!r.expiry_date) return false;
    return new Date(r.expiry_date) >= now;
  }).length;
});

const expiringSoon = computed(() => {
  const now = new Date();
  const in90 = new Date(now.getTime() + 90 * 24 * 60 * 60 * 1000);
  return rowData.value.filter((r) => {
    if (!r.expiry_date) return false;
    const d = new Date(r.expiry_date);
    return d >= now && d <= in90;
  }).length;
});

const uniqueClasses = computed(
  () => new Set(rowData.value.map((r) => r.classification)).size
);

// ─── Helpers ──────────────────────────────────────────────────────────────────
function formatDate(val: string | null): string {
  if (!val) return "—";
  try {
    const d = new Date(val);
    return d.toLocaleDateString("en-GB", {
      day: "2-digit",
      month: "short",
      year: "numeric",
    });
  } catch {
    return val;
  }
}

// ─── Grid Events ─────────────────────────────────────────────────────────────
function onGridReady(params: GridReadyEvent) {
  gridApi.value = params.api;
  params.api.sizeColumnsToFit();
}

// ─── Data Loading ─────────────────────────────────────────────────────────────
async function loadData() {
  loading.value = true;
  error.value = "";
  try {
    const base = apiBase();
    const res = await axios.get(`${base}/silo/`);
    const data = res.data?.data ?? res.data;
    rowData.value = Array.isArray(data) ? data : [];
  } catch (err: any) {
    error.value =
      err?.response?.data?.error ||
      err?.message ||
      "Failed to load silo data";
  } finally {
    loading.value = false;
  }
}

// ─── Export ───────────────────────────────────────────────────────────────────
function exportCSV() {
  if (!gridApi.value) return;
  gridApi.value.exportDataAsCsv({
    fileName: `silo_export_${new Date().toISOString().slice(0, 10)}.csv`,
  });
}

function exportExcel() {
  if (!gridApi.value) return;
  // AG-Grid Enterprise: exportDataAsExcel
  (gridApi.value as any).exportDataAsExcel({
    fileName: `silo_export_${new Date().toISOString().slice(0, 10)}.xlsx`,
    sheetName: "Silo Data",
  });
}

// ─── pie chart ───────────────────────────────────────────────────────────────
const pieChart = ref<HTMLDivElement | null>(null);
const pieChartInstance = ref<any>(null);

const renderPieChart = () => {
  if (!pieChart.value) return;

  try {
    const classificationData = rowData.value.reduce((acc, curr) => {
      const classification = curr.classification || "Unspecified";
      const existing = acc.find((item) => item.classification === classification);
      if (existing) {
        existing.count += 1;
      } else {
        acc.push({ classification, count: 1 });
      }
      return acc;
    }, [] as { classification: string; count: number }[]);

    const chartData = classificationData.filter((item) => item.count > 0);
    const finalChartData = chartData.length > 0 ? chartData : [{ classification: "No Classification Data", count: 1 }];

    console.log('Pie chart: Final data', finalChartData);

    if (pieChartInstance.value) {
      pieChartInstance.value.data = finalChartData;
      pieChartInstance.value.update?.({ data: finalChartData });
      return;
    }

    pieChartInstance.value = AgCharts.create({
      container: pieChart.value,
      title: {
        text: "Silo Classification",
        fontSize: 16,
        fontWeight: "bold",
        color: "#0f172a",
      },
      data: finalChartData,
      series: [
        {
          type: "pie",
          angleKey: "count",
          sectorLabelKey: "count",
          calloutLabelKey: "classification",
          showInLegend: true,
          tooltip: {
            renderer: (params: any) => `${params.datum.classification}: ${params.datum.count} permits`,
          },
        },
      ],
      legend: {
        position: "right",
      },
      listeners: {
        seriesNodeClick: (event: any) => {
          console.log("Pie chart clicked!", event.datum);
          if (!gridApi.value) return;

          // Ambil klasifikasi yang diklik
          const clickedClass = event.datum.classification;

          // Jika teks pencarian saat ini sama dengan batang/potongan yang diklik, kosongkan
          if (search.value === clickedClass) {
            search.value = "";
          } else {
            // Jika berbeda, isikan kotak pencarian
            search.value = clickedClass;
          }
          
          // Lakukan pencarian
          onSearch();
        }
      }
    });
  } catch (error) {
    console.error('Pie chart render error:', error);
  }
};

// ─── bar chart ───────────────────────────────────────────────────────────────
// barchart ini menampilkan per bulan sampai 6 bulan kedepan, berapa banyak izin yang akan expired
const barChart = ref<HTMLDivElement | null>(null);
const barChartInstance = ref<any>(null);

// const renderBarChart = () => {
//   if (!barChart.value || !rowData.value) return;

//   try {
//     const now = new Date();
//     // Normalisasi ke awal hari (jam 00:00) supaya perbandingan lebih konsisten
//     const rangeStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
//     const rangeEnd = new Date(now.getFullYear(), now.getMonth() + 6, now.getDate()); // 6 bulan ke depan

//     console.log("Bar chart: rangeStart =", rangeStart.toISOString());
//     console.log("Bar chart: rangeEnd =", rangeEnd.toISOString());

//     const monthlyData: Array<{ month: string; count: number }> = [];

//     rowData.value.forEach((curr) => {
//       if (!curr.expiry_date) return;

//       try {
//         const expiry = new Date(curr.expiry_date); // format 'YYYY-MM-DD' aman untuk ini
//         if (isNaN(expiry.getTime())) {
//           console.warn("Invalid expiry_date for record:", curr.id, curr.expiry_date);
//           return;
//         }

//         // hanya ambil yang tanggal kedaluwarsanya antara hari ini dan 6 bulan ke depan
//         if (expiry >= rangeStart && expiry <= rangeEnd) {
//           // grup per bulan (abaikan tanggal)
//           const monthKey = `${expiry.getFullYear()}-${String(expiry.getMonth() + 1).padStart(2, "0")}`;
//           const existing = monthlyData.find((item) => item.month === monthKey);
//           if (existing) {
//             existing.count += 1;
//           } else {
//             monthlyData.push({ month: monthKey, count: 1 });
//           }
//         }
//       } catch (dateParseError) {
//         console.warn("Error parsing date for record:", curr.id, dateParseError);
//       }
//     });

//     console.log("Bar chart: monthlyData =", monthlyData);

//     // pastikan 6 bulan dari bulan sekarang selalu muncul di chart
//     const allMonths: Array<{ month: string; count: number }> = [];
//     for (let i = 0; i < 6; i++) {
//       const date = new Date(now.getFullYear(), now.getMonth() + i, 1);
//       const monthKey = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;

//       const found = monthlyData.find((d) => d.month === monthKey);
//       allMonths.push({
//         month: monthKey,
//         count: found ? found.count : 0,
//       });
//     }

//     const finalChartData = allMonths;
//     console.log("Bar chart: finalChartData =", finalChartData);

//     if (barChartInstance.value) {
//       console.log("Bar chart: Updating existing chart");
//       barChartInstance.value.update?.({ data: finalChartData });
//       return;
//     }

//     console.log("Bar chart: Creating new chart with type 'bar'");
//     const chartOptions: any = {
//       container: barChart.value,
//       type: "bar",
//       title: {
//         text: "Licenses Expiring in Next 6 Months",
//         fontSize: 16,
//         fontWeight: "bold",
//         color: "#0f172a",
//       },
//       data: finalChartData,
//       series: [
//         {
//           type: "bar",
//           xKey: "count",
//           yKey: "month",
//           fill: "#6366f1",
//           tooltip: {
//             renderer: (params: any) =>
//               `${params.datum.month}: ${params.datum.count} licenses expiring`,
//           },
//         },
//       ],
//       axes: [
//         {
//           type: "number",
//           position: "bottom",
//           label: {
//             fontSize: 12,
//             color: "#334155",
//           },
//         },
//         {
//           type: "category",
//           position: "left",
//           label: {
//             formatter: (params: any) => {
//               const [year, month] = params.value.split("-");
//               return `${month}/${year.slice(2)}`; // mm/yy
//             },
//             fontSize: 12,
//             color: "#334155",
//           },
//         },
//       ],
//     };

//     barChartInstance.value = AgCharts.create(chartOptions);
//     console.log("Bar chart: Chart created successfully");
//   } catch (error) {
//     console.error("Bar chart render error:", error);
//   }
// };
// ─── bar chart ───────────────────────────────────────────────────────────────
let chartInstance: any = null;

const renderBarChart = () => {
  // Pastikan elemen chart dan datanya tersedia
  if (!barChart.value || !rowData.value) return;

  try {
        const monthlyData: { [key: string]: number } = {};

    // 1. Kelompokkan data berdasarkan tahun dan bulan (YYYY-MM)
    rowData.value.forEach((row) => {
      if (row.expiry_date) {
        const date = new Date(row.expiry_date);
        if (!isNaN(date.getTime())) {
          // Format menjadi 'YYYY-MM' untuk perhitungan yang aman
          const yearMonth = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
          monthlyData[yearMonth] = (monthlyData[yearMonth] || 0) + 1;
        }
      }
    });

    // Ambil tanggal hari ini (di-set ke awal bulan agar perbandingan adil)
    const now = new Date();
    const currentMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);

    // 2. Ubah objek hasil perhitungan menjadi array beserta warnanya
    const chartData = Object.keys(monthlyData).map((key) => {
      const [year, month] = key.split('-');
      // Buat objek tanggal (selalu di tanggal 1 pada bulan/tahun tersebut)
      const dateObj = new Date(Number(year), Number(month) - 1, 1);
      
      // Format label untuk ditampilkan di chart (misal: "Jan 2024")
            // Buat label bahasa Indonesia (contoh: Jan 2024)
      const monthLabel = dateObj.toLocaleDateString("id-ID", { month: "short", year: "numeric" });

      // 👇 TAMBAHKAN INI: Buat key pencarian khusus yang formatnya persis dengan tabel (en-GB)
      const searchKey = dateObj.toLocaleDateString("en-GB", { month: "short", year: "numeric" });

      // Hitung selisih hari dari bulan ini
      const diffTime = dateObj.getTime() - currentMonthStart.getTime();
      const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));

      let fillColor = "#10b981"; // Hijau (Aman / > 90 hari)
      let filltext = "aman";
      if (diffDays < 0) {
        fillColor = "#ef4444"; // Merah (Sudah Kadaluwarsa / lewat bulan)
        filltext = "telah kadaluarsa";
      } else if (diffDays <= 90) {
        fillColor = "#eab308"; // Kuning (Kedaluwarsa dalam <= 90 hari)
        filltext = "segera kadaluarsa";
      }

      return {
        sortKey: key,       // 'YYYY-MM' (dipakai untuk sorting urutan batang)
        month: monthLabel,  // 'Jan 2024' (ditampilkan di sumbu X)
        count: monthlyData[key],
        fill: fillColor,    // Warna batangnya!
        text: filltext,
        searchKey: searchKey, // 👇 TAMBAHKAN INI JUGA: contoh hasilnya "May 2024"
      };

    });

    // 3. Urutkan data secara kronologis (dari bulan terlama ke terbaru)
    chartData.sort((a, b) => a.sortKey.localeCompare(b.sortKey));


    
    
    // 4. Hapus chart lama jika sudah ada (mencegah tumpang tindih)
    if (chartInstance) {
      chartInstance.destroy();
    }
    
    // 5. Konfigurasi untuk Bar Chart
    const options: any = {
      container: barChart.value,
      title: {
        text: "Silo Expiry by Month",
        fontSize: 16,
        fontWeight: "bold",
        color: "#0f172a",
      },
      data: chartData,
      series: [
        {
          type: "bar",
          xKey: "month",
          yKey: "count",
          yName: "Jumlah Silo",
          itemStyler: (params: any) => {
            return {
              fill: params.datum.fill, 
            };
          },

                    tooltip: {
            renderer: (params: any) => `${params.datum.month}: ${params.datum.count} silo ${params.datum.text}`,
          },
        },
      ],
      listeners: {
        seriesNodeClick: (event: any) => {
          console.log("Chart bar clicked!", event.datum);
          if (!gridApi.value) {
            console.warn("gridApi is not ready");
            return;
          }

          // Gunakan sortKey (contoh: "2024-05") karena fitur pencarian AG-Grid 
          // secara bawaan mencari teks pada data mentah (yang formatnya "2024-05-15")
          const clickedMonthText = event.datum.sortKey; 

          // Jika teks pencarian saat ini sama dengan batang yang diklik, kosongkan (toggle off)
          if (search.value === clickedMonthText) {
            search.value = "";
            console.log("Menghapus pencarian");
          } else {
            // Jika berbeda, isi kotak pencarian (search bar) dengan bulan yang diklik
            search.value = clickedMonthText;
            console.log("Mencari data:", clickedMonthText);
          }

          // Panggil fungsi pencarian bawaan yang sudah ada di kodemu
          onSearch();
        }
      }
    };

    // 6. Buat Chart
    chartInstance = AgCharts.create(options);
  } catch (error) {
    console.error("Gagal merender bar chart:", error);
  }
};

watch(rowData, () => {
  renderPieChart();
  renderBarChart();
}, { immediate: true, deep: true });


// ─── Lifecycle ───────────────────────────────────────────────────────────────
onMounted(() => {
  loadData();
});
</script>

<style scoped>
/* ── Page Layout ────────────────────────────────────────────────── */
.silo-page {
  padding: 24px;
  background: #f8fafc;
  min-height: 100vh;
  font-family: "Inter", "Segoe UI", sans-serif;
}

/* ── Header ─────────────────────────────────────────────────────── */
.silo-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 20px;
  flex-wrap: wrap;
  gap: 16px;
}

.header-left {
  display: flex;
  align-items: center;
  gap: 14px;
}

.header-icon {
  width: 52px;
  height: 52px;
  background: linear-gradient(135deg, #6366f1 0%, #4f46e5 100%);
  border-radius: 14px;
  display: flex;
  align-items: center;
  justify-content: center;
  color: #fff;
  box-shadow: 0 4px 12px rgba(99, 102, 241, 0.35);
}

.page-title {
  font-size: 24px;
  font-weight: 700;
  color: #0f172a;
  margin: 0;
  line-height: 1.2;
}

.page-subtitle {
  font-size: 13px;
  color: #64748b;
  margin: 2px 0 0;
}

/* ── Export Buttons ─────────────────────────────────────────────── */
.export-group {
  display: flex;
  gap: 10px;
}

.export-btn {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 9px 18px;
  border-radius: 10px;
  font-size: 13.5px;
  font-weight: 600;
  cursor: pointer;
  border: none;
  transition: all 0.2s ease;
  letter-spacing: 0.01em;
}

.export-btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

.export-csv {
  background: #f1f5f9;
  color: #475569;
  border: 1.5px solid #e2e8f0;
}

.export-csv:hover:not(:disabled) {
  background: #e2e8f0;
  color: #334155;
  transform: translateY(-1px);
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
}

.export-excel {
  background: linear-gradient(135deg, #10b981 0%, #059669 100%);
  color: #fff;
  border: 1.5px solid transparent;
}

.export-excel:hover:not(:disabled) {
  transform: translateY(-1px);
  box-shadow: 0 4px 14px rgba(16, 185, 129, 0.4);
}

/* ── Stats Bar ──────────────────────────────────────────────────── */
.stats-bar {
  display: flex;
  align-items: center;
  background: #fff;
  border-radius: 14px;
  padding: 16px 28px;
  margin-bottom: 20px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
  border: 1px solid #e2e8f0;
  gap: 0;
}

.stat-item {
  display: flex;
  flex-direction: column;
  align-items: center;
  flex: 1;
}

.charts-container {
  display: flex;
  flex-wrap: wrap;
  gap: 20px;
  margin-bottom: 24px;
}

.chart-item {
  flex: 1 1 48%;
  min-width: 320px;
  background: #fff;
  border: 1px solid #e2e8f0;
  border-radius: 16px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
  padding: 20px;
  min-height: 420px;
}

.chart {
  width: 100%;
  height: 100%;
  min-height: 380px;
}

.stat-value {
  font-size: 26px;
  font-weight: 700;
  color: #0f172a;
  line-height: 1;
}

.stat-label {
  font-size: 12px;
  color: #94a3b8;
  margin-top: 4px;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  font-weight: 500;
}

.stat-divider {
  width: 1px;
  height: 40px;
  background: #e2e8f0;
  margin: 0 16px;
}

/* ── Grid Wrapper ───────────────────────────────────────────────── */
.grid-wrapper {
  background: #fff;
  border-radius: 16px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
  border: 1px solid #e2e8f0;
  overflow: hidden;
  position: relative;
}

.silo-grid {
  width: 100%;
  height: 580px;
}

/* ── Loading Overlay ─────────────────────────────────────────────── */
.loading-overlay {
  position: absolute;
  inset: 0;
  background: rgba(255, 255, 255, 0.9);
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 12px;
  z-index: 10;
  font-size: 14px;
  color: #64748b;
}

.spinner {
  width: 36px;
  height: 36px;
  border: 3px solid #e2e8f0;
  border-top-color: #6366f1;
  border-radius: 50%;
  animation: spin 0.8s linear infinite;
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

/* ── Error State ─────────────────────────────────────────────────── */
.error-state {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  padding: 60px 20px;
  gap: 12px;
  color: #64748b;
}

.retry-btn {
  margin-top: 8px;
  padding: 8px 20px;
  background: #6366f1;
  color: #fff;
  border: none;
  border-radius: 8px;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  transition: background 0.2s;
}

.retry-btn:hover {
  background: #4f46e5;
}

/* ── AG-Grid Theme Overrides ─────────────────────────────────────── */
:deep(.ag-theme-quartz) {
  --ag-header-background-color: #f8fafc;
  --ag-header-foreground-color: #475569;
  --ag-border-color: #e2e8f0;
  --ag-row-hover-color: #f0f4ff;
  --ag-selected-row-background-color: #ede9fe;
  --ag-font-family: "Inter", "Segoe UI", sans-serif;
  --ag-font-size: 13px;
  --ag-row-height: 44px;
  --ag-header-height: 48px;
  --ag-cell-horizontal-padding: 16px;
}

:deep(.ag-theme-quartz .ag-header-cell) {
  font-weight: 600;
  font-size: 12px;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  color: #64748b;
}

:deep(.ag-theme-quartz .ag-paging-panel) {
  border-top: 1px solid #e2e8f0;
  background: #f8fafc;
  padding: 8px 16px;
  font-size: 13px;
  color: #64748b;
}

:deep(.ag-theme-quartz .ag-floating-filter-input) {
  border-radius: 6px;
}

:deep(.ag-theme-quartz .ag-row-even) {
  background-color: #fff;
}

:deep(.ag-theme-quartz .ag-row-odd) {
  background-color: #fafbfc;
}
/* aa */
</style>
