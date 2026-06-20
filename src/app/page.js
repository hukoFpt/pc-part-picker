'use client';

import { useState, useEffect, useRef } from 'react';
import { 
  Cpu, 
  PackageOpen, 
  PlusCircle, 
  Trash2, 
  Search, 
  FileSpreadsheet, 
  Save, 
  Plus, 
  Info, 
  Copy, 
  Download, 
  Edit3, 
  GripVertical, 
  Eye, 
  X, 
  Loader2, 
  Check 
} from 'lucide-react';
import * as XLSX from 'xlsx';
import html2canvas from 'html2canvas';
import { IMAGES_BASE64 } from '../utils/images_base64';

// Category sort order for clean invoice formatting
const CATEGORY_ORDER = [
  'MAINBOARD', 'CPU', 'VGA', 'RAM', 'BỘ NGUỒN', 'Ổ CỨNG SSD', 'VỎ THÙNG', 'TẢN NHIỆT',
  'MÀN HÌNH', 'CHUỘT', 'PHÍM', 'LOA', 'LÓT CHUỘT', 'DÂY MẠNG'
];

// Helper to generate unique IDs
function generateId() {
  return 'item_' + Math.random().toString(36).substr(2, 9) + '_' + Date.now();
}

// Helper: Format number with commas
function formatNumber(num) {
  if (num === undefined || num === null) return '0';
  return num.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

// Helper: Parse string to number (strips formatting commas/decimals/VND symbols)
function parseNumber(str) {
  if (typeof str === 'number') return str;
  const cleaned = (str || '').replace(/[^0-9]/g, '');
  return cleaned ? parseInt(cleaned, 10) : 0;
}

// Helper: Parse quantity to integer >= 1
function parseQty(str) {
  if (typeof str === 'number') return Math.max(1, str);
  const cleaned = (str || '').replace(/[^0-9]/g, '');
  return cleaned ? Math.max(1, parseInt(cleaned, 10)) : 1;
}

// Sort items by standard PC build order
function sortBuildItems(items) {
  return [...items].sort((a, b) => {
    const idxA = CATEGORY_ORDER.indexOf(a.category.toUpperCase());
    const idxB = CATEGORY_ORDER.indexOf(b.category.toUpperCase());

    // If category not found in sort order, put at the end
    const valA = idxA === -1 ? 999 : idxA;
    const valB = idxB === -1 ? 999 : idxB;

    return valA - valB;
  });
}

// Format date into standard Vietnamese display format DD/MM/YYYY
function formatInvoiceDate(dateStr) {
  if (!dateStr) return '';
  const parts = dateStr.split('-');
  if (parts.length !== 3) return dateStr;
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

const DEFAULT_STORE_PROFILE = {
  storeName: 'CÔNG TY TNHH CÔNG NGHỆ SỐ SKY NÉT',
  address1: 'Số 71, Nguyễn Cư Trinh, Khóm 5, Phường 1',
  address2: 'Thành Phố Sa Đéc, Tỉnh Đồng Tháp',
  phone: '0932.001.855',
  warrantyPhone: '0932.073.855',
  mst: '1402177859',
  website: 'skynetgaming.vn',
  title: 'HÓA ĐƠN BÁN HÀNG',
  date: '', // Configured in useEffect
  disclaimer: 'Giá chỉ áp dụng trong ngày',
  bannerLeft: 'BẢO HÀNH TẬN NHÀ',
  bannerRight: 'GIAO MÁY TẬN NHÀ',
  showBanner: true
};

const SEED_PRESET_BUILDS = [
  {
    id: 'gaming_used_qsd',
    name: 'Bộ Gaming Cũ QSD - Giá Rẻ',
    items: [
      { category: 'MAINBOARD', name: 'H610M DDR4', price: 1800000, warranty: '36 Tháng', quantity: 1 },
      { category: 'CPU', name: 'Intel Core i3-12100F', price: 2100000, warranty: '36 Tháng', quantity: 1 },
      { category: 'RAM', name: 'DDR4 16GB Bus 3200', price: 950000, warranty: '36 Tháng', quantity: 1 },
      { category: 'VGA', name: 'GeForce GTX 1660 Super 6GB', price: 3500000, warranty: '12 Tháng', quantity: 1 },
      { category: 'Ổ CỨNG SSD', name: 'SATA 2.5" 256GB', price: 600000, warranty: '36 Tháng', quantity: 1 },
      { category: 'BỘ NGUỒN', name: 'Nguồn 550W Công Suất Thực', price: 850000, warranty: '36 Tháng', quantity: 1 },
      { category: 'VỎ THÙNG', name: 'Vỏ Case Gaming 3 Quạt LED', price: 650000, warranty: '12 Tháng', quantity: 1 }
    ]
  },
  {
    id: 'graphic_design_spec',
    name: 'Cấu Hình Đồ Họa & Render 2D/3D',
    items: [
      { category: 'MAINBOARD', name: 'MSI B760M Mortar Wifi', price: 3200000, warranty: '36 Tháng', quantity: 1 },
      { category: 'CPU', name: 'Intel Core i5-13400F', price: 4800000, warranty: '36 Tháng', quantity: 1 },
      { category: 'RAM', name: 'DDR5 32GB (2x16GB) Bus 5600', price: 2600000, warranty: '36 Tháng', quantity: 1 },
      { category: 'VGA', name: 'GeForce RTX 3060 12GB', price: 7800000, warranty: '36 Tháng', quantity: 1 },
      { category: 'Ổ CỨNG SSD', name: 'M.2 PCIe NVMe 512GB', price: 1200000, warranty: '60 Tháng', quantity: 1 },
      { category: 'BỘ NGUỒN', name: 'Nguồn 650W 80 Plus Bronze', price: 1400000, warranty: '36 Tháng', quantity: 1 },
      { category: 'VỎ THÙNG', name: 'Vỏ Thùng Bể Cá Kính Cường Lực', price: 1100000, warranty: '12 Tháng', quantity: 1 }
    ]
  }
];

// Inline editable cells helper to prevent cursor-jump during typing
const EditableCell = ({ value, onChange, className, isNumeric }) => {
  const [localVal, setLocalVal] = useState('');

  useEffect(() => {
    setLocalVal(isNumeric ? formatNumber(value) : value || '');
  }, [value, isNumeric]);

  const handleBlur = () => {
    onChange(localVal);
  };

  const handleKeyDown = (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      e.target.blur();
    }
  };

  return (
    <input
      type="text"
      className={`editable-input ${className || ''}`}
      value={localVal}
      onChange={(e) => setLocalVal(e.target.value)}
      onBlur={handleBlur}
      onKeyDown={handleKeyDown}
    />
  );
};

// Store Header editable text field helpers
const StoreEditableField = ({ value, onChange, className, isTextarea }) => {
  const [localVal, setLocalVal] = useState('');

  useEffect(() => {
    setLocalVal(value || '');
  }, [value]);

  const handleBlur = () => {
    onChange(localVal);
  };

  const handleKeyDown = (e) => {
    if (e.key === 'Enter' && !isTextarea) {
      e.preventDefault();
      e.target.blur();
    }
  };

  if (isTextarea) {
    return (
      <textarea
        className={`editable-textarea ${className || ''}`}
        value={localVal}
        onChange={(e) => setLocalVal(e.target.value)}
        onBlur={handleBlur}
        rows={1}
      />
    );
  }

  return (
    <input
      type="text"
      className={`editable-input ${className || ''}`}
      value={localVal}
      onChange={(e) => setLocalVal(e.target.value)}
      onBlur={handleBlur}
      onKeyDown={handleKeyDown}
    />
  );
};

export default function PCBuilder() {
  const [isMounted, setIsMounted] = useState(false);

  // Core Application States
  const [buildItems, setBuildItems] = useState([]);
  const [catalog, setCatalog] = useState([]);
  const [presetBuilds, setPresetBuilds] = useState([]);
  const [storeProfile, setStoreProfile] = useState(DEFAULT_STORE_PROFILE);
  const [activeCategory, setActiveCategory] = useState('TẤT CẢ');
  const [searchQuery, setSearchQuery] = useState('');

  // Drag and drop sorting state
  const [draggingId, setDraggingId] = useState(null);

  // Export Indicators
  const [isExporting, setIsExporting] = useState(false);
  const [isCopying, setIsCopying] = useState(false);
  const [copiedSuccess, setCopiedSuccess] = useState(false);

  // Custom Item Adder inputs
  const [customName, setCustomName] = useState('');
  const [customCategory, setCustomCategory] = useState('');
  const [customPrice, setCustomPrice] = useState('');
  const [customWarranty, setCustomWarranty] = useState('');
  const [customQty, setCustomQty] = useState(1);

  // Edit Catalog Modal state
  const [isEditCatalogOpen, setIsEditCatalogOpen] = useState(false);
  const [editingCatalogId, setEditingCatalogId] = useState('');
  const [editCatalogName, setEditCatalogName] = useState('');
  const [editCatalogCategory, setEditCatalogCategory] = useState('');
  const [editCatalogPrice, setEditCatalogPrice] = useState(0);
  const [editCatalogWarranty, setEditCatalogWarranty] = useState('');

  // Preset Modal state
  const [isPresetOpen, setIsPresetOpen] = useState(false);
  const [editingPresetId, setEditingPresetId] = useState('');
  const [presetName, setPresetName] = useState('');
  const [updatePresetItems, setUpdatePresetItems] = useState(false);

  const invoiceSheetRef = useRef(null);

  // Hydration protection & load states
  useEffect(() => {
    setIsMounted(true);

    // Initialize Store Profile
    const localStore = localStorage.getItem('pc_builder_store_profile');
    let loadedStore = DEFAULT_STORE_PROFILE;
    if (localStore) {
      try {
        loadedStore = JSON.parse(localStore);
      } catch (e) {
        console.error("Failed to parse store profile", e);
      }
    }
    // Set Date if not set
    if (!loadedStore.date) {
      const today = new Date();
      const yyyy = today.getFullYear();
      let mm = today.getMonth() + 1;
      let dd = today.getDate();
      if (dd < 10) dd = '0' + dd;
      if (mm < 10) mm = '0' + mm;
      loadedStore.date = `${yyyy}-${mm}-${dd}`;
    }
    setStoreProfile(loadedStore);
    localStorage.setItem('pc_builder_store_profile', JSON.stringify(loadedStore));

    // Initialize Presets
    const localPresets = localStorage.getItem('pc_builder_presets');
    let loadedPresets = SEED_PRESET_BUILDS;
    if (localPresets) {
      try {
        loadedPresets = JSON.parse(localPresets);
      } catch (e) {
        console.error("Failed to parse presets", e);
      }
    }
    setPresetBuilds(loadedPresets);
    localStorage.setItem('pc_builder_presets', JSON.stringify(loadedPresets));

    // Initialize Catalog
    const localCatalog = localStorage.getItem('pc_builder_catalog_db');
    let loadedCatalog = [];
    if (localCatalog) {
      try {
        loadedCatalog = JSON.parse(localCatalog);
      } catch (e) {
        console.error("Failed to parse catalog", e);
      }
    }
    setCatalog(loadedCatalog);

    // Initialize Build Items
    const localBuildItems = localStorage.getItem('pc_builder_build_items');
    let loadedBuild = [];
    if (localBuildItems) {
      try {
        loadedBuild = JSON.parse(localBuildItems);
      } catch (e) {
        console.error("Failed to parse build items", e);
      }
    } else {
      // Default load first preset
      const defaultPreset = loadedPresets.find(p => p.id === 'gaming_used_qsd') || loadedPresets[0];
      if (defaultPreset) {
        loadedBuild = defaultPreset.items.map(x => ({
          id: generateId(),
          category: x.category,
          name: x.name,
          price: x.price,
          warranty: x.warranty,
          quantity: x.quantity || 1
        }));
      }
    }
    setBuildItems(sortBuildItems(loadedBuild));
    localStorage.setItem('pc_builder_build_items', JSON.stringify(loadedBuild));
  }, []);

  if (!isMounted) {
    return (
      <div style={{ display: 'flex', height: '100vh', alignItems: 'center', justifyContent: 'center', backgroundColor: '#090d16', color: '#fff' }}>
        <Loader2 className="animate-spin" style={{ width: '40px', height: '40px', color: '#3b82f6' }} />
      </div>
    );
  }

  // State Updates & Synchronization
  const updateStoreField = (field, value) => {
    const updated = { ...storeProfile, [field]: value };
    setStoreProfile(updated);
    localStorage.setItem('pc_builder_store_profile', JSON.stringify(updated));
  };

  const addPartToBuild = (category, name, price, warranty, quantity = 1) => {
    let updated = [...buildItems];
    const existingIdx = updated.findIndex(
      item => item.name === name && item.category === category && item.price === price && item.warranty === warranty
    );

    if (existingIdx !== -1) {
      updated[existingIdx].quantity += quantity;
    } else {
      updated.push({
        id: generateId(),
        category,
        name,
        price,
        warranty,
        quantity
      });
    }

    const sorted = sortBuildItems(updated);
    setBuildItems(sorted);
    localStorage.setItem('pc_builder_build_items', JSON.stringify(sorted));
  };

  const removeBuildItem = (id) => {
    const updated = buildItems.filter(item => item.id !== id);
    setBuildItems(updated);
    localStorage.setItem('pc_builder_build_items', JSON.stringify(updated));
  };

  const clearBuild = () => {
    if (window.confirm("Bạn có chắc chắn muốn xóa toàn bộ cấu hình hiện tại?")) {
      setBuildItems([]);
      localStorage.setItem('pc_builder_build_items', JSON.stringify([]));
    }
  };

  const handleInlineCellChange = (itemId, field, textValue) => {
    const updated = buildItems.map(item => {
      if (item.id === itemId) {
        let value = textValue;
        if (field === 'category') {
          value = textValue.toUpperCase() || 'LINH KIỆN';
        } else if (field === 'name') {
          value = textValue || 'Sản phẩm mới';
        } else if (field === 'quantity') {
          value = parseQty(textValue);
        } else if (field === 'price') {
          value = parseNumber(textValue);
        }
        return { ...item, [field]: value };
      }
      return item;
    });

    if (field === 'category') {
      const sorted = sortBuildItems(updated);
      setBuildItems(sorted);
      localStorage.setItem('pc_builder_build_items', JSON.stringify(sorted));
    } else {
      setBuildItems(updated);
      localStorage.setItem('pc_builder_build_items', JSON.stringify(updated));
    }
  };

  // Presets load & reordering
  const loadPresetByKey = (id) => {
    const preset = presetBuilds.find(x => x.id === id);
    if (!preset) return;

    const loaded = preset.items.map(x => ({
      id: generateId(),
      category: x.category,
      name: x.name,
      price: x.price,
      warranty: x.warranty,
      quantity: x.quantity || 1
    }));

    const sorted = sortBuildItems(loaded);
    setBuildItems(sorted);
    localStorage.setItem('pc_builder_build_items', JSON.stringify(sorted));
  };

  const deletePreset = (id) => {
    const index = presetBuilds.findIndex(p => p.id === id);
    if (index === -1) return;

    const name = presetBuilds[index].name;
    if (window.confirm(`Bạn có chắc chắn muốn xóa cấu hình mẫu "${name}"?`)) {
      const updated = presetBuilds.filter(p => p.id !== id);
      setPresetBuilds(updated);
      localStorage.setItem('pc_builder_presets', JSON.stringify(updated));
    }
  };

  const handleDragStart = (e, id) => {
    setDraggingId(id);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', id);
  };

  const handleDragOver = (e) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
  };

  const handleDrop = (e, targetId) => {
    e.stopPropagation();
    e.preventDefault();

    if (draggingId && draggingId !== targetId) {
      const srcIdx = presetBuilds.findIndex(p => p.id === draggingId);
      const targetIdx = presetBuilds.findIndex(p => p.id === targetId);

      if (srcIdx !== -1 && targetIdx !== -1) {
        const updated = [...presetBuilds];
        const [movedItem] = updated.splice(srcIdx, 1);
        updated.splice(targetIdx, 0, movedItem);
        setPresetBuilds(updated);
        localStorage.setItem('pc_builder_presets', JSON.stringify(updated));
      }
    }
  };

  const handleDragEnd = () => {
    setDraggingId(null);
  };

  // Custom Item forms logic
  const handleAddCustomItem = (e) => {
    e.preventDefault();
    if (!customName.trim() || !customCategory.trim()) return;

    const price = parseNumber(customPrice);
    const qty = parseInt(customQty, 10) || 1;
    const category = customCategory.trim().toUpperCase();

    addPartToBuild(category, customName.trim(), price, customWarranty.trim(), qty);

    setCustomName('');
    setCustomCategory('');
    setCustomPrice('');
    setCustomWarranty('');
    setCustomQty(1);
  };

  const saveCustomToCatalog = (e) => {
    e.preventDefault();
    if (!customName.trim() || !customCategory.trim()) {
      alert("Vui lòng điền đầy đủ tên sản phẩm và phân loại!");
      return;
    }

    const price = parseNumber(customPrice);
    const category = customCategory.trim().toUpperCase();

    const newPart = {
      id: 'part_' + Date.now() + '_' + Math.random().toString(36).substr(2, 9),
      category: category,
      name: customName.trim(),
      price: price,
      warranty: customWarranty.trim()
    };

    const updated = [...catalog, newPart];
    setCatalog(updated);
    localStorage.setItem('pc_builder_catalog_db', JSON.stringify(updated));

    setCustomName('');
    setCustomCategory('');
    setCustomPrice('');
    setCustomWarranty('');
    setCustomQty(1);
  };

  // Catalog CRUD Logic
  const openEditCatalog = (part) => {
    setEditingCatalogId(part.id);
    setEditCatalogName(part.name);
    setEditCatalogCategory(part.category);
    setEditCatalogPrice(part.price);
    setEditCatalogWarranty(part.warranty || '');
    setIsEditCatalogOpen(true);
  };

  const saveCatalogItem = (e) => {
    e.preventDefault();
    const updated = catalog.map(p => {
      if (p.id === editingCatalogId) {
        return {
          ...p,
          name: editCatalogName.trim(),
          category: editCatalogCategory.trim().toUpperCase(),
          price: parseInt(editCatalogPrice, 10) || 0,
          warranty: editCatalogWarranty.trim()
        };
      }
      return p;
    });
    setCatalog(updated);
    localStorage.setItem('pc_builder_catalog_db', JSON.stringify(updated));
    setIsEditCatalogOpen(false);
  };

  const deleteCatalogItem = (id) => {
    const item = catalog.find(p => p.id === id);
    if (!item) return;
    if (window.confirm(`Bạn có chắc chắn muốn xóa linh kiện "${item.name}" khỏi kho?`)) {
      const updated = catalog.filter(p => p.id !== id);
      setCatalog(updated);
      localStorage.setItem('pc_builder_catalog_db', JSON.stringify(updated));
    }
  };

  const clearCatalog = () => {
    if (window.confirm("Bạn có chắc chắn muốn xóa toàn bộ linh kiện trong kho hàng?")) {
      setCatalog([]);
      localStorage.removeItem('pc_builder_catalog_db');
      setActiveCategory('TẤT CẢ');
    }
  };

  // Excel catalog parser
  const importCatalogFromExcel = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);

        if (jsonData.length === 0) {
          alert("File Excel trống hoặc không đúng định dạng!");
          return;
        }

        const newParts = [];
        jsonData.forEach((row, index) => {
          const rawCategory = row['Nhóm hàng(3 Cấp)'] || row['Nhóm hàng'] || row['nhóm hàng'] || row['Group'] || row['Category'] || '';
          const rawName = row['Tên hàng'] || row['tên hàng'] || row['Name'] || row['Product Name'] || '';
          const rawPrice = row['Giá bán'] || row['giá bán'] || row['Price'] || row['Price Sale'] || 0;

          if (!rawName) return;

          let category = rawCategory.toString().trim();
          if (category) {
            const categoryUpper = category.toUpperCase();
            if (categoryUpper.includes('MAIN')) category = 'MAINBOARD';
            else if (categoryUpper.includes('CPU') || categoryUpper.includes('VI XỬ LÝ')) category = 'CPU';
            else if (categoryUpper.includes('VGA') || categoryUpper.includes('CARD') || categoryUpper.includes('ĐỒ HỌA')) category = 'VGA';
            else if (categoryUpper.includes('RAM') || categoryUpper.includes('BỘ NHỚ')) category = 'RAM';
            else if (categoryUpper.includes('NGUỒN') || categoryUpper.includes('POWER')) category = 'BỘ NGUỒN';
            else if (categoryUpper.includes('SSD') || categoryUpper.includes('Ổ CỨNG') || categoryUpper.includes('HARD DRIVE') || categoryUpper.includes('HDD')) category = 'Ổ CỨNG SSD';
            else if (categoryUpper.includes('VỎ') || categoryUpper.includes('CASE') || categoryUpper.includes('THÙNG')) category = 'VỎ THÙNG';
            else if (categoryUpper.includes('TẢN') || categoryUpper.includes('COOLER') || categoryUpper.includes('QUẠT')) category = 'TẢN NHIỆT';
            else if (categoryUpper.includes('MÀN') || categoryUpper.includes('LCD') || categoryUpper.includes('MONITOR')) category = 'MÀN HÌNH';
            else if (categoryUpper.includes('CHUỘT') || categoryUpper.includes('MOUSE')) category = 'CHUỘT';
            else if (categoryUpper.includes('PHÍM') || categoryUpper.includes('KEYBOARD')) category = 'PHÍM';
            else if (categoryUpper.includes('LOA') || categoryUpper.includes('SPEAKER')) category = 'LOA';
            else if (categoryUpper.includes('LÓT') || categoryUpper.includes('PAD')) category = 'LÓT CHUỘT';
            else if (categoryUpper.includes('CÁP') || categoryUpper.includes('DÂY MẠNG') || categoryUpper.includes('CABLE')) category = 'DÂY MẠNG';
            else category = category.toUpperCase();
          } else {
            category = 'LINH KIỆN KHÁC';
          }

          let price = 0;
          if (typeof rawPrice === 'number') {
            price = Math.round(rawPrice);
          } else if (rawPrice) {
            const cleanPriceStr = rawPrice.toString().replace(/[^0-9]/g, '');
            price = parseInt(cleanPriceStr, 10) || 0;
          }

          let warranty = '';
          const nameUpper = rawName.toString().toUpperCase();
          const warrantyMatch = nameUpper.match(/BH\s*(\d+)\s*(T|THÁNG)/) || nameUpper.match(/(\d+)\s*THÁNG/);
          if (warrantyMatch) {
            let months = warrantyMatch[1];
            if (months.length === 1) months = '0' + months;
            warranty = months + ' Tháng';
          }

          newParts.push({
            id: 'part_' + index + '_' + Math.random().toString(36).substr(2, 9),
            category,
            name: rawName.toString().trim(),
            price,
            warranty
          });
        });

        if (newParts.length === 0) {
          alert("Không tìm thấy linh kiện hợp lệ nào trong file Excel!");
          return;
        }

        setCatalog(newParts);
        localStorage.setItem('pc_builder_catalog_db', JSON.stringify(newParts));
        setActiveCategory('TẤT CẢ');
        alert(`Đã nhập kho thành công ${newParts.length} linh kiện từ file Excel!`);
      } catch (err) {
        console.error("Error reading excel file:", err);
        alert("Có lỗi xảy ra khi đọc file Excel. Vui lòng kiểm tra định dạng!");
      }
      e.target.value = '';
    };
    reader.readAsArrayBuffer(file);
  };

  // Save/Edit presets dialog logic
  const openSavePresetDialog = () => {
    if (buildItems.length === 0) {
      alert("Hóa đơn hiện tại đang trống. Vui lòng thêm linh kiện trước khi lưu cấu hình mẫu!");
      return;
    }
    setEditingPresetId('');
    setPresetName('');
    setUpdatePresetItems(false);
    setIsPresetOpen(true);
  };

  const openEditPresetDialog = (preset) => {
    setEditingPresetId(preset.id);
    setPresetName(preset.name);
    setUpdatePresetItems(false);
    setIsPresetOpen(true);
  };

  const handleSavePresetSubmit = (e) => {
    e.preventDefault();
    if (!presetName.trim()) return;

    if (editingPresetId) {
      // Editing
      const updated = presetBuilds.map(p => {
        if (p.id === editingPresetId) {
          const updatedPreset = { ...p, name: presetName.trim() };
          if (updatePresetItems) {
            if (buildItems.length === 0) {
              alert("Hóa đơn hiện tại trống. Không thể cập nhật linh kiện!");
              return p;
            }
            updatedPreset.items = buildItems.map(item => ({
              category: item.category,
              name: item.name,
              price: item.price,
              warranty: item.warranty,
              quantity: item.quantity
            }));
          }
          return updatedPreset;
        }
        return p;
      });
      setPresetBuilds(updated);
      localStorage.setItem('pc_builder_presets', JSON.stringify(updated));
    } else {
      // Creating
      if (buildItems.length === 0) {
        alert("Hóa đơn hiện tại trống. Không thể lưu cấu hình!");
        return;
      }
      const newPreset = {
        id: 'preset_' + Date.now() + '_' + Math.random().toString(36).substr(2, 9),
        name: presetName.trim(),
        items: buildItems.map(item => ({
          category: item.category,
          name: item.name,
          price: item.price,
          warranty: item.warranty,
          quantity: item.quantity
        }))
      };
      const updated = [...presetBuilds, newPreset];
      setPresetBuilds(updated);
      localStorage.setItem('pc_builder_presets', JSON.stringify(updated));
    }
    setIsPresetOpen(false);
  };

  // html2canvas exports
  const exportInvoiceImage = () => {
    if (!invoiceSheetRef.current) return;
    setIsExporting(true);

    if (document.activeElement) {
      document.activeElement.blur();
    }

    const sheet = invoiceSheetRef.current;
    
    // Construct dynamic clean file name
    const rawStoreName = storeProfile.storeName || 'STORE';
    const cleanStoreName = rawStoreName.replace(/[^a-zA-Z0-9]/g, '_').toUpperCase();
    const dateFormatted = formatInvoiceDate(storeProfile.date).replace(/\//g, '_');
    const fileName = `BG_${cleanStoreName}_${dateFormatted || 'HOADON'}.png`;

    // Temporarily scroll top for complete capture
    const workspace = document.querySelector('.preview-workspace');
    const originalScrollTop = workspace.scrollTop;
    workspace.scrollTop = 0;

    html2canvas(sheet, {
      scale: 4, // Quadruple DPI resolution for crisp text and graphics
      useCORS: true,
      backgroundColor: '#ffffff',
      logging: false,
      onclone: (clonedDoc) => {
        const wrapper = clonedDoc.querySelector('.invoice-container-wrapper');
        if (wrapper) {
          wrapper.style.display = 'block';
          wrapper.style.padding = '0';
          wrapper.style.height = 'auto';
          wrapper.style.overflow = 'visible';
        }
        
        // Remove hover action buttons in clone
        const actionButtons = clonedDoc.querySelectorAll('.row-action-btn');
        actionButtons.forEach(b => b.remove());

        const clonedSheet = clonedDoc.querySelector('.invoice-sheet');
        if (clonedSheet) {
          clonedSheet.style.transform = 'none';
          clonedSheet.style.boxShadow = 'none';
          clonedSheet.style.margin = '0';
          clonedSheet.style.width = '850px';
          clonedSheet.style.position = 'relative';
        }
      }
    }).then(canvas => {
      const link = document.createElement('a');
      link.download = fileName;
      link.href = canvas.toDataURL('image/png');
      link.click();
      setIsExporting(false);
      workspace.scrollTop = originalScrollTop;
    }).catch(err => {
      console.error("Export error:", err);
      alert("Có lỗi xảy ra khi tạo file ảnh. Hãy thử lại!");
      setIsExporting(false);
      workspace.scrollTop = originalScrollTop;
    });
  };

  const copyInvoiceImage = () => {
    if (!invoiceSheetRef.current) return;
    setIsCopying(true);

    if (document.activeElement) {
      document.activeElement.blur();
    }

    const sheet = invoiceSheetRef.current;
    const workspace = document.querySelector('.preview-workspace');
    const originalScrollTop = workspace.scrollTop;
    workspace.scrollTop = 0;

    html2canvas(sheet, {
      scale: 4, // Quadruple DPI resolution for crisp text and graphics
      useCORS: true,
      backgroundColor: '#ffffff',
      logging: false,
      onclone: (clonedDoc) => {
        const wrapper = clonedDoc.querySelector('.invoice-container-wrapper');
        if (wrapper) {
          wrapper.style.display = 'block';
          wrapper.style.padding = '0';
          wrapper.style.height = 'auto';
          wrapper.style.overflow = 'visible';
        }
        
        const actionButtons = clonedDoc.querySelectorAll('.row-action-btn');
        actionButtons.forEach(b => b.remove());

        const clonedSheet = clonedDoc.querySelector('.invoice-sheet');
        if (clonedSheet) {
          clonedSheet.style.transform = 'none';
          clonedSheet.style.boxShadow = 'none';
          clonedSheet.style.margin = '0';
          clonedSheet.style.width = '850px';
          clonedSheet.style.position = 'relative';
        }
      }
    }).then(canvas => {
      canvas.toBlob(blob => {
        if (!blob) {
          throw new Error("Không thể tạo file Blob!");
        }
        navigator.clipboard.write([
          new ClipboardItem({
            [blob.type]: blob
          })
        ]).then(() => {
          setIsCopying(false);
          setCopiedSuccess(true);
          setTimeout(() => {
            setCopiedSuccess(false);
          }, 2000);
        }).catch(err => {
          console.error("Clipboard write error:", err);
          throw err;
        });
      }, 'image/png');
      workspace.scrollTop = originalScrollTop;
    }).catch(err => {
      console.error("Copy error:", err);
      alert("Không thể sao chép ảnh vào clipboard. Có thể do trình duyệt không hỗ trợ hoặc chặn quyền truy cập!");
      setIsCopying(false);
      workspace.scrollTop = originalScrollTop;
    });
  };

  // Calculations
  const totalQty = buildItems.reduce((sum, item) => sum + item.quantity, 0);
  const grandTotal = buildItems.reduce((sum, item) => sum + (item.price * item.quantity), 0);

  // Dynamic lists definitions
  const uniqueCategories = [
    'TẤT CẢ',
    ...Array.from(new Set(catalog.map((p) => p.category.toUpperCase()))).sort((a, b) => {
      const idxA = CATEGORY_ORDER.indexOf(a);
      const idxB = CATEGORY_ORDER.indexOf(b);
      const valA = idxA === -1 ? 999 : idxA;
      const valB = idxB === -1 ? 999 : idxB;
      return valA - valB;
    })
  ];

  const filteredCatalog = catalog.filter(item => {
    const query = searchQuery.toLowerCase().trim();
    const matchesCategory = (activeCategory === 'TẤT CẢ' || item.category.toUpperCase() === activeCategory);
    const matchesSearch = (item.name.toLowerCase().includes(query) || item.category.toLowerCase().includes(query));
    return matchesCategory && matchesSearch;
  });

  return (
    <div className="app-container">
      {/* LEFT SIDEBAR: Builder Controls */}
      <aside className="control-panel">
        <header className="panel-header">
          <div className="logo-area">
            <Cpu className="app-icon" />
            <h1>PC Builder Studio</h1>
          </div>
          <p className="subtitle font-vietnam">Thiết lập cấu hình & Xuất hóa đơn ảnh</p>
        </header>

        {/* Section: Presets & Actions */}
        <section className="control-section">
          <h2 className="section-title"><PackageOpen /> Cấu Hình Mẫu</h2>
          <div className="presets-container">
            <div className="presets-list">
              {presetBuilds.length === 0 ? (
                <div style={{ padding: '16px', textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.8rem' }}>
                  Chưa có cấu hình mẫu nào
                </div>
              ) : (
                presetBuilds.map((preset) => {
                  const totalPrice = preset.items.reduce((sum, x) => sum + (x.price * (x.quantity || 1)), 0);
                  return (
                    <div
                      key={preset.id}
                      className={`preset-item ${draggingId === preset.id ? 'dragging' : ''}`}
                      draggable
                      onDragStart={(e) => handleDragStart(e, preset.id)}
                      onDragOver={handleDragOver}
                      onDrop={(e) => handleDrop(e, preset.id)}
                      onDragEnd={handleDragEnd}
                      data-id={preset.id}
                    >
                      <div className="preset-drag-handle" title="Kéo để sắp xếp">
                        <GripVertical style={{ width: '14px', height: '14px' }} />
                      </div>
                      <div className="preset-info" onClick={() => loadPresetByKey(preset.id)} title={`Tải cấu hình: ${preset.name}`}>
                        <span className="preset-name">{preset.name}</span>
                        <span className="preset-meta" style={{ color: '#60a5fa', fontWeight: 700 }}>
                          {totalPrice > 0 ? formatNumber(totalPrice) + 'đ' : '0đ'}
                        </span>
                      </div>
                      <div className="preset-actions">
                        <button className="btn-preset-action btn-view" onClick={() => loadPresetByKey(preset.id)} title="Nạp cấu hình">
                          <Eye />
                        </button>
                        <button className="btn-preset-action btn-edit" onClick={() => openEditPresetDialog(preset)} title="Sửa tên / Cập nhật">
                          <Edit3 />
                        </button>
                        <button className="btn-preset-action btn-delete" onClick={() => deletePreset(preset.id)} title="Xóa cấu hình">
                          <Trash2 />
                        </button>
                      </div>
                    </div>
                  );
                })
              )}
            </div>
            <button className="btn btn-secondary btn-sm w-100" onClick={openSavePresetDialog}>
              <PlusCircle style={{ width: '15px', height: '15px' }} /> Lưu Cấu Hình Hiện Tại
            </button>
          </div>
          <div className="quick-actions">
            <button className="btn btn-danger btn-sm w-100 mt-2" onClick={clearBuild}>
              <Trash2 style={{ width: '15px', height: '15px' }} /> Xóa Hết Cấu Hình
            </button>
          </div>
          <div className="form-group checkbox-group mt-3" style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <input 
              type="checkbox" 
              id="settings-show-banner" 
              checked={storeProfile.showBanner} 
              onChange={(e) => updateStoreField('showBanner', e.target.checked)} 
            />
            <label htmlFor="settings-show-banner" style={{ fontSize: '0.8rem', color: 'var(--text-muted)', cursor: 'pointer' }}>
              Hiển thị banner quảng cáo phía dưới
            </label>
          </div>
        </section>

        {/* Section: Part Picker */}
        <section className="control-section">
          <h2 className="section-title"><Search /> Chọn Linh Kiện</h2>
          <div className="search-row">
            <div className="search-box">
              <Search className="search-icon" />
              <input 
                type="text" 
                placeholder="Tìm kiếm linh kiện..." 
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
              />
            </div>
            <div className="category-select-wrapper">
              <select value={activeCategory} onChange={(e) => setActiveCategory(e.target.value)}>
                {uniqueCategories.map(cat => (
                  <option key={cat} value={cat}>{cat}</option>
                ))}
              </select>
            </div>
          </div>
          <div className="import-excel-container" style={{ display: 'flex', gap: '8px', marginBottom: '12px' }}>
            <label htmlFor="excel-upload" className="btn btn-secondary btn-sm" style={{ cursor: 'pointer', flex: 2, display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px', margin: 0 }}>
              <FileSpreadsheet style={{ width: '16px', height: '16px', color: 'var(--color-success)' }} /> Nhập Kho từ Excel (XLSX)
            </label>
            <input 
              type="file" 
              id="excel-upload" 
              accept=".xlsx, .xls" 
              style={{ display: 'none' }} 
              onChange={importCatalogFromExcel} 
            />
            <button className="btn btn-danger btn-sm" onClick={clearCatalog} title="Xóa toàn bộ kho hàng" style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '6px' }}>
              <Trash2 style={{ width: '16px', height: '16px' }} /> Xóa Kho
            </button>
          </div>
          <div className="parts-list-container">
            <div className="parts-list">
              {filteredCatalog.length === 0 ? (
                catalog.length === 0 ? (
                  <div style={{ padding: '24px', textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.8rem' }}>
                    <FileSpreadsheet style={{ width: '24px', height: '24px', color: 'var(--color-success)', marginBottom: '8px', display: 'block', marginLeft: 'auto', marginRight: 'auto' }} />
                    Kho hàng đang trống.<br />Vui lòng click nút <strong>"Nhập Kho từ Excel"</strong> ở trên để tải danh sách linh kiện!
                  </div>
                ) : (
                  <div style={{ padding: '16px', textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.8rem' }}>
                    Không tìm thấy linh kiện nào
                  </div>
                )
              ) : (
                filteredCatalog.map(part => (
                  <div key={part.id} className="part-card">
                    <div className="part-info">
                      <div className="part-name" title={part.name}>{part.name}</div>
                      <div className="part-meta">
                        <span style={{ color: 'var(--color-primary)', fontWeight: 600 }}>{part.category}</span>
                        {part.warranty && <span>• BH: {part.warranty}</span>}
                      </div>
                    </div>
                    <div className="part-card-right">
                      <span className="part-price-badge">{part.price > 0 ? formatNumber(part.price) + 'đ' : 'Tặng'}</span>
                      <div className="part-actions">
                        <button className="btn-catalog-action btn-edit" onClick={() => openEditCatalog(part)} title="Chỉnh sửa linh kiện">
                          <Edit3 />
                        </button>
                        <button className="btn-catalog-action btn-delete" onClick={() => deleteCatalogItem(part.id)} title="Xóa khỏi kho">
                          <Trash2 />
                        </button>
                        <button className="btn-catalog-action btn-add" onClick={() => addPartToBuild(part.category, part.name, part.price, part.warranty, 1)} title="Thêm vào hóa đơn">
                          <Plus />
                        </button>
                      </div>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        </section>

        {/* Section: Custom Item Adder */}
        <section className="control-section">
          <h2 className="section-title"><PlusCircle /> Thêm Linh Kiện Tự Do</h2>
          <form className="custom-item-form" onSubmit={handleAddCustomItem}>
            <div className="form-row">
              <div className="form-group flex-2">
                <label htmlFor="custom-name">Tên sản phẩm</label>
                <input 
                  type="text" 
                  id="custom-name" 
                  placeholder="VD: Ryzen 7 5700X..." 
                  value={customName}
                  onChange={(e) => setCustomName(e.target.value)}
                  required 
                />
              </div>
              <div className="form-group flex-1">
                <label htmlFor="custom-category">Phân loại</label>
                <input 
                  type="text" 
                  id="custom-category" 
                  placeholder="VD: CPU" 
                  value={customCategory}
                  onChange={(e) => setCustomCategory(e.target.value)}
                  required 
                />
              </div>
            </div>
            <div className="form-row mt-2">
              <div className="form-group flex-1">
                <label htmlFor="custom-price">Đơn giá (VND)</label>
                <input 
                  type="number" 
                  id="custom-price" 
                  placeholder="VD: 3500000" 
                  min="0" 
                  value={customPrice}
                  onChange={(e) => setCustomPrice(e.target.value)}
                  required 
                />
              </div>
              <div className="form-group flex-1">
                <label htmlFor="custom-warranty">Bảo hành</label>
                <input 
                  type="text" 
                  id="custom-warranty" 
                  placeholder="VD: 36 Tháng" 
                  value={customWarranty}
                  onChange={(e) => setCustomWarranty(e.target.value)}
                />
              </div>
              <div className="form-group flex-half">
                <label htmlFor="custom-qty">S.Lượng</label>
                <input 
                  type="number" 
                  id="custom-qty" 
                  min="1" 
                  value={customQty}
                  onChange={(e) => setCustomQty(parseInt(e.target.value, 10) || 1)}
                  required 
                />
              </div>
            </div>
            <div className="form-row mt-3">
              <button type="button" className="btn btn-secondary flex-1" onClick={saveCustomToCatalog}>
                <Save style={{ width: '15px', height: '15px' }} /> Lưu Vào Kho
              </button>
              <button type="submit" className="btn btn-primary flex-1">
                <Plus style={{ width: '15px', height: '15px' }} /> Hóa Đơn
              </button>
            </div>
          </form>
        </section>

        {/* Section: Info & Tips */}
        <footer className="panel-footer-info">
          <p>
            <Info className="inline-icon" /> <strong>Mẹo:</strong> Bạn có thể click trực tiếp vào chữ, số lượng hoặc đơn giá trên hóa đơn bên phải để chỉnh sửa nhanh!
          </p>
        </footer>
      </aside>

      {/* RIGHT WORKSPACE: Live Preview & Export */}
      <main className="preview-workspace">
        <div className="action-bar">
          <div className="indicator">
            <span className="pulse-dot"></span>
            <span>Xem trước Hóa đơn ảnh (Độ phân giải chuẩn để chia sẻ)</span>
          </div>
          <div className="action-buttons-group" style={{ display: 'flex', gap: '8px' }}>
            <button 
              className="btn btn-export btn-copy" 
              onClick={copyInvoiceImage} 
              style={{ backgroundColor: copiedSuccess ? '#10b981' : 'var(--color-success)', color: '#fff' }}
              disabled={isCopying}
            >
              {isCopying ? (
                <>
                  <Loader2 className="animate-spin" style={{ width: '15px', height: '15px' }} /> Đang tạo ảnh...
                </>
              ) : copiedSuccess ? (
                <>
                  <Check style={{ width: '15px', height: '15px' }} /> Đã sao chép!
                </>
              ) : (
                <>
                  <Copy style={{ width: '15px', height: '15px' }} /> Sao Chép Hóa Đơn (Clipboard)
                </>
              )}
            </button>
            <button className="btn btn-export" onClick={exportInvoiceImage} disabled={isExporting}>
              {isExporting ? (
                <>
                  <Loader2 className="animate-spin" style={{ width: '15px', height: '15px' }} /> Đang tạo ảnh...
                </>
              ) : (
                <>
                  <Download style={{ width: '15px', height: '15px' }} /> Tải Ảnh Hóa Đơn (PNG)
                </>
              )}
            </button>
          </div>
        </div>

        {/* THE INVOICE SHEET (Target for html2canvas) */}
        <div className="invoice-container-wrapper">
          <div id="invoice-sheet" className="invoice-sheet" ref={invoiceSheetRef}>

            {/* Store Header Box Grid */}
            <table className="invoice-header-grid">
              <tbody>
                <tr>
                  <td className="header-cell cell-logo">
                    <div className="logo-hexagon-wrapper">
                      <img src={IMAGES_BASE64.logo} alt="Logo" className="logo-hexagon" />
                    </div>
                  </td>
                  <td className="header-cell cell-info">
                    <StoreEditableField 
                      className="store-name-grid" 
                      value={storeProfile.storeName}
                      onChange={(v) => updateStoreField('storeName', v)}
                    />
                    <div className="store-info-lines">
                      <p>
                        <StoreEditableField 
                          value={storeProfile.address1} 
                          onChange={(v) => updateStoreField('address1', v)} 
                        />
                      </p>
                      <p>
                        <StoreEditableField 
                          value={storeProfile.address2} 
                          onChange={(v) => updateStoreField('address2', v)} 
                        />
                      </p>
                      <p>
                        Hotline:{' '}
                        <StoreEditableField 
                          className="w-auto display-inline"
                          value={storeProfile.phone} 
                          onChange={(v) => updateStoreField('phone', v)} 
                        />
                        &nbsp;Bảo Hành:{' '}
                        <StoreEditableField 
                          className="w-auto display-inline"
                          value={storeProfile.warrantyPhone} 
                          onChange={(v) => updateStoreField('warrantyPhone', v)} 
                        />
                      </p>
                      <p>
                        MST:{' '}
                        <StoreEditableField 
                          value={storeProfile.mst} 
                          onChange={(v) => updateStoreField('mst', v)} 
                        />
                        &nbsp;- Website:{' '}
                        <StoreEditableField 
                          value={storeProfile.website} 
                          onChange={(v) => updateStoreField('website', v)} 
                        />
                      </p>
                    </div>
                  </td>
                  <td className="header-cell cell-title">
                    <StoreEditableField 
                      className="invoice-title-grid" 
                      value={storeProfile.title}
                      onChange={(v) => updateStoreField('title', v)}
                    />
                    <div className="invoice-date-grid">
                      <StoreEditableField 
                        value={formatInvoiceDate(storeProfile.date) || storeProfile.date}
                        onChange={(v) => {
                          // Try parsing YYYY-MM-DD
                          const parts = v.split('/');
                          if (parts.length === 3) {
                            updateStoreField('date', `${parts[2]}-${parts[1]}-${parts[0]}`);
                          } else {
                            updateStoreField('date', v);
                          }
                        }}
                      />
                    </div>
                  </td>
                </tr>
              </tbody>
            </table>

            {/* Main Build Table */}
            <table className="invoice-table">
              <thead>
                <tr>
                  <th style={{ width: '110px' }}>LINH KIỆN</th>
                  <th style={{ width: '380px' }}>TÊN HÀNG</th>
                  <th style={{ width: '90px' }}>BẢO HÀNH</th>
                  <th style={{ width: '50px' }}>S.LƯỢNG</th>
                  <th style={{ width: '100px' }}>ĐƠN GIÁ</th>
                  <th style={{ width: '120px' }}>THÀNH TIỀN</th>
                </tr>
              </thead>
              <tbody>
                {buildItems.length === 0 ? (
                  <tr>
                    <td colSpan="6" className="table-empty-message">
                      Chưa chọn linh kiện nào. Hãy tìm kiếm ở bảng bên trái hoặc nạp cấu hình mẫu!
                    </td>
                  </tr>
                ) : (
                  buildItems.map((item) => {
                    const subtotal = item.price * item.quantity;
                    return (
                      <tr key={item.id} className="table-row-wrapper">
                        <td className="cell-category">
                          <EditableCell 
                            value={item.category} 
                            onChange={(val) => handleInlineCellChange(item.id, 'category', val)} 
                          />
                        </td>
                        <td className="cell-name">
                          <EditableCell 
                            value={item.name} 
                            onChange={(val) => handleInlineCellChange(item.id, 'name', val)} 
                          />
                        </td>
                        <td className="cell-warranty">
                          <EditableCell 
                            value={item.warranty} 
                            onChange={(val) => handleInlineCellChange(item.id, 'warranty', val)} 
                          />
                        </td>
                        <td className="cell-qty">
                          <EditableCell 
                            value={item.quantity} 
                            onChange={(val) => handleInlineCellChange(item.id, 'quantity', val)} 
                          />
                        </td>
                        <td className="cell-price">
                          <EditableCell 
                            value={item.price} 
                            isNumeric 
                            onChange={(val) => handleInlineCellChange(item.id, 'price', val)} 
                          />
                        </td>
                        <td className="cell-total">{formatNumber(subtotal)}</td>
                        
                        <button className="row-action-btn" onClick={() => removeBuildItem(item.id)} title="Xóa dòng này">
                          <X style={{ width: '14px', height: '14px' }} />
                        </button>
                      </tr>
                    );
                  })
                )}
              </tbody>
              <tfoot>
                <tr className="total-row">
                  <td colSpan="3" className="total-label text-center">TỔNG CỘNG</td>
                  <td className="total-qty text-center font-bold">{totalQty}</td>
                  <td></td>
                  <td className="grand-total text-right font-bold">{formatNumber(grandTotal)}</td>
                </tr>
              </tfoot>
            </table>

            {/* Disclaimer / Notes */}
            <div className="invoice-disclaimer">
              *{' '}
              <StoreEditableField 
                className="display-inline"
                value={storeProfile.disclaimer} 
                onChange={(v) => updateStoreField('disclaimer', v)} 
              />{' '}
              <span className="font-bold">{formatInvoiceDate(storeProfile.date) || storeProfile.date}</span>
            </div>

            {/* Bottom Promotional Banner */}
            {storeProfile.showBanner && (
              <div className="invoice-banner" style={{ display: 'flex' }}>
                <img src={IMAGES_BASE64.banner} alt="Bảo Hành Tận Nhà - Giao Máy Tận Nhà" className="banner-image" />
              </div>
            )}

          </div>
        </div>
      </main>

      {/* Edit Catalog Item Modal */}
      {isEditCatalogOpen && (
        <div className="modal-overlay active">
          <div className="modal-content">
            <header className="modal-header">
              <h2><Edit3 style={{ width: '18px', height: '18px' }} /> Sửa Linh Kiện Kho</h2>
              <button className="modal-close" onClick={() => setIsEditCatalogOpen(false)}>&times;</button>
            </header>
            <form onSubmit={saveCatalogItem}>
              <div className="form-row">
                <div className="form-group flex-2">
                  <label htmlFor="edit-catalog-name">Tên sản phẩm</label>
                  <input 
                    type="text" 
                    id="edit-catalog-name" 
                    value={editCatalogName}
                    onChange={(e) => setEditCatalogName(e.target.value)}
                    required 
                  />
                </div>
                <div className="form-group flex-1">
                  <label htmlFor="edit-catalog-category">Phân loại</label>
                  <input 
                    type="text" 
                    id="edit-catalog-category" 
                    value={editCatalogCategory}
                    onChange={(e) => setEditCatalogCategory(e.target.value)}
                    required 
                  />
                </div>
              </div>
              <div className="form-row mt-2">
                <div className="form-group flex-1">
                  <label htmlFor="edit-catalog-price">Đơn giá (VND)</label>
                  <input 
                    type="number" 
                    id="edit-catalog-price" 
                    value={editCatalogPrice}
                    onChange={(e) => setEditCatalogPrice(e.target.value)}
                    min="0" 
                    required 
                  />
                </div>
                <div className="form-group flex-1">
                  <label htmlFor="edit-catalog-warranty">Bảo hành</label>
                  <input 
                    type="text" 
                    id="edit-catalog-warranty" 
                    value={editCatalogWarranty}
                    onChange={(e) => setEditCatalogWarranty(e.target.value)}
                  />
                </div>
              </div>
              <div className="modal-actions mt-3">
                <button type="button" className="btn btn-secondary" onClick={() => setIsEditCatalogOpen(false)}>Hủy</button>
                <button type="submit" className="btn btn-primary">Lưu Thay Đổi</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Save/Edit Preset Modal */}
      {isPresetOpen && (
        <div className="modal-overlay active">
          <div className="modal-content">
            <header className="modal-header">
              <h2><PackageOpen style={{ width: '18px', height: '18px' }} /> {editingPresetId ? 'Sửa Cấu Hình Mẫu' : 'Lưu Cấu Hình Mẫu'}</h2>
              <button className="modal-close" onClick={() => setIsPresetOpen(false)}>&times;</button>
            </header>
            <form onSubmit={handleSavePresetSubmit}>
              <div className="form-group">
                <label htmlFor="preset-name">Tên cấu hình mẫu</label>
                <input 
                  type="text" 
                  id="preset-name" 
                  placeholder="VD: Bộ PC Văn Phòng..." 
                  value={presetName}
                  onChange={(e) => setPresetName(e.target.value)}
                  required 
                  style={{ width: '100%', padding: '10px', backgroundColor: 'var(--bg-card)', border: '1px solid var(--border-color)', borderRadius: '6px', color: 'var(--text-main)', fontSize: '0.85rem', outline: 'none', marginTop: '6px' }}
                />
              </div>
              {editingPresetId && (
                <div className="form-group checkbox-group mt-3" style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <input 
                    type="checkbox" 
                    id="preset-update-items" 
                    checked={updatePresetItems}
                    onChange={(e) => setUpdatePresetItems(e.target.checked)}
                  />
                  <label htmlFor="preset-update-items" style={{ fontSize: '0.8rem', color: 'var(--text-muted)', cursor: 'pointer' }}>
                    Cập nhật linh kiện bằng cấu hình hiện tại
                  </label>
                </div>
              )}
              <div className="modal-actions mt-3" style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '16px' }}>
                <button type="button" className="btn btn-secondary" onClick={() => setIsPresetOpen(false)}>Hủy</button>
                <button type="submit" className="btn btn-primary">{editingPresetId ? 'Lưu Thay Đổi' : 'Lưu Cấu Hình'}</button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
