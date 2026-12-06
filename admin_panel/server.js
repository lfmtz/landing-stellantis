const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const { exec } = require('child_process');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.static(path.join(__dirname, '..')));

// Create upload directories if they don't exist
const baseImgDir = path.join(__dirname, '..', 'imagenes');
if (!fs.existsSync(baseImgDir)) {
  fs.mkdirSync(baseImgDir, { recursive: true });
}
const baseFichasDir = path.join(__dirname, '..', 'fichas');
if (!fs.existsSync(baseFichasDir)) {
  fs.mkdirSync(baseFichasDir, { recursive: true });
}

// Config Multer for image uploads
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const brand = req.params.brand || 'general';
    const dest = path.join(baseImgDir, brand);
    if (!fs.existsSync(dest)) {
      fs.mkdirSync(dest, { recursive: true });
    }
    cb(null, dest);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1e9);
    const ext = path.extname(file.originalname);
    cb(null, `${req.params.brand || 'auto'}-${uniqueSuffix}${ext}`);
  }
});
const upload = multer({ storage });
const csvUpload = multer({ storage: multer.memoryStorage() });

// Config Multer for Ficha Técnica (HTML / PDF) uploads
const fichaStorage = multer.diskStorage({
  destination: (req, file, cb) => {
    if (!fs.existsSync(baseFichasDir)) {
      fs.mkdirSync(baseFichasDir, { recursive: true });
    }
    cb(null, baseFichasDir);
  },
  filename: (req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase() || '.html';
    const baseName = path.basename(file.originalname, path.extname(file.originalname))
      .toLowerCase()
      .replace(/[^a-z0-9_-]+/g, '-')
      .replace(/^-+|-+$/g, '') || ('ficha-' + Date.now());
    cb(null, `${baseName}${ext}`);
  }
});
const fichaUpload = multer({ storage: fichaStorage });

const DATA_FILE = path.join(__dirname, 'data.json');

// Read database helper
function readData() {
  try {
    if (!fs.existsSync(DATA_FILE)) {
      return {};
    }
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch (error) {
    console.error('Error reading database:', error);
    return {};
  }
}

// Write database helper
function writeData(data) {
  try {
    fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2), 'utf8');
  } catch (error) {
    console.error('Error writing database:', error);
  }
}

// Optimize Cloudinary URLs helper
function optimizeCloudinaryUrl(url, brand = '') {
  if (!url || typeof url !== 'string') return url;
  if (url.includes('cloudinary.com') && url.includes('/image/upload/') && !url.includes('e_background_removal')) {
    // Para fondos de pantalla, banners panorámicos y popups: NO recortar a 800x600 ni forzar g_auto (eso descoloca y recorta el fondo)
    if (brand === 'background' || brand === 'banner') {
      let cleaned = url.replace(/\/w_\d+,h_\d+,c_[^/]+,g_[^/]+/, '');
      cleaned = cleaned.replace(/image\/upload\/[^/]+\/(v\d+)/, (m, v) => `image/upload/f_auto,q_auto/${v}`);
      if (!cleaned.includes('f_auto,q_auto')) {
        cleaned = cleaned.replace('image/upload/', 'image/upload/f_auto,q_auto/');
      }
      return cleaned;
    }

    const hasResize = /\/(?:[^/]*,)?(w_|h_|c_)/.test(url);
    if (!hasResize) {
      const targetOpts = brand === 'demos'
        ? 'w_1080,h_1080,c_fill,g_auto,f_auto,q_auto'
        : 'w_800,h_600,c_fill,g_auto,f_auto,q_auto';
      // Replace either image/upload/v123... or image/upload/f_auto,q_auto/v123...
      if (/image\/upload\/(?:[^/]+\/)?(v\d+\/)/.test(url)) {
        return url.replace(/(image\/upload\/)(?:[^/]+\/)?(v\d+\/)/, `$1${targetOpts}/$2`);
      }
      return url.replace('image/upload/', `image/upload/${targetOpts}/`);
    } else {
      if (!url.includes('f_auto') || !url.includes('q_auto')) {
        return url.replace(/(image\/upload\/)([^/]+)\/(v\d+)/, (match, p1, p2, p3) => {
          let opts = p2;
          if (!opts.includes('f_auto')) opts += ',f_auto';
          if (!opts.includes('q_auto')) opts += ',q_auto';
          return p1 + opts + '/' + p3;
        });
      }
    }
  }
  return url;
}

// Optimize Cloudinary Video URLs helper
function optimizeCloudinaryVideoUrl(url) {
  if (!url || typeof url !== 'string') return url;
  if (url.includes('cloudinary.com') && url.includes('/video/upload/')) {
    if (!url.includes('/w_') && !url.includes('/h_') && !url.includes('/c_')) {
      return url.replace(/(video\/upload\/)(v\d+)/, '$1f_auto,q_auto,w_800,c_limit/$2');
    } else {
      if (!url.includes('f_auto') || !url.includes('q_auto')) {
        return url.replace(/(video\/upload\/)([^/]+)\/(v\d+)/, (match, p1, p2, p3) => {
          let opts = p2;
          if (!opts.includes('f_auto')) opts += ',f_auto';
          if (!opts.includes('q_auto')) opts += ',q_auto';
          return p1 + opts + '/' + p3;
        });
      }
    }
  }
  return url;
}

// Generate automatic JPG Poster for Cloudinary videos
function getCloudinaryVideoPoster(url) {
  if (!url || typeof url !== 'string') return '';
  if (url.includes('cloudinary.com') && url.includes('/video/upload/')) {
    let poster = url;
    if (poster.includes('/video/upload/v')) {
      poster = poster.replace(/(video\/upload\/)(v\d+)/, '$1f_auto,q_auto,so_1,w_800,c_limit/$2');
    } else if (poster.includes('/video/upload/')) {
      poster = poster.replace(/(video\/upload\/)([^/]+)\/(v\d+)/, (match, p1, p2, p3) => {
        let opts = p2;
        if (!opts.includes('so_')) opts += ',so_1';
        if (!opts.includes('f_auto')) opts += ',f_auto';
        if (!opts.includes('q_auto')) opts += ',q_auto';
        if (!opts.includes('w_')) opts += ',w_800,c_limit';
        return p1 + opts + '/' + p3;
      });
    }
    // Replace extension with .jpg
    poster = poster.replace(/\.[a-zA-Z0-9]+$/, '.jpg');
    return poster;
  }
  return '';
}

// Parse CSV text respecting quoted fields (RFC 4180 compliant)
function parseCsv(text) {
  const result = [];
  let row = [''];
  let inQuotes = false;
  let delimiter = null;

  const sample = text.slice(0, 500);
  if (sample.includes(';')) delimiter = ';';
  else if (sample.includes('\t')) delimiter = '\t';
  else delimiter = ',';

  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    const nextChar = text[i + 1];

    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        row[row.length - 1] += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === delimiter && !inQuotes) {
      row.push('');
    } else if ((char === '\r' || char === '\n') && !inQuotes) {
      if (char === '\r' && nextChar === '\n') {
        i++;
      }
      if (row.length > 1 || row[0] !== '') {
        result.push(row);
      }
      row = [''];
    } else {
      row[row.length - 1] += char;
    }
  }
  if (row.length > 1 || row[0] !== '') {
    result.push(row);
  }
  return result;
}

// Get all promos
app.get('/api/promos', (req, res) => {
  res.json(readData());
});

// Add a promotion (supports text and image upload, single or multiple)
app.post('/api/promos/:brand', upload.fields([{ name: 'image', maxCount: 1 }, { name: 'images', maxCount: 50 }]), (req, res) => {
  const { brand } = req.params;
  const data = readData();

  if (!data[brand]) {
    data[brand] = [];
  }

  // Parse details
  const rawBenefits = req.body.benefits ? JSON.parse(req.body.benefits) : [];
  const benefits = Array.isArray(rawBenefits) ? rawBenefits.map(b => (typeof b === 'string' ? b.trim() : '')).filter(b => b.length > 0) : [];
  
  // Base image path (single image upload)
  let imgPath = req.body.imageURL || req.body.existingImage || '';
  if (req.files && req.files['image'] && req.files['image'][0]) {
    imgPath = `imagenes/${brand}/${req.files['image'][0].filename}`;
  }

  // Multiple images gallery processing
  let finalImages = [];
  if (req.body.imagesData) {
    try {
      const imagesData = JSON.parse(req.body.imagesData);
      imagesData.forEach(item => {
        if (item.type === 'url') {
          finalImages.push(item.val);
        } else if (item.type === 'file') {
          const fileIndex = item.index;
          if (req.files && req.files['images'] && req.files['images'][fileIndex]) {
            finalImages.push(`imagenes/${brand}/${req.files['images'][fileIndex].filename}`);
          }
        }
      });
    } catch (e) {
      console.error('Error parsing imagesData:', e);
    }
  }

  // Prioritize cover image (imgPath) as the first item of finalImages
  if (imgPath) {
    const existingIndex = finalImages.indexOf(imgPath);
    if (existingIndex > -1) {
      finalImages.splice(existingIndex, 1);
    }
    finalImages.unshift(imgPath);
  } else if (finalImages.length > 0) {
    imgPath = finalImages[0];
  }

  // Parse videos (Cloudinary / MP4)
  let videos = [];
  if (req.body.videos) {
    try {
      const parsedVideos = typeof req.body.videos === 'string' ? JSON.parse(req.body.videos) : req.body.videos;
      if (Array.isArray(parsedVideos)) {
        videos = parsedVideos.map(v => {
          if (typeof v === 'string') {
            return { url: v.trim(), title: '' };
          }
          return {
            url: v.url ? v.url.trim() : '',
            title: v.title ? v.title.trim() : ''
          };
        }).filter(v => v.url.length > 0);
      }
    } catch (e) {
      console.error('Error parsing videos:', e);
    }
  } else if (req.body.id) {
    const existing = (data[brand] || []).find(p => p.id === req.body.id);
    if (existing && existing.videos) {
      videos = existing.videos;
    }
  }

  const newPromo = {
    id: req.body.id || `${brand}-${Date.now()}`,
    name: req.body.name,
    km: req.body.km || '',
    listPrice: req.body.listPrice || '',
    price: req.body.price,
    image: imgPath,
    images: finalImages, // Save gallery array
    videos: videos, // Save videos array
    whatsapp: req.body.whatsapp || `https://wa.me/525521787900?text=Hola,%20me%20interesa%20la%20gama%20${brand}`,
    description: req.body.description || '',
    descriptionSize: req.body.descriptionSize || '1.0rem',
    descriptionColor: req.body.descriptionColor || '#333333',
    benefits: benefits,
    fichaTecnica: req.body.fichaTecnica ? req.body.fichaTecnica.trim() : '',
    legal: req.body.legal || '* Promoción válida el mes en curso.',
    accentColor: req.body.accentColor || '#CC4400',
    underlineStyle: req.body.underlineStyle || 'solid',
    category: req.body.category || 'suv',
    promoMes: req.body.promoMes ? req.body.promoMes.trim() : '',
    promoMesTag: req.body.promoMesTag ? req.body.promoMesTag.trim() : '',
    promoMesIcon: req.body.promoMesIcon ? req.body.promoMesIcon.trim() : '💳',
    promoMes2: req.body.promoMes2 ? req.body.promoMes2.trim() : '',
    promoMes2Tag: req.body.promoMes2Tag ? req.body.promoMes2Tag.trim() : '',
    promoMes2Icon: req.body.promoMes2Icon ? req.body.promoMes2Icon.trim() : '🎄',
    carouselInterval: req.body.carouselInterval !== undefined ? (parseFloat(req.body.carouselInterval) || 0) : 0
  };

  const existingIndex = data[brand].findIndex(p => p.id === newPromo.id);
  if (existingIndex > -1) {
    data[brand][existingIndex] = newPromo; // Edit
  } else {
    // Check if a specific insert position was requested
    const insertPosition = req.body.insertPosition || 'end';
    if (insertPosition === 'start') {
      data[brand].unshift(newPromo);
    } else if (insertPosition.startsWith('after:')) {
      const targetId = insertPosition.slice(6);
      const targetIdx = data[brand].findIndex(p => p.id === targetId);
      if (targetIdx > -1) {
        data[brand].splice(targetIdx + 1, 0, newPromo);
      } else {
        data[brand].push(newPromo);
      }
    } else if (insertPosition.startsWith('before:')) {
      const targetId = insertPosition.slice(7);
      const targetIdx = data[brand].findIndex(p => p.id === targetId);
      if (targetIdx > -1) {
        data[brand].splice(targetIdx, 0, newPromo);
      } else {
        data[brand].push(newPromo);
      }
    } else {
      data[brand].push(newPromo); // Add new at the end
    }
  }

  writeData(data);

  // Re-generate the HTML files for this brand and main landing
  generateHtmlForBrand(brand, data[brand]);
  generateIndexHtml(data);
  generatePortalHtml(data);

  res.json({ success: true, promo: newPromo });
});

// Reorder promotions for a brand
app.post('/api/promos/:brand/reorder', (req, res) => {
  const { brand } = req.params;
  const { orderedIds } = req.body;
  const data = readData();

  if (!data[brand] || !Array.isArray(orderedIds)) {
    return res.status(400).json({ error: 'Parámetros inválidos' });
  }

  const existingMap = new Map();
  data[brand].forEach(p => existingMap.set(p.id, p));

  const reordered = [];
  orderedIds.forEach(id => {
    if (existingMap.has(id)) {
      reordered.push(existingMap.get(id));
      existingMap.delete(id);
    }
  });

  // Preserve any promo that was not in the orderedIds list
  existingMap.forEach(p => reordered.push(p));

  data[brand] = reordered;
  writeData(data);

  // Re-generate the HTML files for this brand and main landing
  generateHtmlForBrand(brand, data[brand]);
  generateIndexHtml(data);
  generatePortalHtml(data);

  res.json({ success: true, count: data[brand].length });
});

// Delete a promotion
app.delete('/api/promos/:brand/:id', (req, res) => {
  const { brand, id } = req.params;
  const data = readData();

  if (data[brand]) {
    data[brand] = data[brand].filter(p => p.id !== id);
    writeData(data);
    generateHtmlForBrand(brand, data[brand]);
    generateIndexHtml(data);
    generatePortalHtml(data);
    return res.json({ success: true });
  }

  res.status(404).json({ error: 'Brand not found' });
});

// Duplicate a promotion
app.post('/api/promos/:brand/:id/duplicate', (req, res) => {
  const { brand, id } = req.params;
  const data = readData();

  if (!data[brand]) {
    return res.status(404).json({ error: 'Marca no encontrada' });
  }

  const promoIndex = data[brand].findIndex(p => p.id === id);
  if (promoIndex === -1) {
    return res.status(404).json({ error: 'Vehículo no encontrado' });
  }

  const originalPromo = data[brand][promoIndex];
  const duplicatedPromo = JSON.parse(JSON.stringify(originalPromo));
  duplicatedPromo.id = `${brand}-${Date.now()}`;
  
  // Custom suffix or default (Copia)
  const suffix = req.body && req.body.suffix !== undefined ? req.body.suffix : ' (Copia)';
  duplicatedPromo.name = originalPromo.name ? `${originalPromo.name}${suffix}` : 'Vehículo Copia';

  // Insert immediately after original promo
  data[brand].splice(promoIndex + 1, 0, duplicatedPromo);

  writeData(data);

  // Re-generate pages
  generateHtmlForBrand(brand, data[brand]);
  generateIndexHtml(data);
  generatePortalHtml(data);

  res.json({ success: true, promo: duplicatedPromo });
});

// List available Fichas Técnicas in /fichas folder
app.get('/api/fichas', (req, res) => {
  try {
    if (!fs.existsSync(baseFichasDir)) {
      return res.json({ files: [] });
    }
    const files = fs.readdirSync(baseFichasDir)
      .filter(f => /\.(html?|pdf)$/i.test(f))
      .map(f => ({
        name: f,
        path: `fichas/${f}`,
        type: /\.html?$/i.test(f) ? 'html' : 'pdf'
      }));
    res.json({ files });
  } catch (err) {
    console.error('Error listing fichas:', err);
    res.status(500).json({ error: 'No se pudo leer la carpeta de fichas' });
  }
});

// Upload an HTML or PDF Ficha Técnica file to /fichas
app.post('/api/upload-ficha', fichaUpload.single('fichaFile'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No se subió ningún archivo de ficha técnica' });
  }
  const relPath = `fichas/${req.file.filename}`;
  res.json({
    success: true,
    filename: req.file.filename,
    path: relPath,
    type: /\.html?$/i.test(req.file.filename) ? 'html' : 'pdf'
  });
});

const VALID_VEHICLE_BRANDS = ['ram', 'dodge', 'jeep', 'fiat', 'peugeot', 'leapmotor', 'demos'];

const EXPORT_COLUMNS = [
  'ID',
  'Marca',
  'Tipo',
  'Auto',
  'Destacado_Portada',
  'Precio_Lista',
  'Precio_Promocion',
  'Cartelon_Promo',
  'Etiqueta_Cartelon',
  'Icono_Cartelon',
  'Cartelon_Promo_2',
  'Etiqueta_Cartelon_2',
  'Icono_Cartelon_2',
  'Descripcion',
  'Beneficios'
];

// Convierte HTML de descripción (<span style="color: red; font-weight: bold;"><b>...</b></span>) a formato limpio [[...]] para Excel
function htmlDescriptionToExcel(desc) {
  if (!desc || typeof desc !== 'string') return '';
  let out = desc.replace(/\r\n/g, '\n');
  const spanRegex = /<span\s+style=["']\s*color:\s*([^;"']+)\s*;\s*font-weight:\s*bold\s*;?\s*["']\s*>((?:(?!<span\b)[\s\S])*?)<\/span>/gi;
  let prev;
  do {
    prev = out;
    out = out.replace(spanRegex, (match, rawColor, inner) => {
      const color = String(rawColor || 'red').trim();
      const cleanInner = inner.replace(/<\/?b>/gi, '');
      const leadMatch = cleanInner.match(/^\s+/);
      const trailMatch = cleanInner.match(/\s+$/);
      const lead = leadMatch ? leadMatch[0] : '';
      const trail = (trailMatch && cleanInner.trim().length > 0) ? trailMatch[0] : '';
      let core = cleanInner.trim();
      if (!core) return lead + trail;
      const nestedBracket = core.match(/^\[\[(?:(#[0-9a-fA-F]{3,8}|[a-zA-Z]+):)?([\s\S]+)\]\]$/);
      if (nestedBracket) {
        core = nestedBracket[2];
      }
      if (color.toLowerCase() === 'red') {
        return `${lead}[[${core}]]${trail}`;
      }
      return `${lead}[[${color}:${core}]]${trail}`;
    });
  } while (out !== prev);

  out = out.replace(/<b>([\s\S]*?)<\/b>/gi, '**$1**');
  return out;
}

// Convierte formato amigable [[monto]] / [[#color:texto]] / **negritas** de Excel de vuelta al HTML de las tarjetas
function excelDescriptionToHtml(text) {
  if (text === undefined || text === null) return '';
  let out = String(text).replace(/\r\n/g, '\n');
  out = out.replace(/\[\[(#[0-9a-fA-F]{3,8}|[a-zA-Z]+):([\s\S]+?)\]\]/g, (m, col, inner) => {
    return `<span style="color: ${col}; font-weight: bold;"><b>${inner}</b></span>`;
  });
  out = out.replace(/\[\[([\s\S]+?)\]\]/g, (m, inner) => {
    return `<span style="color: red; font-weight: bold;"><b>${inner}</b></span>`;
  });
  out = out.replace(/\*\*([\s\S]+?)\*\*/g, '<b>$1</b>');
  return out;
}

function benefitsToExcel(benefits) {
  if (!Array.isArray(benefits)) return '';
  return benefits
    .map(b => (typeof b === 'string' ? b.trim() : ''))
    .filter(b => b.length > 0)
    .join('\n');
}

function excelToBenefits(text) {
  if (text === undefined || text === null) return [];
  const raw = String(text).trim();
  if (!raw) return [];
  const parts = raw.includes('\n') ? raw.split(/\r?\n/) : raw.split('|');
  return parts
    .map(line => line.replace(/^\s*(?:[•●▪▸►]\s*)?/, '').trim())
    .filter(line => line.length > 0);
}

function buildExportRows(dbData, filter = 'ambos') {
  const cleanFilter = String(filter || 'ambos').toLowerCase();
  const featured = (dbData.landing && dbData.landing.featuredCar) || {};
  const activeFeaturedKey = (featured.enabled && featured.vehicleKey) ? featured.vehicleKey : '';

  let brandsToExport = VALID_VEHICLE_BRANDS;
  if (cleanFilter === 'nuevos') {
    brandsToExport = ['ram', 'dodge', 'jeep', 'fiat', 'peugeot', 'leapmotor'];
  } else if (cleanFilter === 'demos') {
    brandsToExport = ['demos'];
  }

  const rows = [];
  brandsToExport.forEach(b => {
    const vehicles = Array.isArray(dbData[b]) ? dbData[b] : [];
    const tipo = b === 'demos' ? 'DEMO' : 'NUEVO';
    const brandLabel = b === 'demos' ? 'DEMOS' : b.toUpperCase();

    vehicles.forEach(v => {
      const vKey = `${b}::${v.id}`;
      const isFeatured = vKey === activeFeaturedKey;
      const hasPromoBanner = Boolean((v.promoMes && v.promoMes.trim()) || (v.promoMes2 && v.promoMes2.trim()));
      const hasListPrice = Boolean(v.listPrice && v.listPrice.trim());

      if (cleanFilter === 'destacados' && !hasPromoBanner && !hasListPrice && !isFeatured) {
        return;
      }

      rows.push({
        ID: v.id || '',
        Marca: brandLabel,
        Tipo: tipo,
        Auto: v.name || '',
        Destacado_Portada: isFeatured ? 'SI' : '',
        Precio_Lista: v.listPrice || '',
        Precio_Promocion: v.price || '',
        Cartelon_Promo: v.promoMes || '',
        Etiqueta_Cartelon: v.promoMesTag || '',
        Icono_Cartelon: (v.promoMes && v.promoMes.trim()) ? (v.promoMesIcon || '💳') : (v.promoMesIcon || ''),
        Cartelon_Promo_2: v.promoMes2 || '',
        Etiqueta_Cartelon_2: v.promoMes2Tag || '',
        Icono_Cartelon_2: (v.promoMes2 && v.promoMes2.trim()) ? (v.promoMes2Icon || '🎄') : (v.promoMes2Icon || ''),
        Descripcion: htmlDescriptionToExcel(v.description || ''),
        Beneficios: benefitsToExcel(v.benefits || [])
      });
    });
  });

  return rows;
}

function generateExcelWorkbookBuffer(dbData, filter = 'ambos') {
  const rows = buildExportRows(dbData, filter);
  const wb = XLSX.utils.book_new();

  const sheetData = [
    EXPORT_COLUMNS,
    ...rows.map(r => EXPORT_COLUMNS.map(col => r[col] !== undefined ? r[col] : ''))
  ];
  const ws = XLSX.utils.aoa_to_sheet(sheetData);

  ws['!cols'] = [
    { wch: 22 }, // ID
    { wch: 12 }, // Marca
    { wch: 9 },  // Tipo
    { wch: 28 }, // Auto
    { wch: 18 }, // Destacado_Portada
    { wch: 16 }, // Precio_Lista
    { wch: 22 }, // Precio_Promocion
    { wch: 36 }, // Cartelon_Promo
    { wch: 24 }, // Etiqueta_Cartelon
    { wch: 15 }, // Icono_Cartelon
    { wch: 34 }, // Cartelon_Promo_2
    { wch: 24 }, // Etiqueta_Cartelon_2
    { wch: 16 }, // Icono_Cartelon_2
    { wch: 65 }, // Descripcion
    { wch: 50 }  // Beneficios
  ];

  XLSX.utils.book_append_sheet(wb, ws, 'Vehiculos');

  const guideData = [
    ['Columna', 'Cómo usarla en Excel (Guía Rápida)'],
    ['ID', 'No lo modifiques: identifica de forma exacta cada tarjeta aunque existan dos versiones parecidas o le cambies el nombre.'],
    ['Marca / Tipo', 'Informativos (RAM, DODGE, JEEP, FIAT, PEUGEOT, LEAPMOTOR o DEMOS).'],
    ['Auto', 'Nombre visible en la tarjeta. Si lo corriges aquí, también se actualizará en la página.'],
    ['Destacado_Portada', 'Escribe SI en un vehículo para ponerlo como "Auto Destacado en Portada (Oferta Estrella)" en la página principal. Déjalo vacío para no destacar.'],
    ['Precio_Lista', 'Opcional. Precio anterior que se muestra tachado arriba del precio promoción (ej. $521,500). Vacíalo si no deseas precio tachado.'],
    ['Precio_Promocion', 'Precio principal del vehículo (ej. Desde $415,000 o $439,000).'],
    ['Cartelon_Promo', 'Texto grande del cartelón especial (ej. BONO ESPECIAL DE $106,500* o 30 MESES SIN INTERESES). Si lo dejas vacío, se quita el cartelón de esa tarjeta.'],
    ['Etiqueta_Cartelon', 'Subtítulo superior del cartelón (ej. ⭐ PROMO DEL MES, 🔥 TASA PREFERENCIAL, 🎁 OFERTA ESPECIAL, ⚡ LIQUIDACIÓN).'],
    ['Icono_Cartelon', 'Ícono/emoji del cartelón. Opciones sugeridas: 💳  🔥  ⚡  🎁  ⭐  🏷️  🎄  🎉'],
    ['Cartelon_Promo_2 / Etiqueta_2 / Icono_2', 'Opcionales. Segundo cartelón que alterna automáticamente con la 2.ª foto del carrusel o el timer.'],
    ['Descripcion', 'Texto comercial / mensualidades. Pon entre dobles corchetes [[$5,490]] lo que quieras que aparezca resaltado en ROJO y NEGRITAS en la web.'],
    ['Beneficios', 'Lista de características/beneficios del acordeón: pon uno por renglón (Alt + Enter en Excel) o sepáralos con barra vertical ( | ).']
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guideData);
  wsGuide['!cols'] = [{ wch: 34 }, { wch: 110 }];
  XLSX.utils.book_append_sheet(wb, wsGuide, 'Guia_Rapida');

  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

function decodeCsvBuffer(buf) {
  if (buf.length >= 3 && buf[0] === 0xEF && buf[1] === 0xBB && buf[2] === 0xBF) {
    return buf.slice(3).toString('utf8');
  }
  const utf8Str = buf.toString('utf8');
  if (utf8Str.includes('\uFFFD')) {
    return buf.toString('latin1');
  }
  return utf8Str;
}

function normalizeHeaderKey(h) {
  return String(h || '')
    .trim()
    .replace(/^["']|["']$/g, '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function applyMassSpreadsheetUpdate(fileBuffer, originalFilename, dbData) {
  const ext = path.extname(originalFilename || '').toLowerCase();
  const isZipOrOle = fileBuffer && fileBuffer.length >= 4 && (
    (fileBuffer[0] === 0x50 && fileBuffer[1] === 0x4B) ||
    (fileBuffer[0] === 0xD0 && fileBuffer[1] === 0xCF)
  );
  const isExcel = ext === '.xlsx' || ext === '.xls' || isZipOrOle;

  let rawRows = [];
  if (isExcel) {
    const wb = XLSX.read(fileBuffer, { type: 'buffer' });
    const firstSheetName = wb.SheetNames[0];
    if (!firstSheetName) {
      return { updatedCount: 0, featuredUpdated: null };
    }
    const ws = wb.Sheets[firstSheetName];
    rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
  } else {
    let csvText = decodeCsvBuffer(fileBuffer);
    csvText = csvText.replace(/^\s*sep=.\r?\n/i, '');
    rawRows = parseCsv(csvText);
  }

  // Filtrar filas completamente vacías o directivas sep=
  const rows = rawRows.filter(r => {
    if (!Array.isArray(r) || r.length === 0) return false;
    const first = String(r[0] || '').trim().toLowerCase();
    if (r.length === 1 && (first === '' || first.startsWith('sep='))) return false;
    return r.some(cell => String(cell !== undefined && cell !== null ? cell : '').trim() !== '');
  });

  if (rows.length === 0) {
    return { updatedCount: 0, featuredUpdated: null };
  }

  // Detectar fila de encabezados o modo clásico sin encabezados
  const firstRowNorm = rows[0].map(normalizeHeaderKey);
  const headerKeywords = ['id', 'marca', 'brand', 'auto', 'modelo', 'precio', 'precio_promocion', 'cartelon_promo'];
  const hasHeaderRow = firstRowNorm.some(k => headerKeywords.includes(k));

  const colMap = {
    id: -1,
    brand: -1,
    type: -1,
    name: -1,
    featured: -1,
    listPrice: -1,
    price: -1,
    promoMes: -1,
    promoMesTag: -1,
    promoMesIcon: -1,
    promoMes2: -1,
    promoMes2Tag: -1,
    promoMes2Icon: -1,
    description: -1,
    benefits: -1
  };

  let dataStartIndex = 0;
  if (hasHeaderRow) {
    dataStartIndex = 1;
    firstRowNorm.forEach((key, idx) => {
      if (['id', 'id_vehiculo', 'id_auto'].includes(key)) colMap.id = idx;
      else if (['marca', 'brand'].includes(key)) colMap.brand = idx;
      else if (['tipo', 'type'].includes(key)) colMap.type = idx;
      else if (['auto', 'modelo', 'nombre', 'vehiculo', 'model', 'name'].includes(key)) colMap.name = idx;
      else if (['destacado_portada', 'destacado', 'oferta_estrella', 'portada', 'featured'].includes(key)) colMap.featured = idx;
      else if (['precio_lista', 'precio_de_lista', 'list_price', 'listprice'].includes(key)) colMap.listPrice = idx;
      else if (['precio_promocion', 'precio_promo', 'precio', 'nuevo_precio', 'price'].includes(key)) colMap.price = idx;
      else if (['cartelon_promo', 'cartelon_promocion', 'cartelon', 'letrero_promo', 'promo_mes', 'promomes', 'promocion_especial'].includes(key)) colMap.promoMes = idx;
      else if (['etiqueta_cartelon', 'etiqueta_promo', 'tag_cartelon', 'promomestag'].includes(key)) colMap.promoMesTag = idx;
      else if (['icono_cartelon', 'icono_promo', 'promomesicon'].includes(key)) colMap.promoMesIcon = idx;
      else if (['cartelon_promo_2', 'cartelon_2', 'letrero_promo_2', 'promo_mes_2', 'promomes2'].includes(key)) colMap.promoMes2 = idx;
      else if (['etiqueta_cartelon_2', 'etiqueta_promo_2', 'promomes2tag'].includes(key)) colMap.promoMes2Tag = idx;
      else if (['icono_cartelon_2', 'icono_promo_2', 'promomes2icon'].includes(key)) colMap.promoMes2Icon = idx;
      else if (['descripcion', 'description', 'mensualidad_descripcion'].includes(key)) colMap.description = idx;
      else if (['beneficios', 'caracteristicas', 'benefits'].includes(key)) colMap.benefits = idx;
    });
  } else {
    // Formato clásico sin fila de encabezado
    if (rows[0].length >= 4) {
      colMap.brand = 0;
      colMap.type = 1;
      colMap.name = 2;
      colMap.price = 3;
    } else {
      colMap.brand = 0;
      colMap.name = 1;
      colMap.price = 2;
    }
  }

  let updatedCount = 0;
  let selectedFeaturedKey = null;
  let selectedFeaturedName = null;
  let currentFeaturedWasInFileAndCleared = false;
  const prevFeaturedKey = (dbData.landing && dbData.landing.featuredCar && dbData.landing.featuredCar.vehicleKey) || '';

  const getCell = (row, idx) => (idx >= 0 && idx < row.length && row[idx] !== undefined && row[idx] !== null)
    ? String(row[idx]).trim()
    : '';

  for (let rIdx = dataStartIndex; rIdx < rows.length; rIdx++) {
    const row = rows[rIdx];
    const rowId = getCell(row, colMap.id);
    const rawBrand = getCell(row, colMap.brand).toLowerCase();
    const rawType = getCell(row, colMap.type).toUpperCase();
    const rowName = getCell(row, colMap.name);

    let matchedBrand = null;
    let vehicle = null;

    // 1. Búsqueda exacta por ID único
    if (rowId) {
      for (const b of VALID_VEHICLE_BRANDS) {
        const list = Array.isArray(dbData[b]) ? dbData[b] : [];
        const found = list.find(v => v.id === rowId);
        if (found) {
          matchedBrand = b;
          vehicle = found;
          break;
        }
      }
    }

    // 2. Fallback por Marca + Nombre del Auto (o alta automática si es modelo nuevo anexado)
    if (!vehicle && rowName) {
      let targetBrand = rawBrand;
      if (rawType === 'DEMO' || targetBrand === 'demos' || targetBrand === 'autos demo') {
        targetBrand = 'demos';
      }
      if (VALID_VEHICLE_BRANDS.includes(targetBrand)) {
        if (!Array.isArray(dbData[targetBrand])) dbData[targetBrand] = [];
        vehicle = dbData[targetBrand].find(v => (v.name || '').trim().toLowerCase() === rowName.toLowerCase());
        if (vehicle) {
          matchedBrand = targetBrand;
        } else {
          const newPriceVal = getCell(row, colMap.price);
          if (newPriceVal) {
            const defaultBrandColors = {
              ram: '#000000',
              dodge: '#CC4400',
              jeep: '#4A7729',
              fiat: '#B30000',
              peugeot: '#001E62',
              leapmotor: '#3B93A9',
              demos: '#00e5ff'
            };
            const defaultCat = targetBrand === 'ram' ? 'pickup' : targetBrand === 'fiat' ? 'crossover' : targetBrand === 'leapmotor' ? 'electricos' : 'suv';
            const slug = rowName.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || Date.now();
            vehicle = {
              id: rowId || `${targetBrand}-${slug}`,
              name: rowName,
              km: targetBrand === 'demos' ? 'Demo' : '',
              listPrice: '',
              price: newPriceVal,
              image: targetBrand !== 'demos' ? `imagenes/marca_${targetBrand}.jpg` : '',
              images: targetBrand !== 'demos' ? [`imagenes/marca_${targetBrand}.jpg`] : [],
              videos: [],
              whatsapp: `https://wa.me/525521787900?text=${encodeURIComponent('Hola, me interesa el ' + rowName)}`,
              description: '',
              descriptionSize: '1.0rem',
              descriptionColor: '#333333',
              benefits: [],
              fichaTecnica: '',
              legal: '* Imágenes ilustrativas. Consulta versiones disponibles. Aplica términos y condiciones. Pregunta con tu asesor de ventas',
              accentColor: defaultBrandColors[targetBrand] || '#CC4400',
              underlineStyle: 'solid',
              category: defaultCat,
              promoMes: '',
              promoMesTag: '',
              promoMesIcon: '💳'
            };
            dbData[targetBrand].push(vehicle);
            matchedBrand = targetBrand;
          }
        }
      }
    }

    if (!vehicle || !matchedBrand) continue;

    // Actualizar campos presentes en el archivo
    if (colMap.id !== -1 && colMap.name !== -1 && rowName) {
      vehicle.name = rowName;
    }

    if (colMap.listPrice !== -1) {
      vehicle.listPrice = getCell(row, colMap.listPrice);
    }

    if (colMap.price !== -1) {
      const newPrice = getCell(row, colMap.price);
      if (newPrice) {
        vehicle.price = newPrice;
      }
    }

    if (colMap.promoMes !== -1) {
      vehicle.promoMes = getCell(row, colMap.promoMes);
    }
    if (colMap.promoMesTag !== -1) {
      vehicle.promoMesTag = getCell(row, colMap.promoMesTag);
    }
    if (colMap.promoMesIcon !== -1) {
      const iconVal = getCell(row, colMap.promoMesIcon);
      if (iconVal) {
        vehicle.promoMesIcon = iconVal;
      } else if (!vehicle.promoMesIcon) {
        vehicle.promoMesIcon = '💳';
      }
    }

    if (colMap.promoMes2 !== -1) {
      vehicle.promoMes2 = getCell(row, colMap.promoMes2);
    }
    if (colMap.promoMes2Tag !== -1) {
      vehicle.promoMes2Tag = getCell(row, colMap.promoMes2Tag);
    }
    if (colMap.promoMes2Icon !== -1) {
      const icon2Val = getCell(row, colMap.promoMes2Icon);
      if (icon2Val) {
        vehicle.promoMes2Icon = icon2Val;
      } else if (!vehicle.promoMes2Icon) {
        vehicle.promoMes2Icon = '🎄';
      }
    }

    if (colMap.description !== -1) {
      const rawDesc = getCell(row, colMap.description);
      vehicle.description = excelDescriptionToHtml(rawDesc);
    }

    if (colMap.benefits !== -1) {
      const rawBen = (colMap.benefits < row.length && row[colMap.benefits] !== undefined && row[colMap.benefits] !== null)
        ? String(row[colMap.benefits])
        : '';
      vehicle.benefits = excelToBenefits(rawBen);
    }

    if (colMap.featured !== -1) {
      const featVal = getCell(row, colMap.featured).toLowerCase();
      const vKey = `${matchedBrand}::${vehicle.id}`;
      const isMarkedFeatured = ['si', 'sí', 'yes', '1', 'x', 'true', 'activo', 'destacado'].includes(featVal);
      if (isMarkedFeatured) {
        selectedFeaturedKey = vKey;
        selectedFeaturedName = vehicle.name;
      } else if (vKey === prevFeaturedKey) {
        currentFeaturedWasInFileAndCleared = true;
      }
    }

    updatedCount++;
  }

  let featuredUpdated = null;
  if (colMap.featured !== -1) {
    if (!dbData.landing) dbData.landing = {};
    if (!dbData.landing.featuredCar) {
      dbData.landing.featuredCar = { enabled: false, vehicleKey: '', customBadge: '', customTagline: '', customButtonText: '' };
    }
    if (selectedFeaturedKey) {
      dbData.landing.featuredCar.enabled = true;
      dbData.landing.featuredCar.vehicleKey = selectedFeaturedKey;
      featuredUpdated = selectedFeaturedName;
    } else if (currentFeaturedWasInFileAndCleared) {
      dbData.landing.featuredCar.enabled = false;
      featuredUpdated = 'desactivado';
    }
  }

  return { updatedCount, featuredUpdated };
}

// Mass Price & Promotions Upload Endpoint (soporta Excel .xlsx/.xls y .csv)
app.post('/api/upload-csv', csvUpload.single('csvFile'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No se subió ningún archivo' });
  }

  try {
    const dbData = readData();
    const { updatedCount, featuredUpdated } = applyMassSpreadsheetUpdate(
      req.file.buffer,
      req.file.originalname,
      dbData
    );

    if (updatedCount > 0 || featuredUpdated !== null) {
      writeData(dbData);
      VALID_VEHICLE_BRANDS.forEach(b => {
        if (Array.isArray(dbData[b])) {
          generateHtmlForBrand(b, dbData[b]);
        }
      });
      generateIndexHtml(dbData);
    }

    res.json({ success: true, updatedCount, featuredUpdated });
  } catch (err) {
    console.error('Error processing mass upload:', err);
    res.status(500).json({ error: 'No se pudo procesar el archivo. Verifica que sea un Excel (.xlsx) o CSV válido.' });
  }
});

// Native Excel (.xlsx) Download Endpoint con precios, cartelones especiales, destacado, descripción y beneficios
app.get('/api/download-excel', (req, res) => {
  try {
    const dbData = readData();
    const filter = (req.query.filter || req.query.type || 'ambos').toLowerCase();
    const xlsxBuffer = generateExcelWorkbookBuffer(dbData, filter);

    let filename = 'promociones_precios_stellantis_todos.xlsx';
    if (filter === 'destacados') filename = 'promociones_destacadas_stellantis.xlsx';
    else if (filter === 'nuevos') filename = 'promociones_precios_stellantis_nuevos.xlsx';
    else if (filter === 'demos') filename = 'promociones_precios_stellantis_demos.xlsx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=${filename}`);
    res.status(200).send(xlsxBuffer);
  } catch (err) {
    console.error('Error generating Excel download:', err);
    res.status(500).json({ error: 'Error al generar el archivo Excel' });
  }
});

// CSV Mass Price & Promotions Download Endpoint con soporte de filtros (todos, destacados, nuevos, demos)
app.get('/api/download-csv', (req, res) => {
  const dbData = readData();
  const filter = (req.query.filter || req.query.type || 'ambos').toLowerCase();
  const rows = buildExportRows(dbData, filter);

  const escapeCsvCell = val => `"${String(val !== undefined && val !== null ? val : '').replace(/"/g, '""')}"`;
  let csvContent = 'sep=;\n' + EXPORT_COLUMNS.map(escapeCsvCell).join(';') + '\n';
  rows.forEach(r => {
    csvContent += EXPORT_COLUMNS.map(col => escapeCsvCell(r[col])).join(';') + '\n';
  });

  let filename = 'promociones_precios_stellantis_todos.csv';
  if (filter === 'destacados') filename = 'promociones_destacadas_stellantis.csv';
  else if (filter === 'nuevos') filename = 'promociones_precios_stellantis_nuevos.csv';
  else if (filter === 'demos') filename = 'promociones_precios_stellantis_demos.csv';

  res.setHeader('Content-Type', 'text/csv; charset=utf-8');
  res.setHeader('Content-Disposition', `attachment; filename=${filename}`);
  res.status(200).send('\uFEFF' + csvContent); // BOM UTF-8
});

// CSV Demos Template Download Endpoint
app.get('/api/download-demos-template', (req, res) => {
  let csvContent = 'Marca;Modelo;Año;Color;Kilometraje;Precio;Inventario;WhatsApp;Clasificación\n';
  csvContent += 'RAM;1200 Crew Cab Tradesman;2026;Blanco;1500 km;$399,000;2 unidades;https://wa.me/525521787900?text=Hola,%20me%20interesa%20el%20demo%20RAM%201200;pickup\n';
  csvContent += 'Jeep;Compass Limited;2025;Gris;3400 km;$549,000;1 unidad;https://wa.me/525521787900?text=Hola,%20me%20interesa%20el%20demo%20Jeep%20Compass;suv\n';
  csvContent += 'Dodge;Attitude SXT;2025;Rojo;800 km;$359,000;3 unidades;https://wa.me/525521787900?text=Hola,%20me%20interesa%20el%20demo%20Dodge%20Attitude;sedan\n';
  csvContent += 'Fiat;Pulse Audace;2024;Azul;4200 km;$370,000;1 unidad;https://wa.me/525521787900?text=Hola,%20me%20interesa%20el%20demo%20Fiat%20Pulse;crossover\n';
  
  res.setHeader('Content-Type', 'text/csv; charset=utf-8');
  res.setHeader('Content-Disposition', 'attachment; filename=plantilla_inventario_demos.csv');
  res.status(200).send('\uFEFF' + csvContent); // BOM UTF-8
});

// Landing Config Endpoint
app.post('/api/landing-config', (req, res) => {
  const dbData = readData();
  dbData.landing = req.body;
  writeData(dbData);
  
  // Regenerate index.html
  generateIndexHtml(dbData);
  
  // Regenerate all brand pages too since leasingPopupImage might have changed!
  const brands = ['ram', 'dodge', 'jeep', 'fiat', 'peugeot', 'leapmotor', 'demos'];
  brands.forEach(b => {
    generateHtmlForBrand(b, dbData[b] || []);
  });
  
  res.json({ success: true });
});

// Git Sync Endpoint
app.post('/api/git-sync', (req, res) => {
  const rootDir = path.join(__dirname, '..');
  
  exec('git add .', { cwd: rootDir }, (err, stdout, stderr) => {
    if (err) {
      return res.status(500).json({ error: 'Error running git add', details: stderr });
    }
    
    const commitMsg = `Admin Update - ${new Date().toISOString()}`;
    exec(`git commit -m "${commitMsg}"`, { cwd: rootDir }, (err, stdout, stderr) => {
      // It is fine if there is nothing to commit, we can proceed to push anyway or handle it
      exec('git push', { cwd: rootDir }, (err, stdout, stderr) => {
        if (err) {
          return res.status(500).json({ error: 'Error running git push', details: stderr });
        }
        res.json({ success: true, message: 'Git updated and pushed successfully!' });
      });
    });
  });
});

// Helper to group models by their main family name
function getModelFamily(brand, modelName) {
  let cleanModel = modelName.replace(/["']/g, '').replace(/\r?\n|\r/g, ' ').replace(/\s+/g, ' ').trim();
  const brandUpper = brand.toUpperCase();
  if (cleanModel.toUpperCase().startsWith(brandUpper)) {
    cleanModel = cleanModel.slice(brandUpper.length).trim();
  }
  const words = cleanModel.split(' ');
  if (words.length === 0) return brand.toUpperCase() + ' UNIDAD';
  const firstWord = words[0].toUpperCase();
  if (firstWord === 'GRAND' && words[1]) {
    return brand.toUpperCase() + ' ' + firstWord + ' ' + words[1].toUpperCase();
  }
  return brand.toUpperCase() + ' ' + firstWord;
}

// Helper to refine classifications into granular categories
function getAutoClassification(categoryFromCsv, modelName) {
  if (!categoryFromCsv || !modelName) return 'suv';
  const modelUpper = modelName.toUpperCase();
  const catLower = categoryFromCsv.toLowerCase();
  
  if (catLower === 'trabajo' || catLower === 'pickup' || catLower === 'chasis' || catLower === 'van' || catLower === 'vans') {
    if (modelUpper.includes('CHASIS') || modelUpper.includes('CABINA')) {
      return 'chasis';
    }
    if (modelUpper.includes('FURGON') || modelUpper.includes('PARTNER') || modelUpper.includes('MANAGER') || modelUpper.includes('FIORINO') || modelUpper.includes('DUCATO') || modelUpper.includes('EXPERT') || modelUpper.includes('RIFTER') || modelUpper.includes('PROMASTER')) {
      return 'van';
    }
    if (modelUpper.includes('RAM 700') || modelUpper.includes('RAM 1200') || modelUpper.includes('RAM 1500') || modelUpper.includes('BIGHORN') || modelUpper.includes('LARAMIE') || modelUpper.includes('TRADESMAN') || modelUpper.includes('JT') || modelUpper.includes('TUNGSTEN') || modelUpper.includes('PICKUP')) {
      return 'pickup';
    }
  }
  return catLower;
}

// Generate HTML file dynamically for a brand
function generateHtmlForBrand(brand, vehicles) {
  const promoDir = path.join(__dirname, '..', 'paginas_promo');
  if (!fs.existsSync(promoDir)) {
    fs.mkdirSync(promoDir, { recursive: true });
  }

  const rulesPath = path.join(__dirname, 'chatbot_rules.json');
  let chatbotRules = {};
  if (fs.existsSync(rulesPath)) {
    try {
      chatbotRules = JSON.parse(fs.readFileSync(rulesPath, 'utf8'));
    } catch (e) {
      console.error('Error loading chatbot rules:', e);
    }
  }

  const brandColors = {
    ram: '#000000',
    dodge: '#CC4400',
    jeep: '#4A7729',
    fiat: '#B30000',
    peugeot: '#001E62',
    leapmotor: '#3B93A9',
    demos: '#00e5ff'
  };

  const accentColor = brandColors[brand] || '#CC4400';

  const cardsHtml = vehicles.map(v => {
    // Generate benefits list (only non-empty items)
    const validBenefits = (v.benefits || []).map(b => (typeof b === 'string' ? b.trim() : '')).filter(b => b.length > 0);
    const benefitsListHtml = validBenefits.map(b => `
      <li>
        ${b}
      </li>
    `).join('');

    // Ficha Técnica (Interactiva HTML en Modal o Descarga PDF) - Solo aparece si está cargada
    let fichaTecnicaCardBtnHtml = '';
    if (v.fichaTecnica && typeof v.fichaTecnica === 'string' && v.fichaTecnica.trim().length > 0) {
      let ftUrl = v.fichaTecnica.trim();
      const isHtmlFicha = /\.html?(\?.*|#.*)?$/i.test(ftUrl);
      if (!ftUrl.startsWith('http://') && !ftUrl.startsWith('https://') && !ftUrl.startsWith('../') && !ftUrl.startsWith('/')) {
        ftUrl = `../${ftUrl}`;
      }
      if (isHtmlFicha && !/[?&]v=/i.test(ftUrl)) {
        const upperName = (v.name || '').toUpperCase();
        let detectedVer = '';
        if (/\bGT\b/.test(upperName)) detectedVer = 'gt';
        else if (/\bSPORT\b/.test(upperName)) detectedVer = 'sport';
        else if (/\bSXT\b/.test(upperName)) detectedVer = 'sxt';
        if (detectedVer) {
          ftUrl += (ftUrl.includes('?') ? '&' : '?') + `v=${detectedVer}`;
        }
      }
      const safeFtUrl = ftUrl.replace(/'/g, "\\'");
      const safeCarName = (v.name || '').replace(/'/g, "\\'");
      const effectiveAccent = v.accentColor || accentColor;

      if (isHtmlFicha) {
        fichaTecnicaCardBtnHtml = `
          <div class="ficha-card-cta-box" style="margin-top: 14px;">
            <button type="button" class="btn-ficha-interactiva-card" onclick="openFichaModal('${safeFtUrl}', '${safeCarName}', '${brand}', event)" style="width: 100%; display: flex; align-items: center; justify-content: space-between; gap: 10px; background: linear-gradient(135deg, #0a1424 0%, #162642 100%); color: #ffffff; border: 1.5px solid ${effectiveAccent}; padding: 11px 14px; border-radius: 8px; cursor: pointer; font-family: var(--fuente); font-weight: 800; font-size: 0.94rem; letter-spacing: 0.5px; text-transform: uppercase; box-shadow: 0 4px 14px rgba(10, 20, 36, 0.22); transition: all 0.22s ease; text-align: left;">
              <span style="display: inline-flex; align-items: center; gap: 10px; min-width: 0;">
                <span style="width: 30px; height: 30px; border-radius: 6px; background: ${effectiveAccent}; color: #fff; display: inline-flex; align-items: center; justify-content: center; font-size: 0.92rem; flex-shrink: 0; box-shadow: 0 2px 8px rgba(0,0,0,0.3);">
                  <i class="fa-solid fa-layer-group"></i>
                </span>
                <span style="display: flex; flex-direction: column; line-height: 1.15;">
                  <span>Ver Ficha Técnica Interactiva</span>
                  <small style="font-size: 0.68rem; color: #cbd5e1; font-weight: 600; letter-spacing: 0.4px; text-transform: none;">Explorar versiones, colores, video y PDF</small>
                </span>
              </span>
              <span style="display: inline-flex; align-items: center; gap: 5px; font-size: 0.72rem; background: rgba(255,255,255,0.14); padding: 4px 9px; border-radius: 999px; color: #fff; font-weight: 700; flex-shrink: 0;">
                Abrir <i class="fa-solid fa-up-right-and-down-left-from-center" style="font-size: 0.68rem;"></i>
              </span>
            </button>
          </div>
        `;
      } else {
        fichaTecnicaCardBtnHtml = `
          <div class="ficha-card-cta-box" style="margin-top: 14px;">
            <a href="${ftUrl}" target="_blank" rel="noopener" class="btn-ficha-pdf-card" onclick="if(typeof gtag==='function') { gtag('event', 'download_ficha_tecnica', { 'car_name': '${safeCarName}', 'brand_name': '${brand}' }); }" style="width: 100%; display: flex; align-items: center; justify-content: space-between; gap: 10px; background: #f8fafc; color: #0f172a; border: 1.5px solid #cbd5e1; padding: 10px 14px; border-radius: 8px; text-decoration: none; font-family: var(--fuente); font-weight: 800; font-size: 0.92rem; letter-spacing: 0.5px; text-transform: uppercase; transition: all 0.2s ease;">
              <span style="display: inline-flex; align-items: center; gap: 8px;">
                <i class="fa-solid fa-file-pdf" style="color: #ef4444; font-size: 1.15rem;"></i>
                <span>Ver / Descargar Ficha Técnica</span>
              </span>
              <i class="fa-solid fa-arrow-up-right-from-square" style="font-size: 0.8rem; color: #64748b;"></i>
            </a>
          </div>
        `;
      }
    }

    // Highlight style for description
    const textStyle = `font-size: ${v.descriptionSize || '1rem'}; color: ${v.descriptionColor || '#333333'};`;
    const headingStyle = v.underlineStyle !== 'none' 
      ? `border-bottom: 2px ${v.underlineStyle} ${v.accentColor || accentColor}; padding-bottom: 3px; display: inline-block;` 
      : '';

    // Relative image path adjustment (pages are in paginas_promo, so they need to go up one folder '../imagenes/')
    let imageSrc = optimizeCloudinaryUrl(v.image, brand);
    if (imageSrc && !imageSrc.startsWith('http') && !imageSrc.startsWith('../')) {
      imageSrc = `../${imageSrc}`;
    }

    let imgContainerContent = '';
    if (v.images && Array.isArray(v.images) && v.images.length > 1) {
      const slidesHtml = v.images.map((imgUrl, idx) => {
        let src = optimizeCloudinaryUrl(imgUrl, brand);
        if (src && !src.startsWith('http') && !src.startsWith('../')) {
          src = `../${src}`;
        }
        return `
        <div class="carousel-slide">
          <img src="${src}" alt="${v.name} - Foto ${idx+1}" class="card-img-carousel" loading="lazy" />
        </div>`;
      }).join('');

      const indicatorsHtml = v.images.map((_, idx) => `
        <span class="indicator ${idx === 0 ? 'active' : ''}" onclick="setCarouselSlide('${v.id}', ${idx}, event)"></span>
      `).join('');

      const intervalMs = (v.carouselInterval && Number(v.carouselInterval) > 0) ? Math.round(Number(v.carouselInterval) * 1000) : 0;

      imgContainerContent = `
      <div class="carousel" id="carousel-${v.id}" data-interval="${intervalMs}">
        <div class="carousel-track-wrapper">
          <div class="carousel-track">
            ${slidesHtml}
          </div>
        </div>
        <button class="carousel-control prev" aria-label="Foto anterior" onclick="moveCarousel('${v.id}', -1, event)">&#10094;</button>
        <button class="carousel-control next" aria-label="Siguiente foto" onclick="moveCarousel('${v.id}', 1, event)">&#10095;</button>
        <div class="carousel-indicators">
          ${indicatorsHtml}
        </div>
      </div>`;
    } else {
      imgContainerContent = `<img alt="Promoción ${v.name}" class="card-img" decoding="async" height="450" loading="lazy" src="${imageSrc}" width="600"/>`;
    }

    // Video buttons list (compact pills with thumbnails below the car image)
    let videoListBarHtml = '';
    if (v.videos && Array.isArray(v.videos) && v.videos.length > 0) {
      const validVideos = v.videos.filter(vid => {
        const u = typeof vid === 'string' ? vid : (vid.url || '');
        return u.trim().length > 0;
      });

      if (validVideos.length > 0) {
        const videoButtons = validVideos.map((vid, vIdx) => {
          const rawUrl = typeof vid === 'string' ? vid.trim() : (vid.url || '').trim();
          const title = (typeof vid === 'string' ? '' : (vid.title || '')).trim() || `Video ${vIdx + 1}`;
          const optUrl = optimizeCloudinaryVideoUrl(rawUrl);
          const poster = getCloudinaryVideoPoster(rawUrl);
          const isAdas = title.toUpperCase().includes('ADAS') || title.toUpperCase().includes('ALERTA') || title.toUpperCase().includes('COLISIÓN') || title.toUpperCase().includes('COLISION') || title.toUpperCase().includes('PUNTO CIEGO');
          const badgeText = vIdx === 0 && !isAdas ? '▶ Presentación' : (isAdas ? '⚡ ADAS' : `▶ Video ${vIdx + 1}`);

          return `
          <button type="button" class="btn-video-item" onclick="openVideoModal('${optUrl}', '${title.replace(/'/g, "\\'")}', '${brand}', '${v.name.replace(/'/g, "\\'")}', '${(poster || '').replace(/'/g, "\\'")}', event)" title="Ver video completo: ${title}">
            <div class="video-item-thumb-box">
              ${poster ? `<img src="${poster}" alt="${title}" class="video-item-thumb" loading="lazy">` : `<div class="video-item-thumb-placeholder"><i class="fa-solid fa-play"></i></div>`}
              <span class="video-item-play-icon"><i class="fa-solid fa-play"></i></span>
            </div>
            <div class="video-item-text">
              <span class="video-item-badge">${badgeText}</span>
              <span class="video-item-title">${title}</span>
            </div>
          </button>`;
        }).join('');

        videoListBarHtml = `
        <div class="card-video-strip">
          <div class="video-strip-header">
            <span class="video-strip-label"><i class="fa-solid fa-circle-play" style="color: ${v.accentColor || accentColor};"></i> Videos y Sistemas ADAS (${validVideos.length}):</span>
            <span class="video-strip-hint">Toca para reproducir <i class="fa-solid fa-arrow-right" style="font-size: 0.65rem;"></i></span>
          </div>
          <div class="video-strip-list">
            ${videoButtons}
          </div>
        </div>`;
      }
    }

    // Check if there are any details to display in the accordion
    const hasDetails = Boolean(
      (v.km && v.km.trim()) ||
      validBenefits.length > 0 ||
      (v.description && v.description.trim()) ||
      (v.legal && v.legal.trim())
    );

    let detailsAccordionHtml = '';
    if (hasDetails) {
      detailsAccordionHtml = `
          <!-- Acordeón Desplegable de Características, Kilometraje, Ficha Técnica y CTA -->
          <details class="card-details-accordion" ontoggle="if(this.open && typeof gtag==='function'){ gtag('event', 'view_car_details', { 'car_name': '${v.name}', 'brand_name': '${brand}' }); }" style="margin-top: 15px; border-top: 1px solid #f0f0f0; padding-top: 10px;">
            <summary style="cursor: pointer; font-weight: 700; font-family: var(--fuente); color: #111; font-size: 1.05rem; display: flex; justify-content: space-between; align-items: center; padding: 10px 14px; background: #f8f9fa; border-radius: 6px; border: 1px solid #e9ecef; user-select: none; transition: background 0.2s; outline: none;">
              <span><i class="fa-solid fa-list-ul" style="color: ${v.accentColor || accentColor}; margin-right: 6px;"></i> Ver Características y Detalles</span>
              <i class="fa-solid fa-chevron-down accordion-arrow" style="font-size: 0.85rem; color: ${v.accentColor || accentColor}; transition: transform 0.3s ease;"></i>
            </summary>
            <div class="card-accordion-body" style="padding: 15px 5px 5px 5px;">
              ${v.km && v.km.trim() ? `
                <div style="background: #f0f9ff; border: 1px solid #bae6fd; color: #0369a1; padding: 6px 12px; border-radius: 6px; font-weight: bold; font-family: var(--fuente); font-size: 0.95rem; margin-bottom: 12px; display: inline-flex; align-items: center; gap: 6px;">
                  <i class="fa-solid fa-gauge-high"></i> Kilometraje: ${v.km}
                </div>
              ` : ''}

              ${validBenefits.length > 0 ? `
                <div style="margin-bottom: 12px;">
                  <div style="font-weight: bold; font-size: 0.9rem; text-transform: uppercase; color: #555; font-family: var(--fuente); margin-bottom: 6px;">Características Destacadas:</div>
                  <ul class="benefits-list" style="--acento-list: ${v.accentColor || accentColor}; margin: 0; padding-left: 20px;">
                    ${benefitsListHtml}
                  </ul>
                </div>
              ` : ''}

              ${v.description && v.description.trim() ? `
                <div class="promo-main" style="${textStyle} white-space: pre-line; line-height: 1.4; margin-bottom: 12px; background: #fafafa; border-left: 3px solid ${v.accentColor || accentColor}; padding: 10px 12px; border-radius: 0 4px 4px 0;">
                  <span>${v.description}</span>
                </div>
              ` : ''}

              ${v.legal && v.legal.trim() ? `
                <p class="legal" style="font-size: 0.75rem; color: #999; margin: 0; line-height: 1.3;">
                  ${v.legal}
                </p>
              ` : ''}
            </div>
          </details>
      `;
    }

    // Letrero Promocional Destacado del Mes (Opcional - soporta 1 o 2 promociones alternables)
    let promoMesBannerHtml = '';
    let promoMesStickerHtml = '';
    const promoBannersList = [];
    if (v.promoMes && typeof v.promoMes === 'string' && v.promoMes.trim().length > 0) {
      promoBannersList.push({
        text: v.promoMes.trim(),
        tag: (v.promoMesTag && typeof v.promoMesTag === 'string' && v.promoMesTag.trim().length > 0) ? v.promoMesTag.trim() : 'PROMO DEL MES',
        icon: (v.promoMesIcon && typeof v.promoMesIcon === 'string' && v.promoMesIcon.trim().length > 0) ? v.promoMesIcon.trim() : '💳'
      });
    }
    if (v.promoMes2 && typeof v.promoMes2 === 'string' && v.promoMes2.trim().length > 0) {
      promoBannersList.push({
        text: v.promoMes2.trim(),
        tag: (v.promoMes2Tag && typeof v.promoMes2Tag === 'string' && v.promoMes2Tag.trim().length > 0) ? v.promoMes2Tag.trim() : 'PROMO FIN DE AÑO',
        icon: (v.promoMes2Icon && typeof v.promoMes2Icon === 'string' && v.promoMes2Icon.trim().length > 0) ? v.promoMes2Icon.trim() : '🎄'
      });
    }

    const encodedPromosAttr = promoBannersList.length > 1
      ? `data-promos="${encodeURIComponent(JSON.stringify(promoBannersList))}" data-promo-interval="${(v.carouselInterval && Number(v.carouselInterval) > 0) ? Math.round(Number(v.carouselInterval) * 1000) : 3000}"`
      : '';

    if (promoBannersList.length > 0) {
      const firstPromo = promoBannersList[0];
      const pText = firstPromo.text;
      const pTag = firstPromo.tag;
      const pIcon = firstPromo.icon;
      const effectiveAccent = v.accentColor || accentColor;

      // Distintivo compacto flotante en la esquina de la foto
      promoMesStickerHtml = `
        <div class="card-promo-sticker" id="sticker-${v.id}" style="position: absolute; top: 12px; right: 12px; z-index: 15; background: linear-gradient(135deg, ${effectiveAccent}, #0b111e); color: #fff; padding: 6px 14px; border-radius: 30px; font-weight: 800; font-family: var(--fuente); font-size: 0.88rem; letter-spacing: 0.5px; text-transform: uppercase; box-shadow: 0 4px 14px rgba(0,0,0,0.45), 0 0 12px ${effectiveAccent}80; border: 1.5px solid rgba(255,255,255,0.4); display: flex; align-items: center; gap: 6px; pointer-events: none; transition: opacity 0.25s ease, transform 0.25s ease;">
          <span class="sticker-icon" style="font-size: 1.05rem;">${pIcon}</span>
          <span class="sticker-text">${pText}</span>
        </div>
      `;

      // Letrero grande, vistoso y llamativo dentro de la tarjeta
      promoMesBannerHtml = `
        <div class="card-special-promo-banner" id="banner-${v.id}" ${promoBannersList.length > 1 ? `onclick="cycleCardPromoBanner('${v.id}', event)" title="Haz clic para ver la otra promoción"` : ''} style="position: relative; overflow: hidden; background: linear-gradient(135deg, ${effectiveAccent} 0%, #0d1522 100%); border: 2px solid ${effectiveAccent}; border-radius: 8px; padding: 12px 14px; margin-bottom: 15px; box-shadow: 0 6px 18px rgba(0,0,0,0.15), 0 0 16px ${effectiveAccent}40; ${promoBannersList.length > 1 ? 'cursor: pointer;' : ''} transition: opacity 0.25s ease, transform 0.25s ease;">
          <div class="promo-banner-shimmer"></div>
          <div style="display: flex; align-items: center; gap: 12px; position: relative; z-index: 2;">
            <div class="banner-icon" style="background: rgba(255, 255, 255, 0.2); border-radius: 50%; width: 44px; height: 44px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 1.4rem; box-shadow: inset 0 0 8px rgba(255,255,255,0.3); border: 1px solid rgba(255,255,255,0.3);">
              ${pIcon}
            </div>
            <div style="flex-grow: 1; min-width: 0;">
              <div style="font-size: 0.78rem; text-transform: uppercase; letter-spacing: 1px; font-weight: 800; color: #f1f5f9; display: flex; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 2px;">
                <span style="display: inline-flex; align-items: center; gap: 6px;">
                  <span style="display: inline-block; width: 8px; height: 8px; border-radius: 50%; background: #22c55e; box-shadow: 0 0 8px #22c55e; animation: pulseGlow 1.8s infinite;"></span>
                  <span class="banner-tag">${pTag}</span>
                </span>
                ${promoBannersList.length > 1 ? `<span class="banner-step-pill" style="font-size: 0.68rem; background: rgba(255,255,255,0.2); padding: 1px 7px; border-radius: 10px; font-weight: 700;">1/2</span>` : ''}
              </div>
              <div class="banner-text" style="font-size: clamp(1.15rem, 3.8vw, 1.45rem); font-weight: 900; line-height: 1.15; letter-spacing: 0.5px; text-transform: uppercase; color: #ffffff; text-shadow: 0 2px 5px rgba(0,0,0,0.5); font-family: var(--fuente); word-break: break-word;">
                ${pText}
              </div>
            </div>
          </div>
        </div>
      `;
    }

    return `
    <article class="card" id="auto-${v.id}" data-id="${v.id}" ${encodedPromosAttr} data-category="${v.category || 'suv'}" style="border-top: 5px solid ${v.accentColor || accentColor}; border-radius: 8px; overflow: hidden; display: flex; flex-direction: column; justify-content: space-between; box-shadow: 0 4px 12px rgba(0,0,0,0.05); transition: transform 0.2s, box-shadow 0.2s;">
      <div class="img-container" style="cursor: pointer; position: relative;" onclick="if(typeof gtag==='function') { gtag('event', 'click_car_card', { 'car_name': '${v.name}', 'brand_name': '${brand}' }); }">
        ${promoMesStickerHtml}
        ${imgContainerContent}
      </div>
      ${videoListBarHtml}
      
      <div class="card-content" style="padding: 20px; flex-grow: 1; display: flex; flex-direction: column; justify-content: space-between; background: #fff;">
        <div>
          ${promoMesBannerHtml}
          <!-- Badge Comercial -->
          <span class="card-badge-comercial" style="background: #000; color: #fff; padding: 4px 8px; font-weight: bold; font-size: 0.8rem; border-radius: 4px; display: inline-block; margin-bottom: 10px; font-family: var(--fuente); letter-spacing: 0.5px; text-transform: uppercase;">
            ${brand === 'demos' ? 'AUTOS DEMO - LIQUIDACIÓN' : 'TIENDA OFICIAL 0 KM'}
          </span>
          
          <!-- Nombre del Modelo -->
          <h2 class="model-name" style="margin: 0; font-family: var(--fuente); font-size: 1.4rem; font-weight: 700; text-transform: uppercase; color: #111; line-height: 1.2; cursor: pointer;" onclick="if(typeof gtag==='function') { gtag('event', 'click_car_card', { 'car_name': '${v.name}', 'brand_name': '${brand}' }); }">
            <span style="${headingStyle}">${v.name}</span>
          </h2>
          
          <!-- Marca + Icono de Verificado -->
          <div class="brand-subname" style="color: #666; font-size: 0.9rem; margin-top: 5px; display: flex; align-items: center; gap: 4px; font-weight: bold; text-transform: uppercase; font-family: var(--fuente);">
            ${brand.toUpperCase()} <i class="fa-solid fa-circle-check" style="color: #1d9bf0; font-size: 0.85rem;"></i>
          </div>
          
          <!-- Sección de Precios (Lista Tachado + Promoción Destacado) -->
          <div class="price-container" style="margin-top: 15px; border-top: 1px solid #f0f0f0; padding-top: 12px;">
            ${v.listPrice ? `
              <div style="font-size: 1rem; color: #888; text-decoration: line-through; font-family: var(--fuente); font-weight: bold; margin-bottom: 2px;">
                Precio de Lista: ${v.listPrice}
              </div>
            ` : ''}
            <span style="font-size: 0.85rem; color: #777; display: block; text-transform: uppercase; font-weight: bold; letter-spacing: 0.5px; font-family: var(--fuente);">
              ${v.listPrice ? 'Precio Promoción / Liquidación' : 'Desde'}
            </span>
            <div class="model-price" style="color: ${v.accentColor || accentColor}; font-size: 2.2rem; font-weight: bold; font-family: var(--fuente); line-height: 1; margin-top: 2px;">
              ${v.price}
            </div>
          </div>

          ${fichaTecnicaCardBtnHtml}
          
          ${detailsAccordionHtml}
        </div>
      </div>
      
      <!-- Botón de Cotización por WhatsApp (Fijo en la parte inferior) -->
      <div style="padding: 0 20px 20px 20px; background: #fff;">
        <a aria-label="Cotizar ${v.name} por WhatsApp" class="btn-wa" style="background-color: ${v.accentColor || accentColor}; color: #fff; text-decoration: none; padding: 12px; border-radius: 6px; display: flex; align-items: center; justify-content: center; font-weight: bold; gap: 8px; font-size: 1.05rem; transition: background 0.3s; width: 100%; border: none; font-family: var(--fuente); text-transform: uppercase; letter-spacing: 0.5px;" href="${v.whatsapp}" rel="noopener" target="_blank" onclick="if(typeof gtag==='function') { gtag('event', 'click_whatsapp_cotizar', { 'car_name': '${v.name}', 'brand_name': '${brand}' }); }">
          <svg viewBox="0 0 24 24" style="fill: white; width: 18px; height: 18px; display: inline-block; vertical-align: middle;">
            <path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"></path>
          </svg>
          <span>Cotizar por WhatsApp</span>
        </a>
      </div>
    </article>
    `;
  }).join('');

  // Generar enlaces de navegación dinámicos (marcando el activo)
  const brands = ['ram', 'dodge', 'jeep', 'fiat', 'peugeot', 'leapmotor', 'demos'];
  const navLinksHtml = brands.map(b => {
    const activeClass = b === brand ? 'active' : '';
    const label = b === 'demos' ? 'AUTOS DEMO' : b.toUpperCase();
    return `<li><a href="promo-${b}.html" class="nav-item-link ${activeClass}" id="link-${b}">${label}</a></li>`;
  }).join('');
  
  const dbDataLocal = readData();
  const landingConfigLocal = dbDataLocal.landing || {};
  
  const uniqueCategories = new Set();
  vehicles.forEach(v => {
    if (v.category) uniqueCategories.add(v.category.toLowerCase().trim());
  });

  const demosCsv = landingConfigLocal.demosTableCsv || '';

  // Extract from demos CSV if on demos page
  if (brand === 'demos' && demosCsv.trim()) {
    const parsedRows = parseCsv(demosCsv.trim());
    if (parsedRows.length > 0) {
      const headers = parsedRows[0].map(h => h.trim().replace(/^["']|["']$/g, ''));
      const catIdx = headers.findIndex(h => h.toLowerCase().includes('clasificaci') || h.toLowerCase().includes('categor'));
      for (let i = 1; i < parsedRows.length; i++) {
        const cols = parsedRows[i];
          const modelName = (cols[1] || '').trim().replace(/^["']|["']$/g, '');
          let catVal = (cols[catIdx] || 'suv').trim().replace(/^["']|["']$/g, '').trim().toLowerCase();
          catVal = getAutoClassification(catVal, modelName);
          uniqueCategories.add(catVal);
      }
    }
  }

  // Cross-Promotion Section (Related Demos)
  let relatedDemosHtml = '';
  if (brand !== 'demos' && demosCsv.trim()) {
    const parsedRows = parseCsv(demosCsv.trim());
    if (parsedRows.length > 1) {
      const headers = parsedRows[0].map(h => h.trim().replace(/^["']|["']$/g, ''));
      const catIdx = headers.findIndex(h => h.toLowerCase().includes('clasificaci') || h.toLowerCase().includes('categor'));
      
      const relatedRows = parsedRows.slice(1).filter(cols => {
        if (cols.length === 0 || (cols.length === 1 && cols[0] === '')) return false;
        const rowBrand = (cols[0] || '').trim().replace(/^["']|["']$/g, '').trim().toLowerCase();
        return rowBrand === brand.toLowerCase();
      });

      if (relatedRows.length > 0) {
        const familiesMap = {};
        
        relatedRows.forEach(cols => {
          const model = (cols[1] || '').trim().replace(/^["']|["']$/g, '').trim();
          const year = (cols[2] || '').trim().replace(/^["']|["']$/g, '').trim();
          const color = (cols[3] || '').trim().replace(/^["']|["']$/g, '').trim();
          const km = (cols[4] || '').trim().replace(/^["']|["']$/g, '').trim();
          const price = (cols[5] || '').trim().replace(/^["']|["']$/g, '').trim();
          const stock = (cols[6] || '').trim().replace(/^["']|["']$/g, '').trim();
          const wa = (cols[7] || '').trim().replace(/^["']|["']$/g, '').trim();
          let category = catIdx !== -1 ? (cols[catIdx] || 'suv').trim().replace(/^["']|["']$/g, '').trim().toLowerCase() : 'suv';
          category = getAutoClassification(category, model);
          
          uniqueCategories.add(category);

          let displayPrice = price;
          const cleanNum = price.replace(/[^0-9.]/g, '');
          if (cleanNum) {
            const num = parseFloat(cleanNum);
            if (!isNaN(num)) {
              displayPrice = '$' + num.toLocaleString('es-MX', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
            }
          }

          const family = getModelFamily(brand, model);
          if (!familiesMap[family]) {
            familiesMap[family] = [];
          }
          
          familiesMap[family].push({
            model, year, color, km, price: displayPrice, stock, wa, category
          });
        });

        // Build the accordions HTML
        const accordionsHtml = Object.keys(familiesMap).map(familyName => {
          const units = familiesMap[familyName];
          const cardsHtml = units.map(u => `
            <article class="card related-demo-card" data-category="${u.category}" style="border-top-color: ${accentColor}; min-height: 200px; display: flex; flex-direction: column; justify-content: space-between;">
              <div class="card-header" style="padding-top: 15px;">
                <div class="model-info">
                  <span class="badge" style="background: ${accentColor}; color: #fff; padding: 4px 8px; border-radius: 12px; font-size: 0.75rem; text-transform: uppercase; font-weight: bold; display: inline-block; margin-bottom: 5px;">${u.category.toUpperCase()} - DEMO</span>
                  <h2 class="model-name" style="margin-top: 5px; cursor: pointer;" onclick="if(typeof gtag==='function') { gtag('event', 'click_car_card', { 'car_name': '${u.model}', 'brand_name': '${brand}' }); }">${u.model} (${u.year})</h2>
                  <div class="model-price" style="color: ${accentColor}; font-size: 1.35rem; font-weight: bold;">
                    ${u.price}
                  </div>
                </div>
              </div>
              <div class="promo-body" style="padding-top: 0; padding-bottom: 10px;">
                <p style="margin: 3px 0; font-size: 0.9rem; color: #555;">Color: <strong>${u.color}</strong> | Kilometraje: <strong>${u.km}</strong></p>
                <p style="margin: 3px 0; font-size: 0.9rem; color: #555;">Inventario: <strong>${u.stock}</strong></p>
              </div>
              <div class="card-footer" style="padding: 15px; border-top: 1px solid #eee; display: flex; justify-content: flex-end; background: #fafafa;">
                <a aria-label="Cotizar ${u.model} por WhatsApp" class="btn-wa" style="background-color: ${accentColor}; padding: 8px 15px; font-size: 0.9rem; text-decoration: none; border-radius: 4px; display: inline-flex; align-items: center;" href="${u.wa}" rel="noopener" target="_blank" onclick="if(typeof gtag==='function') { gtag('event', 'click_whatsapp_cotizar_related_demo', { 'car_name': '${u.model}', 'brand_name': '${brand}' }); }">
                  <svg viewBox="0 0 24 24" style="fill: white; width: 14px; height: 14px; margin-right: 5px;">
                    <path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"></path>
                  </svg>
                  <span style="color:white; font-weight:bold;">Cotizar Demo</span>
                </a>
              </div>
            </article>
          `).join('');

          return `
          <details class="brand-accordion demo-category-accordion" ontoggle="if(this.open && typeof gtag==='function') { gtag('event', 'view_car_details', { 'car_name': '${familyName}', 'brand_name': '${brand}' }); }" style="margin-bottom: 15px; border: 1px solid #ddd; border-radius: 8px; overflow: hidden; background: #fff;">
            <summary style="padding: 15px 20px; font-weight: bold; font-size: 1.1rem; cursor: pointer; display: flex; justify-content: space-between; align-items: center; background: #f9f9f9; user-select: none;">
              <span>🚗 ${familyName}</span>
              <span style="font-size: 0.9rem; color: ${accentColor}; font-weight: normal;">👉 Haz clic aquí para ver versiones</span>
            </summary>
            <div class="grid-promos" style="padding: 20px; background: #fafafa; border-top: 1px solid #eee; margin-top: 0; margin-bottom: 0;">
              ${cardsHtml}
            </div>
          </details>
          `;
        }).join('\n');

        relatedDemosHtml = `
        <section class="related-demos-section" style="max-width: 960px; margin: 40px auto; padding: 0 10px;">
          <div class="heading-container" style="border-bottom: 2px solid ${accentColor}; padding-bottom: 8px; margin-bottom: 20px; display: flex; align-items: center; gap: 10px;">
            <h3 class="table-title" style="margin: 0; color: #111; text-transform: uppercase;"><i class="fa-solid fa-tags" style="color: ${accentColor};"></i> Autos Demo según categoría</h3>
          </div>
          <p style="color: #444; font-size: 1.05rem; line-height: 1.5; margin-top: -10px; margin-bottom: 25px; background: rgba(0,0,0,0.02); padding: 15px; border-left: 4px solid ${accentColor}; border-radius: 4px;">
            Te muestro lo que tenemos en la categoría que elegiste. Adicionalmente, tengo promociones en el área de autos demo y te he dejado una lista para que puedas consultar los precios que te podemos ofrecer:
          </p>
          <div class="accordions-container" style="margin-top: 10px;">
            ${accordionsHtml}
          </div>
        </section>
        `;
      }
    }
  }

  // Build Filters html
  let filtersHtml = '';
  if (uniqueCategories.size > 1) {
    const categoryNames = {
      suv: '🚙 SUV',
      sedan: '🚗 Sedán',
      deportivos: '🏎️ Deportivos',
      trabajo: '💼 Trabajo',
      todoterreno: '⛰️ Todo Terreno',
      familiares: '👨‍👩‍👧‍👦 Familiares',
      electricos: '⚡ Eléctricos',
      hatchback: '🚗 Hatchback',
      crossover: '🚙 Crossover',
      chasis: '🚛 Chasis',
      pickup: '🛻 Pickup',
      van: '🚐 Van de Carga',
      vans: '🚐 Vans de Carga'
    };

    const filterButtons = Array.from(uniqueCategories).sort().map(cat => {
      const label = categoryNames[cat] || cat.toUpperCase();
      return `<button class="filter-pill" data-filter="${cat}">${label}</button>`;
    }).join('\n');
    
    filtersHtml = `
    <div class="filters-container">
      <button class="filter-pill active" data-filter="all">✨ Todos</button>
      ${filterButtons}
    </div>
    `;
  }
  
  let excelTableHtml = '';
  if (brand === 'demos') {
    const demosCsv = landingConfigLocal.demosTableCsv || '';
    if (demosCsv.trim()) {
      const parsedRows = parseCsv(demosCsv.trim());
      if (parsedRows.length > 0) {
        const headers = parsedRows[0].map(h => h.trim().replace(/^["']|["']$/g, ''));
        
        const grouped = {};
        for (let i = 1; i < parsedRows.length; i++) {
          const cols = parsedRows[i];
          if (cols.length === 0 || (cols.length === 1 && cols[0] === '')) continue;
          
          let brandName = (cols[0] || 'Otros').trim().replace(/^["']|["']$/g, '').trim();
          if (!brandName) brandName = 'Otros';
          
          const brandKey = brandName.toUpperCase();
          if (!grouped[brandKey]) {
            grouped[brandKey] = {
              displayName: brandName.toUpperCase(),
              rows: []
            };
          }
          grouped[brandKey].rows.push(cols);
        }

        let accordionsHtml = '';
        Object.keys(grouped).sort().forEach(brandKey => {
          const group = grouped[brandKey];
          const totalUnits = group.rows.length;
          const labelUnits = totalUnits === 1 ? '1 unidad' : `${totalUnits} unidades`;
          
          let rowsHtml = '';
          group.rows.forEach((cols, rowIndex) => {
            let colsHtml = '';
            headers.forEach((h, idx) => {
              let val = cols[idx] || '';
              val = val.trim().replace(/^["']|["']$/g, '').trim();
              val = val.replace(/\r?\n/g, '<br>');

              if (h.toLowerCase().includes('precio')) {
                const cleanNum = val.replace(/[^0-9.]/g, '');
                if (cleanNum) {
                  const num = parseFloat(cleanNum);
                  if (!isNaN(num)) {
                    val = '$' + num.toLocaleString('es-MX', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
                  }
                }
              }

              if (val.startsWith('http://') || val.startsWith('https://')) {
                const carBrand = (cols[0] || 'Demo').trim().replace(/^["']|["']$/g, '');
                const carModel = (cols[1] || '').trim().replace(/^["']|["']$/g, '');
                const fullName = `${carBrand} ${carModel}`.trim().replace(/'/g, "\\'");
                colsHtml += `<td data-label="${h}"><a href="${val}" target="_blank" class="btn-wa-table" style="background:${accentColor};" onclick="if(typeof gtag==='function') { gtag('event', 'click_whatsapp_cotizar_tabla', { 'car_name': '${fullName}', 'brand_name': 'demos' }); }">Cotizar</a></td>`;
              } else {
                colsHtml += `<td data-label="${h}">${val}</td>`;
              }
            });
            const catIdx = headers.findIndex(h => h.toLowerCase().includes('clasificaci') || h.toLowerCase().includes('categor'));
            let catVal = catIdx !== -1 ? (cols[catIdx] || 'suv').trim().replace(/^["']|["']$/g, '').trim().toLowerCase() : 'suv';
            const modelVal = (cols[1] || 'demo').trim().replace(/^["']|["']$/g, '');
            catVal = getAutoClassification(catVal, modelVal);
            const cleanModelId = modelVal.replace(/[^a-zA-Z0-9]/g, '-').toLowerCase();
            rowsHtml += `<tr id="row-${cleanModelId}-${rowIndex}" data-category="${catVal}">${colsHtml}</tr>`;
          });

          accordionsHtml += `
          <details class="brand-accordion">
            <summary class="brand-accordion-summary">
              <span class="brand-name-text"><i class="fa-solid fa-car-side"></i> ${group.displayName}</span>
              <span class="brand-units-badge">${labelUnits}</span>
            </summary>
            <div class="brand-accordion-content">
              <div class="table-responsive-scroll">
                <table class="demo-excel-table">
                  <thead>
                    <tr>
                      ${headers.map(h => `<th>${h}</th>`).join('')}
                    </tr>
                  </thead>
                  <tbody>
                    ${rowsHtml}
                  </tbody>
                </table>
              </div>
            </div>
          </details>
          `;
        });

        excelTableHtml = `
        <div class="excel-table-container">
          <div class="table-header-actions" style="margin-bottom: 25px;">
            <div>
              <h3 class="table-title" style="margin-bottom: 5px;"><i class="fa-solid fa-list-check"></i> Inventario de Autos Demo</h3>
              <p style="color: #666; font-size: 0.95rem; margin: 0;">Si buscas otro modelo o color, consulta nuestro listado por marca a continuación:</p>
            </div>
            <div class="table-search-box">
              <i class="fa-solid fa-magnifying-glass"></i>
              <input type="text" id="demoTableSearch" placeholder="Buscar unidad..." onkeyup="filterDemoTable()">
            </div>
          </div>
          <div class="accordions-container">
            ${accordionsHtml}
          </div>
        </div>
        `;
      }
    }
  }

  let leasingPopupImgSrc = optimizeCloudinaryUrl(landingConfigLocal.leasingPopupImage) || '../imagenes/popup_arrendamiento.jpg';
  if (leasingPopupImgSrc && !leasingPopupImgSrc.startsWith('http') && !leasingPopupImgSrc.startsWith('../')) {
    leasingPopupImgSrc = `../${leasingPopupImgSrc}`;
  }

  const fullHtml = `<!DOCTYPE html>
<html lang="es">
 <head>
   <!-- Google Tag (gtag.js) - Google Analytics -->
   <script async src="https://www.googletagmanager.com/gtag/js?id=G-XRDWZPQ4WT"></script>
   <script>
     window.dataLayer = window.dataLayer || [];
     function gtag(){dataLayer.push(arguments);}
     (function () {
       var esInterno = false;
       try {
         var params = new URLSearchParams(window.location.search);
         var paramInterno = params.get('interno');
         if (paramInterno === '1') {
           localStorage.setItem('ls_interno', '1');
         } else if (paramInterno === '0') {
           localStorage.removeItem('ls_interno');
         }
         if (paramInterno !== null) {
           params.delete('interno');
           var qs = params.toString();
           var nuevaUrl = window.location.pathname + (qs ? '?' + qs : '') + window.location.hash;
           if (window.history && typeof window.history.replaceState === 'function') {
             window.history.replaceState(null, '', nuevaUrl);
           }
         }
         esInterno = localStorage.getItem('ls_interno') === '1';
       } catch (e) {
         esInterno = false;
       }
       gtag('js', new Date());
       if (esInterno) {
         gtag('config', 'G-XRDWZPQ4WT', { traffic_type: 'internal' });
         window.addEventListener('DOMContentLoaded', function () {
           var badge = document.createElement('div');
           badge.id = 'ls-modo-prueba-badge';
           badge.setAttribute('style', 'position:fixed;bottom:12px;left:12px;z-index:2147483647;background:#111827;color:#fef08a;border:1px solid #facc15;border-radius:999px;padding:6px 12px;font:600 12px/1.2 system-ui,-apple-system,sans-serif;box-shadow:0 4px 12px rgba(0,0,0,.35);display:flex;align-items:center;gap:8px;');
           var txt = document.createElement('span');
           txt.textContent = '🧪 MODO PRUEBA (no cuenta en GA)';
           var btn = document.createElement('button');
           btn.type = 'button';
           btn.textContent = 'Salir';
           btn.setAttribute('style', 'background:#facc15;color:#111827;border:none;border-radius:999px;padding:2px 8px;font:700 11px/1.2 system-ui,-apple-system,sans-serif;cursor:pointer;');
           btn.addEventListener('click', function () {
             try { localStorage.removeItem('ls_interno'); } catch (e) {}
             window.location.reload();
           });
           badge.appendChild(txt);
           badge.appendChild(btn);
           if (document.body) document.body.appendChild(badge);
         });
       } else {
         gtag('config', 'G-XRDWZPQ4WT');
       }
     })();
   </script>

  <meta charset="utf-8"/>
  <meta content="width=device-width, initial-scale=1.0" name="viewport"/>
  <link rel="preconnect" href="https://res.cloudinary.com" crossorigin/>
  <link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@400;700&amp;display=swap" rel="stylesheet"/>
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css"/>
  <title>Promociones ${brand.toUpperCase()}</title>
  <style>
    :root {
      --acento: ${accentColor};
      --fondo-inv: #FFF6F2;
      --borde-inv: #ffd9c7;
      --gris-suave: #F4F4F4;
      --gris-texto: #666666;
      --texto-minimo: #999999;
      --fuente: 'Barlow Condensed', sans-serif;
    }

    *, *::before, *::after {
      box-sizing: border-box;
    }

    html, body {
      margin: 0;
      padding: 0;
      background: transparent;
      overflow-x: hidden;
      -webkit-font-smoothing: antialiased;
    }

    .grid-promos {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 15px;
      padding: 10px;
      max-width: 960px;
      margin: 0 auto;
    }

    @media (max-width: 700px) {
      .grid-promos {
        grid-template-columns: 1fr;
      }
    }

    /* Estilos de la Tabla Excel Interactiva */
    .excel-table-container {
      max-width: 960px;
      margin: 30px auto;
      background: #fff;
      border: 1px solid #E0E0E0;
      border-radius: 8px;
      overflow: hidden;
      box-shadow: 0 4px 15px rgba(0,0,0,0.05);
      padding: 20px;
      font-family: var(--fuente);
    }
    .excel-table-container * {
      font-family: var(--fuente);
    }
    .excel-table-container i, 
    .excel-table-container i::before, 
    .excel-table-container i::after {
      font-family: 'Font Awesome 6 Free' !important;
      font-weight: 900;
    }

    @keyframes bounce {
      0%, 20%, 50%, 80%, 100% {
        transform: translateY(0);
      }
      40% {
        transform: translateY(-8px);
      }
      60% {
        transform: translateY(-4px);
      }
    }
    .table-header-actions {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 15px;
      margin-bottom: 20px;
    }
    .table-title {
      margin: 0;
      font-size: 1.4rem;
      font-weight: 700;
      color: #111;
      text-transform: uppercase;
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .table-search-box {
      position: relative;
      width: 100%;
      max-width: 300px;
    }
    .table-search-box i {
      position: absolute;
      left: 12px;
      top: 50%;
      transform: translateY(-50%);
      color: #888;
    }
    .table-search-box input {
      width: 100%;
      padding: 8px 12px 8px 35px;
      border: 1px solid #ccc;
      border-radius: 20px;
      font-size: 0.9rem;
      outline: none;
      transition: border 0.3s;
    }
    .table-search-box input:focus {
      border-color: var(--acento);
    }
    .table-responsive-scroll {
      overflow-x: auto;
      border-radius: 4px;
      border: 1px solid #eee;
    }
    /* Estilos de Acordeones por Marca */
    .brand-accordion {
      background: #fdfdfd;
      border: 1px solid #e0e0e0;
      border-radius: 8px;
      margin-bottom: 12px;
      overflow: hidden;
      transition: box-shadow 0.3s ease;
    }
    .brand-accordion:hover {
      box-shadow: 0 4px 10px rgba(0,0,0,0.03);
    }
    .brand-accordion-summary {
      padding: 15px 20px;
      font-size: 1.1rem;
      font-weight: 700;
      color: #333;
      cursor: pointer;
      display: flex;
      justify-content: space-between;
      align-items: center;
      list-style: none;
      background: #f9f9f9;
      user-select: none;
      outline: none;
      transition: background 0.3s;
    }
    .brand-accordion-summary::-webkit-details-marker {
      display: none;
    }
    .brand-accordion-summary:hover {
      background: #f2f2f2;
    }
    .brand-accordion[open] .brand-accordion-summary {
      background: #f1f1f1;
      border-bottom: 1px solid #e0e0e0;
    }
    .brand-accordion-summary::after {
      content: '\f078';
      font-family: 'Font Awesome 6 Free';
      font-weight: 900;
      font-size: 0.9rem;
      color: #888;
      transition: transform 0.3s ease;
    }
    .brand-accordion[open] .brand-accordion-summary::after {
      transform: rotate(180deg);
    }
    .brand-name-text {
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .brand-units-badge {
      background: #e1f5fe;
      color: #0288d1;
      font-size: 0.8rem;
      padding: 3px 10px;
      border-radius: 20px;
      text-transform: uppercase;
      font-weight: 700;
    }
    .brand-accordion-content {
      padding: 15px;
      background: #fff;
    }

    .demo-excel-table {
      width: 100%;
      border-collapse: collapse;
      text-align: left;
      font-size: 0.95rem;
    }
    .demo-excel-table th {
      background: #f4f4f4;
      color: #111;
      font-weight: 700;
      padding: 12px;
      border-bottom: 2px solid #E0E0E0;
      text-transform: uppercase;
      font-size: 0.85rem;
    }
    .demo-excel-table td {
      padding: 12px;
      border-bottom: 1px solid #eee;
      color: #444;
    }
    .demo-excel-table tr:hover {
      background: #fafafa;
    }
    .btn-wa-table {
      color: #fff;
      text-decoration: none;
      padding: 5px 12px;
      border-radius: 4px;
      font-size: 0.8rem;
      font-weight: 700;
      text-transform: uppercase;
      display: inline-block;
      text-align: center;
    }

    @media (max-width: 768px) {
      .demo-excel-table, 
      .demo-excel-table thead, 
      .demo-excel-table tbody, 
      .demo-excel-table th, 
      .demo-excel-table td, 
      .demo-excel-table tr {
        display: block;
      }
      .demo-excel-table thead tr {
        position: absolute;
        top: -9999px;
        left: -9999px;
      }
      .demo-excel-table tr {
        border: 1px solid #E0E0E0;
        border-radius: 8px;
        margin-bottom: 15px;
        padding: 10px;
        background: #fff;
        box-shadow: 0 2px 5px rgba(0,0,0,0.02);
      }
      .demo-excel-table td {
        border: none;
        border-bottom: 1px solid #eee;
        position: relative;
        padding-left: 45% !important;
        text-align: right;
        min-height: 40px;
        display: flex;
        justify-content: space-between;
        align-items: center;
      }
      .demo-excel-table td:last-child {
        border-bottom: 0;
        justify-content: center;
        padding-left: 12px !important;
        margin-top: 10px;
      }
      .demo-excel-table td::before {
        content: attr(data-label);
        position: absolute;
        left: 12px;
        font-weight: 700;
        text-align: left;
        text-transform: uppercase;
        font-size: 0.75rem;
        color: #888;
      }
      .btn-wa-table {
        width: 100%;
        padding: 10px;
        font-size: 0.9rem;
      }
    }

    .card {
      background: #fff;
      border: 1px solid #E0E0E0;
      border-top: 5px solid var(--acento);
      border-radius: 8px;
      display: flex;
      flex-direction: column;
    }

    .img-container {
      width: 100%;
      padding-top: ${brand === 'demos' ? '100%' : '75%'};
      position: relative;
      background: #f5f5f5;
    }

    .card-img {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      object-fit: ${brand === 'demos' ? 'cover' : 'contain'};
      background: #f5f5f5;
    }

    /* Carousel / Gallery Slider Styles */
    .carousel {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      overflow: hidden;
    }
    .carousel-track-wrapper {
      width: 100%;
      height: 100%;
      overflow: hidden;
    }
    .carousel-track {
      display: flex;
      width: 100%;
      height: 100%;
      transition: transform 0.4s cubic-bezier(0.25, 0.46, 0.45, 0.94);
    }
    .carousel-slide {
      min-width: 100%;
      height: 100%;
      position: relative;
    }
    .card-img-carousel {
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
    }
    .carousel-control {
      position: absolute;
      top: 50%;
      transform: translateY(-50%);
      background: rgba(0,0,0,0.5);
      color: #fff;
      border: none;
      width: 36px;
      height: 36px;
      border-radius: 50%;
      font-size: 1rem;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      z-index: 10;
      transition: background 0.3s;
    }
    .carousel-control:hover {
      background: rgba(0,0,0,0.8);
    }
    .carousel-control.prev {
      left: 10px;
    }
    .carousel-control.next {
      right: 10px;
    }
    .carousel-indicators {
      position: absolute;
      bottom: 12px;
      left: 50%;
      transform: translateX(-50%);
      display: flex;
      gap: 6px;
      z-index: 10;
    }
    .carousel-indicators .indicator {
      width: 10px;
      height: 10px;
      border-radius: 50%;
      background: rgba(255,255,255,0.6);
      cursor: pointer;
      transition: all 0.3s ease;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      color: #fff;
    }
    .carousel-indicators .indicator.active {
      background: #fff;
      color: #000;
      box-shadow: 0 0 6px rgba(0,0,0,0.6);
      transform: scale(1.15);
    }
    .carousel-indicators .indicator.video-indicator {
      border-radius: 4px;
      width: 18px;
      height: 12px;
    }

    .card-header {
      padding: 12px 15px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      border-bottom: 1px solid #eee;
      gap: 8px;
    }

    .model-name {
      font-family: var(--fuente);
      font-size: clamp(1rem, 3vw, 1.3rem);
      font-weight: 700;
      text-transform: uppercase;
      margin: 0;
      color: #111;
    }

    .model-price {
      font-family: var(--fuente);
      font-size: 1.1rem;
      font-weight: 700;
    }

    .btn-wa {
      color: #fff;
      text-decoration: none;
      padding: 8px 14px;
      border-radius: 4px;
      display: flex;
      align-items: center;
      gap: 6px;
      font-family: var(--fuente);
      font-weight: 700;
      font-size: 0.85rem;
      text-transform: uppercase;
      white-space: nowrap;
      flex-shrink: 0;
    }

    .promo-body {
      padding: 15px;
      flex-grow: 1;
      display: flex;
      box-sizing: border-box;
      flex-direction: column;
    }

    .promo-main {
      font-family: var(--fuente);
      line-height: 1.4;
      background: var(--gris-suave);
      padding: 12px;
      border-radius: 4px;
      margin-bottom: 12px;
    }

    .benefits-list {
      list-style: none;
      padding: 0;
      margin: 0 0 12px 0;
      font-family: var(--fuente);
    }

    .benefits-list li {
      font-size: 0.9rem;
      margin-bottom: 5px;
      color: var(--gris-texto);
      display: flex;
      gap: 8px;
      align-items: center;
    }

    .benefits-list li::before {
      content: "✓";
      color: var(--acento-list, var(--acento));
      font-weight: bold;
      flex-shrink: 0;
    }

    .legal {
      font-size: 0.72rem;
      color: var(--texto-minimo);
      margin-top: auto;
      padding-top: 10px;
      font-family: var(--fuente);
      line-height: 1.4;
    }

    /* Card Details Accordion Styles */
    .card-details-accordion summary::-webkit-details-marker {
      display: none;
    }
    .card-details-accordion summary:hover {
      background: #f1f3f5 !important;
    }
    .card-details-accordion[open] summary .accordion-arrow {
      transform: rotate(180deg);
    }
    .card-details-accordion[open] summary {
      border-bottom-left-radius: 0;
      border-bottom-right-radius: 0;
      background: #f1f3f5;
    }

    .embed-footer {
      height: 12px;
    }

    /* Estilos y Animaciones de Promo del Mes / Oportunidad Destacada */
    @keyframes pulseGlow {
      0%, 100% {
        transform: scale(1);
        opacity: 1;
      }
      50% {
        transform: scale(1.35);
        opacity: 0.7;
      }
    }

    @keyframes promoShimmer {
      0% {
        transform: translateX(-120%) rotate(25deg);
      }
      100% {
        transform: translateX(250%) rotate(25deg);
      }
    }

    .promo-banner-shimmer {
      position: absolute;
      top: -60%;
      left: -60%;
      width: 220%;
      height: 220%;
      background: linear-gradient(
        90deg,
        transparent 0%,
        rgba(255, 255, 255, 0.18) 50%,
        transparent 100%
      );
      pointer-events: none;
      animation: promoShimmer 3.8s infinite linear;
    }

    .card-promo-sticker {
      transition: transform 0.3s ease;
    }

    .card:hover .card-promo-sticker {
      transform: scale(1.05);
    }

    .no-promos {
      grid-column: 1 / -1;
      text-align: center;
      padding: 40px;
      font-family: var(--fuente);
      font-size: 1.2rem;
      color: var(--gris-texto);
      background: #fafafa;
      border: 1px dashed #ccc;
      border-radius: 8px;
    }

    /* Estilos de la Barra de Navegación */
    .brand-navbar {
      background: rgba(15, 20, 30, 0.95);
      backdrop-filter: blur(10px);
      -webkit-backdrop-filter: blur(10px);
      border-bottom: 1px solid rgba(0, 229, 255, 0.2);
      position: sticky;
      top: 0;
      width: 100%;
      z-index: 1000;
      font-family: var(--fuente);
    }
    .brand-nav-container {
      max-width: 960px;
      margin: 0 auto;
      display: flex;
      justify-content: space-between;
      align-items: center;
      padding: 12px 15px;
    }
    .brand-logo {
      color: #fff;
      text-decoration: none;
      font-size: 1.15rem;
      font-weight: 700;
      letter-spacing: 1px;
    }
    .brand-logo .accent-text {
      color: #00e5ff;
    }
    .nav-toggle {
      display: none;
      background: none;
      border: none;
      cursor: pointer;
      flex-direction: column;
      gap: 5px;
      padding: 5px;
    }
    .nav-toggle .bar {
      width: 25px;
      height: 3px;
      background-color: #fff;
      border-radius: 2px;
      transition: transform 0.3s, opacity 0.3s;
    }
    .nav-links {
      list-style: none;
      display: flex;
      align-items: center;
      gap: 15px;
      margin: 0;
      padding: 0;
    }
    .nav-item-link {
      color: #ccc;
      text-decoration: none;
      font-weight: 700;
      font-size: 0.9rem;
      text-transform: uppercase;
      transition: color 0.3s;
    }
    .nav-item-link:hover, .nav-item-link.active {
      color: #00e5ff;
    }
    .btn-back-home {
      background: linear-gradient(45deg, #0d6efd, #00e5ff);
      color: #fff;
      text-decoration: none;
      padding: 6px 16px;
      border-radius: 20px;
      font-weight: 700;
      font-size: 0.85rem;
      text-transform: uppercase;
      box-shadow: 0 0 10px rgba(0, 229, 255, 0.3);
      transition: transform 0.3s, box-shadow 0.3s;
    }
    .btn-back-home:hover {
      transform: translateY(-2px);
      box-shadow: 0 0 15px #00e5ff;
      color: #000;
    }

    /* Animación del menú hamburguesa */
    .nav-toggle.open .bar:nth-child(1) {
      transform: translateY(8px) rotate(45deg);
    }
    .nav-toggle.open .bar:nth-child(2) {
      opacity: 0;
    }
    .nav-toggle.open .bar:nth-child(3) {
      transform: translateY(-8px) rotate(-45deg);
    }

    /* Estilos del Popup de Arrendamiento */
    .leasing-popup-overlay {
      position: fixed;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      background: rgba(0, 0, 0, 0.85);
      backdrop-filter: blur(8px);
      -webkit-backdrop-filter: blur(8px);
      z-index: 99999;
      display: flex;
      justify-content: center;
      align-items: center;
      padding: 20px;
      opacity: 0;
      transition: opacity 0.4s ease;
    }
    .leasing-popup-overlay.show {
      opacity: 1;
    }
    .leasing-popup-content {
      position: relative;
      max-width: 420px; /* Ajustado para imágenes verticales / alargadas */
      width: 100%;
      border-radius: 16px;
      overflow: hidden;
      box-shadow: 0 10px 40px rgba(0, 229, 255, 0.3);
      border: 1px solid rgba(0, 229, 255, 0.4);
      background: #000;
      transform: scale(0.9);
      transition: transform 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275);
    }
    .leasing-popup-overlay.show .leasing-popup-content {
      transform: scale(1);
    }
    .leasing-popup-img {
      width: 100%;
      height: auto;
      display: block;
      transition: transform 0.3s ease;
    }
    .leasing-popup-img:hover {
      transform: scale(1.02);
    }
    .leasing-popup-close {
      position: absolute;
      top: 15px;
      right: 15px;
      background: rgba(0, 0, 0, 0.7);
      border: 2px solid #fff;
      color: #fff;
      font-size: 24px;
      font-weight: bold;
      width: 40px;
      height: 40px;
      border-radius: 50%;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      z-index: 999999 !important;
      pointer-events: auto !important;
      transition: background 0.3s, color 0.3s, border-color 0.3s;
    }
    .leasing-popup-close:hover {
      background: #00e5ff;
      color: #000;
      border-color: #00e5ff;
    }

    @media (max-width: 768px) {
      .nav-toggle {
        display: flex;
      }
      .nav-links {
        display: none;
        grid-template-columns: repeat(2, 1fr);
        width: 100%;
        position: absolute;
        top: 100%;
        left: 0;
        background: rgba(10, 15, 25, 0.98);
        border-bottom: 1px solid rgba(0, 229, 255, 0.2);
        padding: 25px 20px;
        gap: 15px;
        justify-items: center;
        align-items: center;
        box-shadow: 0 10px 20px rgba(0,0,0,0.5);
      }
      .nav-links.open {
        display: grid;
      }
      /* Hacer que el botón de Inicio ocupe el ancho completo */
      .nav-links li:last-child {
        grid-column: 1 / -1;
        width: 100%;
        display: flex;
        justify-content: center;
        margin-top: 10px;
      }
      .btn-back-home {
        width: 100%;
        max-width: 250px;
        text-align: center;
      }
    }
    
    /* Estilos de Filtros de Categoría */
    .filters-container {
      max-width: 960px;
      margin: 30px auto 10px auto;
      padding: 0 10px;
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }
    .filter-pill {
      background: rgba(255, 255, 255, 0.9);
      color: #333;
      border: 1px solid #ddd;
      padding: 8px 18px;
      border-radius: 25px;
      cursor: pointer;
      font-family: var(--fuente);
      font-weight: 700;
      font-size: 0.95rem;
      text-transform: uppercase;
      transition: all 0.25s ease;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      outline: none;
    }
    .filter-pill:hover {
      background: #e2e2e2;
      border-color: #bbb;
      transform: translateY(-1px);
    }
    .filter-pill.active {
      background: var(--acento);
      color: #fff;
      border-color: var(--acento);
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
    }
    .related-demo-card {
      box-shadow: 0 4px 15px rgba(0,0,0,0.05);
      transition: transform 0.3s, box-shadow 0.3s;
    }
    .related-demo-card:hover {
      transform: translateY(-3px);
      box-shadow: 0 8px 25px rgba(0,0,0,0.1);
    }

    /* Estilos para la barra compacta de botones de video */
    .card-video-strip {
      background: #f8fafc;
      border-top: 1px solid #e2e8f0;
      border-bottom: 1px solid #e2e8f0;
      padding: 10px 14px;
      font-family: var(--fuente);
    }
    .video-strip-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 8px;
    }
    .video-strip-label {
      font-size: 0.85rem;
      font-weight: 800;
      color: #1e293b;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .video-strip-hint {
      font-size: 0.72rem;
      color: #64748b;
      font-weight: 600;
      display: flex;
      align-items: center;
      gap: 4px;
    }
    .video-strip-list {
      display: flex;
      gap: 8px;
      overflow-x: auto;
      padding-bottom: 4px;
      -webkit-overflow-scrolling: touch;
      scrollbar-width: thin;
      scrollbar-color: #cbd5e1 transparent;
    }
    .video-strip-list::-webkit-scrollbar {
      height: 4px;
    }
    .video-strip-list::-webkit-scrollbar-thumb {
      background: #cbd5e1;
      border-radius: 4px;
    }
    .btn-video-item {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      background: #ffffff;
      border: 1.5px solid #e2e8f0;
      border-radius: 8px;
      padding: 4px 10px 4px 4px;
      cursor: pointer;
      text-align: left;
      flex-shrink: 0;
      transition: all 0.2s ease;
      outline: none;
      font-family: var(--fuente);
      box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    .btn-video-item:hover {
      border-color: var(--acento);
      transform: translateY(-2px);
      box-shadow: 0 4px 12px rgba(0,0,0,0.12);
      background: #fff;
    }
    .video-item-thumb-box {
      position: relative;
      width: 60px;
      height: 38px;
      border-radius: 5px;
      overflow: hidden;
      background: #000;
      flex-shrink: 0;
    }
    .video-item-thumb {
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
    }
    .video-item-thumb-placeholder {
      width: 100%;
      height: 100%;
      display: flex;
      align-items: center;
      justify-content: center;
      background: #1e293b;
      color: #fff;
      font-size: 0.8rem;
    }
    .video-item-play-icon {
      position: absolute;
      inset: 0;
      display: flex;
      align-items: center;
      justify-content: center;
      background: rgba(0, 0, 0, 0.4);
      color: #fff;
      font-size: 0.75rem;
      transition: background 0.2s, transform 0.2s;
    }
    .btn-video-item:hover .video-item-play-icon {
      background: rgba(0, 0, 0, 0.2);
      color: var(--acento);
      transform: scale(1.15);
    }
    .video-item-text {
      display: flex;
      flex-direction: column;
      max-width: 140px;
    }
    .video-item-badge {
      font-size: 0.65rem;
      font-weight: 800;
      color: var(--acento);
      text-transform: uppercase;
      letter-spacing: 0.5px;
      line-height: 1;
      margin-bottom: 2px;
    }
    .video-item-title {
      font-size: 0.78rem;
      font-weight: 700;
      color: #0f172a;
      line-height: 1.15;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      max-width: 135px;
    }

    /* Modal / Lightbox Reproductor de Video */
    .video-modal-overlay {
      position: fixed;
      inset: 0;
      background: rgba(10, 15, 25, 0.88);
      backdrop-filter: blur(8px);
      -webkit-backdrop-filter: blur(8px);
      z-index: 1000000;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 15px;
      opacity: 0;
      transition: opacity 0.3s ease;
      pointer-events: none;
    }
    .video-modal-overlay.show {
      opacity: 1;
      pointer-events: auto;
    }
    .video-modal-content {
      position: relative;
      width: 100%;
      max-width: 860px;
      background: #0f172a;
      border-radius: 14px;
      overflow: hidden;
      box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.7), 0 0 0 1px rgba(255, 255, 255, 0.15);
      transform: scale(0.92);
      transition: transform 0.35s cubic-bezier(0.16, 1, 0.3, 1);
    }
    .video-modal-overlay.show .video-modal-content {
      transform: scale(1);
    }
    .video-modal-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 12px 18px;
      background: #090d16;
      border-bottom: 1px solid rgba(255, 255, 255, 0.1);
      gap: 12px;
    }
    .video-modal-title-box {
      display: flex;
      align-items: center;
      gap: 10px;
      color: #f8fafc;
      font-family: var(--fuente);
      font-weight: 700;
      font-size: 1.1rem;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      overflow: hidden;
      white-space: nowrap;
      text-overflow: ellipsis;
      flex: 1;
    }
    .video-modal-title {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .video-modal-close {
      background: rgba(255, 255, 255, 0.12);
      border: 1.5px solid rgba(255, 255, 255, 0.3);
      color: #ffffff;
      font-size: 26px;
      line-height: 1;
      width: 38px;
      height: 38px;
      border-radius: 50%;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      transition: all 0.25s ease;
      outline: none;
      flex-shrink: 0;
      font-family: Arial, sans-serif;
    }
    .video-modal-close:hover {
      background: #ef4444;
      border-color: #ef4444;
      color: #ffffff;
      transform: rotate(90deg) scale(1.05);
    }
    .video-modal-body {
      position: relative;
      width: 100%;
      background: #000;
      aspect-ratio: 16 / 9;
      display: flex;
      align-items: center;
      justify-content: center;
    }
    .video-modal-body video {
      width: 100%;
      height: 100%;
      max-height: 75vh;
      object-fit: contain;
      outline: none;
      display: block;
    }
    .video-modal-loader {
      position: absolute;
      inset: 0;
      background: rgba(0, 0, 0, 0.65);
      backdrop-filter: blur(4px);
      -webkit-backdrop-filter: blur(4px);
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      z-index: 10;
      pointer-events: none;
      transition: opacity 0.25s ease;
    }

    /* Botón y Modal Lightbox de Ficha Técnica Interactiva */
    .btn-ficha-interactiva-card:hover {
      transform: translateY(-2px);
      box-shadow: 0 8px 20px rgba(10, 20, 36, 0.35) !important;
      filter: brightness(1.08);
    }
    .btn-ficha-pdf-card:hover {
      background: #f1f5f9 !important;
      border-color: var(--acento) !important;
      transform: translateY(-1px);
    }
    .ficha-modal-overlay {
      position: fixed;
      inset: 0;
      z-index: 100000;
      background: rgba(5, 10, 20, 0.85);
      backdrop-filter: blur(8px);
      -webkit-backdrop-filter: blur(8px);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 14px;
      opacity: 0;
      transition: opacity 0.28s ease;
    }
    .ficha-modal-overlay.show {
      opacity: 1;
    }
    .ficha-modal-content {
      width: min(96vw, 1460px);
      height: min(94vh, 920px);
      background: #0a1424;
      border-radius: 14px;
      border: 1.5px solid rgba(255, 255, 255, 0.18);
      box-shadow: 0 28px 80px rgba(0, 0, 0, 0.78);
      display: flex;
      flex-direction: column;
      overflow: hidden;
      transform: scale(0.97) translateY(10px);
      transition: transform 0.28s cubic-bezier(0.2, 0.8, 0.2, 1);
    }
    .ficha-modal-overlay.show .ficha-modal-content {
      transform: scale(1) translateY(0);
    }
    .ficha-modal-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 10px 18px;
      background: linear-gradient(90deg, #070e1a 0%, #0f1c33 100%);
      border-bottom: 1px solid rgba(255, 255, 255, 0.14);
      flex-shrink: 0;
    }
    .ficha-modal-title-group {
      display: flex;
      align-items: center;
      gap: 10px;
      min-width: 0;
      flex: 1;
    }
    .ficha-modal-badge {
      background: var(--acento);
      color: #fff;
      font-family: var(--fuente);
      font-weight: 800;
      font-size: 0.72rem;
      letter-spacing: 0.8px;
      padding: 3px 9px;
      border-radius: 999px;
      text-transform: uppercase;
      flex-shrink: 0;
    }
    .ficha-modal-title {
      color: #f8fafc;
      font-family: var(--fuente);
      font-weight: 800;
      font-size: 1.08rem;
      letter-spacing: 0.5px;
      text-transform: uppercase;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .ficha-modal-actions {
      display: flex;
      align-items: center;
      gap: 10px;
      flex-shrink: 0;
    }
    .ficha-modal-ext-btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: rgba(255, 255, 255, 0.1);
      border: 1px solid rgba(255, 255, 255, 0.25);
      color: #e2e8f0;
      padding: 6px 12px;
      border-radius: 999px;
      font-family: var(--fuente);
      font-size: 0.82rem;
      font-weight: 700;
      letter-spacing: 0.5px;
      text-transform: uppercase;
      text-decoration: none;
      transition: all 0.2s ease;
    }
    .ficha-modal-ext-btn:hover {
      background: rgba(255, 255, 255, 0.22);
      color: #ffffff;
    }
    .ficha-modal-close-btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #ef4444;
      border: 1px solid #f87171;
      color: #ffffff;
      padding: 6px 14px;
      border-radius: 999px;
      font-family: var(--fuente);
      font-size: 0.88rem;
      font-weight: 800;
      letter-spacing: 0.6px;
      text-transform: uppercase;
      cursor: pointer;
      transition: all 0.2s ease;
      box-shadow: 0 2px 10px rgba(239, 68, 68, 0.4);
    }
    .ficha-modal-close-btn:hover {
      background: #dc2626;
      transform: scale(1.04);
    }
    .ficha-modal-body {
      position: relative;
      flex: 1;
      width: 100%;
      min-height: 0;
      background: #0a1424;
    }
    .ficha-modal-iframe {
      width: 100%;
      height: 100%;
      border: 0;
      display: block;
      background: #0a1424;
    }
    @media (max-width: 768px) {
      .ficha-modal-overlay {
        padding: 0;
      }
      .ficha-modal-content {
        width: 100vw;
        height: 100vh;
        height: 100dvh;
        border-radius: 0;
        border: 0;
      }
      .ficha-modal-header {
        padding: 8px 12px;
      }
      .ficha-modal-badge {
        display: none;
      }
      .ficha-modal-ext-btn span {
        display: none;
      }
    }
  </style>
 </head>
 <body>
  <!-- BARRA DE NAVEGACIÓN -->
  <nav class="brand-navbar">
    <div class="brand-nav-container">
      <a href="../index.html" class="brand-logo">STELLANTIS <span class="accent-text">PROMOS</span></a>
      <button class="nav-toggle" id="navToggle" aria-label="Abrir menú">
        <span class="bar"></span>
        <span class="bar"></span>
        <span class="bar"></span>
      </button>
      <ul class="nav-links" id="navLinks">
        ${navLinksHtml}
        <li><a href="../index.html" class="btn-back-home">Inicio</a></li>
      </ul>
    </div>
  </nav>

  ${filtersHtml}

  ${brand === 'demos' ? `
  <div class="section-divider" style="max-width: 960px; margin: 30px auto 15px auto; padding: 0 10px;">
    <h2 style="font-family: var(--fuente); text-transform: uppercase; color: #111; border-bottom: 3px solid var(--acento); padding-bottom: 8px; font-size: 1.6rem; display: flex; align-items: center; gap: 8px; margin-bottom: 5px;">
      <i class="fa-solid fa-camera" style="color: var(--acento);"></i> Demos Destacados con Fotos
    </h2>
    <p style="color: #666; font-family: var(--fuente); font-size: 1.05rem; margin: 0 0 10px 0;">Revisa las unidades físicas que tenemos listas para entrega inmediata:</p>
  </div>
  ` : ''}
  
  <div class="grid-promos" style="margin-top: 10px; margin-bottom: 40px;">
    ${cardsHtml.length > 0 ? cardsHtml : (brand === 'demos' ? '<div class="no-promos">No hay promociones destacadas con fotos cargadas actualmente.</div>' : '<div class="no-promos">No hay promociones activas actualmente para esta marca.</div>')}
  </div>

  ${relatedDemosHtml}

  ${brand === 'demos' && excelTableHtml.trim() ? `
  <!-- Divider Banner informing client about the full text inventory below -->
  <div class="inventory-indicator-banner" style="max-width: 960px; margin: 40px auto 10px auto; padding: 0 10px;">
    <div style="background: linear-gradient(135deg, #111 0%, #222 100%); color: #fff; padding: 20px; border-radius: 8px; border-left: 6px solid var(--acento); box-shadow: 0 4px 15px rgba(0,0,0,0.1); display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 15px;">
      <div style="flex: 1; min-width: 280px;">
        <h4 style="margin: 0; font-family: var(--fuente); font-size: 1.3rem; text-transform: uppercase; letter-spacing: 0.5px; color: var(--acento); display: flex; align-items: center; gap: 8px;">
          <i class="fa-solid fa-circle-info"></i> ¿No encontraste tu foto o modelo?
        </h4>
        <p style="margin: 5px 0 0 0; font-family: var(--fuente); font-size: 1.05rem; color: #ccc;">
          👉 Tenemos más unidades de autos demo en liquidación. Desliza hacia abajo para consultar el **Inventario de Texto Completo**.
        </p>
      </div>
      <div style="font-family: var(--fuente); font-size: 1.8rem; font-weight: bold; color: var(--acento); display: flex; align-items: center; animation: bounce 2s infinite;">
        <i class="fa-solid fa-arrow-down-long"></i>
      </div>
    </div>
  </div>
  ` : ''}

  ${excelTableHtml}
  <div class="embed-footer"></div>

  <!-- Popup de Arrendamiento (Vanilla CSS/JS Ligero) -->
  <div id="leasingPopup" class="leasing-popup-overlay" style="display: none;" onclick="closeLeasingPopupOverlay(event)">
    <div class="leasing-popup-content" onclick="event.stopPropagation()">
      <button class="leasing-popup-close" id="closeLeasingPopup" onclick="closeLeasingPopupOverlay(event)" aria-label="Cerrar">&times;</button>
      <a href="https://wa.me/525521787900?text=Hola,%20solicito%20información%20sobre%20el%20arrendamiento" target="_blank" id="leasingPopupLink" onclick="if(typeof gtag==='function') { gtag('event', 'click_whatsapp_leasing', { 'brand_name': '${brand}' }); }">
        <img src="${leasingPopupImgSrc}" class="leasing-popup-img" alt="Promoción Especial Arrendamiento" onerror="this.onerror=null; this.src='../imagenes/carrusel_1.jpg';">
      </a>
    </div>
  </div>

  <!-- Modal / Lightbox Reproductor de Video en Pantalla Completa -->
  <div id="videoPlayerModal" class="video-modal-overlay" style="display: none;" onclick="closeVideoModal(event)">
    <div class="video-modal-content" onclick="event.stopPropagation()">
      <div class="video-modal-header">
        <div class="video-modal-title-box">
          <i class="fa-solid fa-circle-play" style="color: var(--acento); font-size: 1.1rem;"></i>
          <span id="videoModalTitle" class="video-modal-title">Reproduciendo video</span>
        </div>
        <button class="video-modal-close" id="closeVideoModalBtn" onclick="closeVideoModal(event)" aria-label="Cerrar video">&times;</button>
      </div>
      <div class="video-modal-body">
        <div id="videoModalLoader" class="video-modal-loader" style="display: none;">
          <i class="fa-solid fa-circle-notch fa-spin" style="font-size: 2.4rem; color: var(--acento);"></i>
          <span style="color: #fff; font-family: var(--fuente); font-size: 1.05rem; margin-top: 10px; font-weight: 700; letter-spacing: 0.5px; text-transform: uppercase;">Cargando video...</span>
        </div>
        <video id="videoModalPlayer" controls playsinline preload="auto">
          Tu navegador no soporta reproducción de video HTML5.
        </video>
      </div>
    </div>
  </div>

  <!-- Modal / Lightbox de Ficha Técnica Interactiva -->
  <div id="fichaTecnicaModal" class="ficha-modal-overlay" style="display: none;" onclick="closeFichaModal(event)">
    <div class="ficha-modal-content" onclick="event.stopPropagation()">
      <div class="ficha-modal-header">
        <div class="ficha-modal-title-group">
          <span class="ficha-modal-badge"><i class="fa-solid fa-layer-group"></i> Ficha Interactiva</span>
          <span id="fichaModalTitle" class="ficha-modal-title">Ficha Técnica</span>
        </div>
        <div class="ficha-modal-actions">
          <a id="fichaModalExternalLink" href="#" target="_blank" rel="noopener" class="ficha-modal-ext-btn" title="Abrir ficha en una pestaña completa">
            <i class="fa-solid fa-up-right-from-square"></i> <span>Pantalla Completa</span>
          </a>
          <button type="button" class="ficha-modal-close-btn" id="closeFichaModalBtn" onclick="closeFichaModal(event)" aria-label="Cerrar Ficha Técnica">
            <i class="fa-solid fa-xmark" style="font-size: 1rem;"></i> Cerrar
          </button>
        </div>
      </div>
      <div class="ficha-modal-body">
        <div id="fichaModalLoader" class="video-modal-loader" style="display: flex;">
          <i class="fa-solid fa-circle-notch fa-spin" style="font-size: 2.4rem; color: var(--acento);"></i>
          <span style="color: #fff; font-family: var(--fuente); font-size: 1.05rem; margin-top: 10px; font-weight: 700; letter-spacing: 0.5px; text-transform: uppercase;">Cargando Ficha Técnica Interactiva...</span>
        </div>
        <iframe id="fichaModalIframe" class="ficha-modal-iframe" title="Ficha Técnica Interactiva" allowfullscreen></iframe>
      </div>
    </div>
  </div>

  <script>
    document.addEventListener("DOMContentLoaded", function() {
      // Lógica de Menú Hamburguesa Responsivo
      var navToggle = document.getElementById("navToggle");
      var navLinks = document.getElementById("navLinks");
      if (navToggle && navLinks) {
        navToggle.addEventListener("click", function(e) {
          e.stopPropagation();
          navToggle.classList.toggle("open");
          navLinks.classList.toggle("open");
        });
        document.addEventListener("click", function(e) {
          if (!navLinks.contains(e.target) && !navToggle.contains(e.target)) {
            navToggle.classList.remove("open");
            navLinks.classList.remove("open");
          }
        });
      }

      // Lógica de Popup de Arrendamiento
      window.closeLeasingPopupOverlay = function(e) {
        if (e) {
          e.preventDefault();
          e.stopPropagation();
        }
        var popup = document.getElementById('leasingPopup');
        if (popup) {
          if (typeof gtag === 'function' && !localStorage.getItem('leasing_popup_shown')) {
            gtag('event', 'dismiss_popup_leasing', { 'brand_name': '${brand}' });
          }
          popup.classList.remove('show');
          setTimeout(function() {
            popup.style.display = 'none';
            sessionStorage.setItem('leasing_popup_dismissed', 'true');
            // Dispatch event to notify chatbot
            var closedEvent = new CustomEvent('leasingClosed');
            document.dispatchEvent(closedEvent);
          }, 400);
        }
      };

      var wasShown = localStorage.getItem('leasing_popup_shown');
      var wasDismissed = sessionStorage.getItem('leasing_popup_dismissed');

      if (!wasShown && !wasDismissed) {
        setTimeout(function() {
          var popup = document.getElementById('leasingPopup');
          if (popup) {
            popup.style.display = 'flex';
            setTimeout(function() {
              popup.classList.add('show');
              if (typeof gtag === 'function') {
                gtag('event', 'view_popup_leasing', { 'brand_name': '${brand}' });
              }
            }, 50);

            document.getElementById('leasingPopupLink').addEventListener('click', function() {
              localStorage.setItem('leasing_popup_shown', 'true');
            });
          }
        }, 2000);
      }
      
      // Lógica de Filtros de Categoría
      var filterPills = document.querySelectorAll(".filter-pill");
      filterPills.forEach(function(pill) {
        pill.addEventListener("click", function() {
          filterPills.forEach(function(p) { p.classList.remove("active"); });
          this.classList.add("active");
          
          var filterVal = this.getAttribute("data-filter");
          
          // Filtrar Tarjetas de Nuevos y Demos Destacados
          var cards = document.querySelectorAll(".grid-promos .card:not(.related-demo-card)");
          cards.forEach(function(card) {
            var cat = card.getAttribute("data-category");
            if (filterVal === "all" || cat === filterVal) {
              card.style.display = "";
            } else {
              card.style.display = "none";
            }
          });
          
          // Filtrar los acordeones de Demos agrupados por familia
          var demoCategoryAccordions = document.querySelectorAll(".demo-category-accordion");
          demoCategoryAccordions.forEach(function(accordion) {
            var relatedCards = accordion.querySelectorAll(".related-demo-card");
            var hasVisibleCard = false;
            relatedCards.forEach(function(rc) {
              var cat = rc.getAttribute("data-category");
              if (filterVal === "all" || cat === filterVal) {
                rc.style.display = "";
                hasVisibleCard = true;
              } else {
                rc.style.display = "none";
              }
            });
            
            if (hasVisibleCard) {
              accordion.style.display = "";
              accordion.open = false; // Mantener siempre contraídos al filtrar
            } else {
              accordion.style.display = "none";
            }
          });
          
          // Filtrar Filas de Tabla Demos
          var tableRows = document.querySelectorAll(".demo-excel-table tbody tr");
          tableRows.forEach(function(row) {
            var cat = row.getAttribute("data-category");
            if (filterVal === "all" || cat === filterVal) {
              row.style.display = "";
            } else {
              row.style.display = "none";
            }
          });

          // Filtrar y Colapsar/Expandir Acordeones de Demos (Página de Demos)
          var accordions = document.querySelectorAll(".brand-accordion:not(.demo-category-accordion)");
          accordions.forEach(function(accordion) {
            var rows = accordion.querySelectorAll(".demo-excel-table tbody tr");
            var hasVisibleRow = false;
            rows.forEach(function(r) {
              if (r.style.display !== "none") {
                hasVisibleRow = true;
              }
            });
            
            if (hasVisibleRow) {
              accordion.style.display = "";
              accordion.open = false; // Mantener siempre contraídos al filtrar
            } else {
              accordion.style.display = "none";
            }
          });
        });
      });
    });

    // Lógica para filtrar la tabla interactiva de demos con acordeones
    function filterDemoTable() {
      var input = document.getElementById("demoTableSearch");
      if (!input) return;
      var filter = input.value.toUpperCase();
      
      // Filtrar Tarjetas de Demos Destacados con Fotos
      var cards = document.querySelectorAll(".grid-promos .card:not(.related-demo-card)");
      cards.forEach(function(card) {
        var txtValue = card.textContent || card.innerText;
        if (txtValue.toUpperCase().indexOf(filter) > -1) {
          card.style.display = "";
        } else {
          card.style.display = "none";
        }
      });

      // Filtrar Acordeones de Tabla
      var accordions = document.querySelectorAll(".brand-accordion");
      accordions.forEach(function(accordion) {
        var table = accordion.querySelector(".demo-excel-table");
        if (!table) return;
        var tr = table.getElementsByTagName("tr");
        var hasVisibleRow = false;
        
        for (var i = 1; i < tr.length; i++) {
          var show = false;
          var td = tr[i].getElementsByTagName("td");
          for (var j = 0; j < td.length; j++) {
            if (td[j]) {
              var txtValue = td[j].textContent || td[j].innerText;
              if (txtValue.toUpperCase().indexOf(filter) > -1) {
                show = true;
                break;
              }
            }
          }
          tr[i].style.display = show ? "" : "none";
          if (show) {
            hasVisibleRow = true;
          }
        }
        
        if (filter.length > 0) {
          if (hasVisibleRow) {
            accordion.style.display = "";
            accordion.open = true;
          } else {
            accordion.style.display = "none";
            accordion.open = false;
          }
        } else {
          accordion.style.display = "";
          accordion.open = false;
        }
      });
    }
  </script>
  
  <!-- Chatbot Asistente IA -->
  <style>
    .chatbot-container {
      position: fixed;
      bottom: 25px;
      right: 25px;
      z-index: 999999;
      font-family: Arial, sans-serif;
    }
    .chatbot-launcher {
      width: 60px;
      height: 60px;
      border-radius: 50%;
      background: var(--acento);
      border: 3px solid #fff;
      box-shadow: 0 4px 15px rgba(0,0,0,0.3);
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 0;
      position: relative;
      transition: transform 0.3s ease;
    }
    .chatbot-launcher:hover {
      transform: scale(1.08);
    }
    .launcher-avatar {
      width: 100%;
      height: 100%;
      border-radius: 50%;
      object-fit: cover;
    }
    .launcher-badge {
      position: absolute;
      top: -3px;
      right: -3px;
      background: #ff3b30;
      color: #fff;
      font-size: 11px;
      font-weight: bold;
      width: 20px;
      height: 20px;
      border-radius: 50%;
      display: flex;
      align-items: center;
      justify-content: center;
      border: 2px solid #fff;
      animation: bounce 2s infinite;
    }
    @keyframes bounce {
      0%, 20%, 50%, 80%, 100% { transform: translateY(0); }
      40% { transform: translateY(-5px); }
      60% { transform: translateY(-3px); }
    }
    .chatbot-window {
      position: absolute;
      bottom: 75px;
      right: 0;
      width: 330px;
      height: 460px;
      background: #fff;
      border-radius: 12px;
      box-shadow: 0 5px 25px rgba(0,0,0,0.25);
      display: flex;
      flex-direction: column;
      overflow: hidden;
      transform: scale(0);
      transform-origin: bottom right;
      transition: transform 0.3s cubic-bezier(0.175, 0.885, 0.32, 1.275);
      border: 1px solid #eee;
    }
    .chatbot-window.active {
      transform: scale(1);
    }
    .chatbot-header {
      padding: 12px 15px;
      color: #fff;
      display: flex;
      align-items: center;
      position: relative;
    }
    .chat-header-avatar {
      width: 38px;
      height: 38px;
      border-radius: 50%;
      object-fit: cover;
      border: 2px solid #fff;
      margin-right: 10px;
    }
    .chat-header-info {
      flex: 1;
    }
    .chat-header-name {
      margin: 0;
      font-size: 14px;
      font-weight: bold;
    }
    .chat-header-status {
      font-size: 11px;
      opacity: 0.9;
    }
    .chatbot-close-btn {
      background: none;
      border: none;
      color: #fff;
      font-size: 24px;
      cursor: pointer;
      padding: 0;
      line-height: 1;
    }
    .chatbot-body {
      flex: 1;
      padding: 15px;
      overflow-y: auto;
      background: #fdfdfd;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .chat-message {
      max-width: 85%;
      display: flex;
      flex-direction: column;
    }
    .chat-message .message-content {
      padding: 10px 14px;
      border-radius: 15px;
      font-size: 13.5px;
      line-height: 1.4;
      word-wrap: break-word;
      white-space: pre-wrap;
    }
    .bot-message {
      align-self: flex-start;
    }
    .bot-message .message-content {
      background: #f0f0f0;
      color: #333;
      border-bottom-left-radius: 3px;
    }
    .user-message {
      align-self: flex-end;
    }
    .user-message .message-content {
      background: var(--acento);
      color: #fff;
      border-bottom-right-radius: 3px;
    }
    .chatbot-options {
      padding: 10px 15px;
      background: #fff;
      border-top: 1px solid #f0f0f0;
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      max-height: 120px;
      overflow-y: auto;
    }
    .option-btn {
      background: #fff;
      color: #555;
      border: 1px solid #ddd;
      padding: 6px 12px;
      border-radius: 15px;
      font-size: 12px;
      cursor: pointer;
      transition: all 0.2s ease;
      font-weight: bold;
    }
    .option-btn:hover {
      background: #f5f5f5;
      border-color: #bbb;
      color: #333;
    }
    .chatbot-input-area {
      display: flex;
      padding: 10px 15px;
      border-top: 1px solid #eee;
      background: #fff;
    }
    .chatbot-input-area input {
      flex: 1;
      border: 1px solid #ddd;
      border-radius: 20px;
      padding: 8px 15px;
      font-size: 13px;
      outline: none;
      transition: border 0.2s;
    }
    .chatbot-input-area input:focus {
      border-color: var(--acento);
    }
    .chatbot-input-area button {
      border: none;
      color: #fff;
      width: 35px;
      height: 35px;
      border-radius: 50%;
      margin-left: 8px;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      transition: transform 0.2s;
    }
    .chatbot-input-area button:hover {
      transform: scale(1.05);
    }
    .chat-card-suggestion {
      border: 1px solid #ddd;
      border-radius: 8px;
      overflow: hidden;
      margin-top: 8px;
      background: #fff;
      box-shadow: 0 2px 8px rgba(0,0,0,0.05);
    }
    .chat-card-body {
      padding: 8px 12px;
    }
    .chat-card-title {
      font-size: 13px;
      font-weight: bold;
      margin: 0 0 3px 0;
      color: #333;
    }
    .chat-card-price {
      font-size: 12px;
      color: var(--acento);
      font-weight: bold;
      margin: 0 0 5px 0;
    }
    .chat-card-btn {
      display: block;
      width: 100%;
      text-align: center;
      padding: 6px;
      background: #f5f5f5;
      color: #333;
      font-size: 11px;
      text-decoration: none;
      font-weight: bold;
      border-top: 1px solid #eee;
      transition: background 0.2s;
    }
    .chat-card-btn:hover {
      background: #e9e9e9;
    }
  </style>

  <div id="chatbotContainer" class="chatbot-container">
    <button id="chatbotLauncher" class="chatbot-launcher" aria-label="Abrir Asistente" style="background: var(--acento); display: flex; align-items: center; justify-content: center;">
      <div class="launcher-avatar-svg" style="width: 32px; height: 32px; color: #fff;">
        <svg viewBox="0 0 24 24" style="fill: currentColor; width: 100%; height: 100%;">
          <path d="M12 2c0 5.523-4.477 10-10 10 5.523 0 10 4.477 10 10 0-5.523 4.477-10 10-10-5.523 0-10-4.477-10-10z"/>
          <path d="M19 4.5c0 1.38-1.12 2.5-2.5 2.5 1.38 0 2.5 1.12 2.5 2.5 0-1.38 1.12-2.5 2.5-2.5-1.38 0-2.5-1.12-2.5-2.5z" opacity="0.8"/>
          <path d="M5 16.5c0 .83-.67 1.5-1.5 1.5.83 0 1.5.67 1.5 1.5 0-.83.67-1.5 1.5-1.5-.83 0-1.5-.67-1.5-1.5z" opacity="0.6"/>
        </svg>
      </div>
      <span class="launcher-badge">1</span>
    </button>
    
    <div id="chatbotWindow" class="chatbot-window">
      <div class="chatbot-header" style="background: var(--acento); display: flex; align-items: center; padding: 15px; border-bottom: 1px solid rgba(0,0,0,0.05); color: #fff; border-top-left-radius: 10px; border-top-right-radius: 10px;">
        <div class="chat-header-avatar-svg" style="width: 40px; height: 40px; background: rgba(255,255,255,0.2); border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-right: 12px; color: #fff; padding: 6px;">
          <svg viewBox="0 0 24 24" style="fill: currentColor; width: 100%; height: 100%;">
            <path d="M12 2c0 5.523-4.477 10-10 10 5.523 0 10 4.477 10 10 0-5.523 4.477-10 10-10-5.523 0-10-4.477-10-10z"/>
            <path d="M19 4.5c0 1.38-1.12 2.5-2.5 2.5 1.38 0 2.5 1.12 2.5 2.5 0-1.38 1.12-2.5 2.5-2.5-1.38 0-2.5-1.12-2.5-2.5z" opacity="0.8"/>
            <path d="M5 16.5c0 .83-.67 1.5-1.5 1.5.83 0 1.5.67 1.5 1.5 0-.83.67-1.5 1.5-1.5-.83 0-1.5-.67-1.5-1.5z" opacity="0.6"/>
          </svg>
        </div>
        <div class="chat-header-info">
          <h4 class="chat-header-name" style="margin: 0; font-size: 1.05rem; font-weight: bold; color: #fff; line-height: 1.2;">Asistente Virtual</h4>
          <span class="chat-header-status" style="font-size: 0.8rem; opacity: 0.9; display: block; margin-top: 2px; color: #fff;">IA Stellantis • En Línea</span>
        </div>
        <button id="chatbotClose" class="chatbot-close-btn" aria-label="Cerrar Asistente" style="margin-left: auto; background: none; border: none; color: #fff; font-size: 1.5rem; cursor: pointer; line-height: 1;">&times;</button>
      </div>
      
      <div id="chatbotBody" class="chatbot-body"></div>
      <div id="chatbotOptions" class="chatbot-options"></div>
      
      <div class="chatbot-input-area">
        <input type="text" id="chatbotInput" placeholder="Escribe tu pregunta o duda...">
        <button id="chatbotSend" style="background: var(--acento);"><i class="fa-solid fa-paper-plane"></i></button>
      </div>
    </div>
  </div>

  <script>
    document.addEventListener("DOMContentLoaded", function() {
      var launcher = document.getElementById("chatbotLauncher");
      var windowEl = document.getElementById("chatbotWindow");
      var closeBtn = document.getElementById("chatbotClose");
      var body = document.getElementById("chatbotBody");
      var optionsContainer = document.getElementById("chatbotOptions");
      var input = document.getElementById("chatbotInput");
      var sendBtn = document.getElementById("chatbotSend");
      
      var kb = ${JSON.stringify(chatbotRules)};
      var brandKey = "${brand}";
      var config = kb[brandKey] || kb["general"];
      
      launcher.addEventListener("click", function() {
        windowEl.classList.toggle("active");
        var badge = launcher.querySelector(".launcher-badge");
        if (badge) badge.style.display = "none";
      });
      
      closeBtn.addEventListener("click", function() {
        windowEl.classList.remove("active");
      });
      
      var openChat = function() {
        var isDismissed = sessionStorage.getItem("chatbot_dismissed");
        if (!isDismissed && !windowEl.classList.contains("active")) {
          windowEl.classList.add("active");
          var badge = launcher.querySelector(".launcher-badge");
          if (badge) badge.style.display = "none";
          sessionStorage.setItem("chatbot_dismissed", "true");
        }
      };

      var wasShownLeasing = localStorage.getItem('leasing_popup_shown');
      var wasDismissedLeasing = sessionStorage.getItem('leasing_popup_dismissed');
      var leasingPopupEl = document.getElementById('leasingPopup');

      if (leasingPopupEl && !wasShownLeasing && !wasDismissedLeasing) {
        document.addEventListener('leasingClosed', function() {
          setTimeout(openChat, 1500);
        });
      } else {
        setTimeout(openChat, 4000);
      }

      function appendMessage(text, isBot, cards) {
        var msg = document.createElement("div");
        msg.className = "chat-message " + (isBot ? "bot-message" : "user-message");
        
        var content = document.createElement("div");
        content.className = "message-content";
        content.innerText = text;
        msg.appendChild(content);
        
        if (cards && cards.length > 0) {
          cards.forEach(function(c) {
            var cardEl = document.createElement("div");
            cardEl.className = "chat-card-suggestion";
            cardEl.innerHTML = '<div class="chat-card-body">' +
              '<h5 class="chat-card-title">' + c.name + '</h5>' +
              '<p class="chat-card-price">' + c.price + '</p>' +
              '</div>' +
              '<a href="#" class="chat-card-btn" data-target-id="' + c.id + '">📍 Ver unidad en pantalla</a>';
            
            cardEl.querySelector("a").addEventListener("click", function(e) {
              e.preventDefault();
              var targetId = this.getAttribute("data-target-id");
              
              var cardsElements = document.querySelectorAll(".card, tr");
              var targetEl = null;
              
              if (targetId) {
                cardsElements.forEach(function(el) {
                  if (el.getAttribute("id") === targetId) {
                    targetEl = el;
                  }
                  var waBtn = el.querySelector(".btn-wa, .btn-wa-table");
                  if (waBtn && waBtn.getAttribute("href") && waBtn.getAttribute("href").includes(targetId)) {
                    targetEl = el;
                  }
                });
              }
              
              if (!targetEl) {
                cardsElements.forEach(function(el) {
                  var headerText = el.innerText || '';
                  if (headerText.toUpperCase().includes(c.name.toUpperCase())) {
                    targetEl = el;
                  }
                });
              }

              if (targetEl) {
                var parentDetails = targetEl.closest("details");
                if (parentDetails) {
                  parentDetails.open = true;
                }
                targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
                var originalBorder = targetEl.style.borderColor;
                targetEl.style.boxShadow = "0 0 25px " + (targetEl.style.borderTopColor || "var(--acento)");
                setTimeout(function() {
                  targetEl.style.boxShadow = "";
                }, 3000);
                windowEl.classList.remove("active");
              } else {
                alert("Para ver este vehículo demo te llevaremos a la sección correspondiente.");
                window.location.href = "../paginas_promo/promo-demos.html";
              }
            });
            msg.appendChild(cardEl);
          });
        }
        
        body.appendChild(msg);
        body.scrollTop = body.scrollHeight;
      }
      
      function loadOptions(options) {
        optionsContainer.innerHTML = "";
        options.forEach(function(opt) {
          var btn = document.createElement("button");
          btn.className = "option-btn";
          btn.innerText = opt.label;
          btn.addEventListener("click", function() {
            appendMessage(opt.label, false);
            handleOptionSelect(opt);
          });
          optionsContainer.appendChild(btn);
        });
        
        if (options !== kb.faq.options) {
          var faqBtn = document.createElement("button");
          faqBtn.className = "option-btn";
          faqBtn.style.borderColor = "var(--acento)";
          faqBtn.innerText = "❓ Preguntas Frecuentes";
          faqBtn.addEventListener("click", function() {
            appendMessage("Preguntas Frecuentes", false);
            appendMessage(kb.faq.welcome, true);
            loadOptions(kb.faq.options);
          });
          optionsContainer.appendChild(faqBtn);
        } else {
          var backBtn = document.createElement("button");
          backBtn.className = "option-btn";
          backBtn.innerText = "⬅️ Volver al inicio";
          backBtn.addEventListener("click", function() {
            appendMessage("Volver al inicio", false);
            initChat();
          });
          optionsContainer.appendChild(backBtn);
        }
      }

      function handleOptionSelect(opt) {
        appendMessage("De acuerdo. Buscando opciones...", true);
        
        setTimeout(function() {
          var msgs = body.querySelectorAll(".bot-message");
          for (var idx = msgs.length - 1; idx >= 0; idx--) {
            if (msgs[idx].innerText.includes("Buscando opciones")) {
              msgs[idx].remove();
              break;
            }
          }
          
          if (opt.filter) {
            var targetPill = document.querySelector('.filter-pill[data-filter="' + opt.filter + '"]');
            if (targetPill) {
              targetPill.click();
            }
            var suggestions = [];
            var cards = document.querySelectorAll(".grid-promos .card, .related-demo-card");
            
            cards.forEach(function(card) {
              if (card.getAttribute("data-category") === opt.filter) {
                var nameEl = card.querySelector(".model-name");
                var priceEl = card.querySelector(".model-price");
                var name = nameEl ? nameEl.innerText : "";
                var price = priceEl ? priceEl.innerText : "";
                var id = card.getAttribute("id") || "";
                
                if (name && !suggestions.some(s => s.name === name)) {
                  suggestions.push({ id: id, name: name, price: price });
                }
              }
            });
            
            var tableRows = document.querySelectorAll(".demo-excel-table tbody tr");
            tableRows.forEach(function(row) {
              if (row.getAttribute("data-category") === opt.filter) {
                var tds = row.getElementsByTagName("td");
                if (tds.length >= 6) {
                  var nameVal = tds[1].innerText + " (Demo)";
                  var priceVal = tds[5].innerText;
                  var idVal = row.getAttribute("id") || "";
                  
                  if (!suggestions.some(s => s.name === nameVal)) {
                    suggestions.push({ id: idVal, name: nameVal, price: priceVal });
                  }
                }
              }
            });

            var limitedSuggestions = suggestions.slice(0, 3);
            
            if (limitedSuggestions.length > 0) {
              appendMessage(opt.reply, true, limitedSuggestions);
            } else {
              appendMessage("Actualmente no tenemos unidades publicadas en esta categoría para esta marca, pero te podemos cotizar sobre pedido. ¡Escríbenos por WhatsApp!", true);
            }
          } else if (opt.reply) {
            appendMessage(opt.reply, true);
            
            var optLabel = opt.label.toLowerCase();
            var waText = "Hola Luis Fernando Martínez, solicito información.";
            
            if (optLabel.includes("crédito") || optLabel.includes("credito")) {
              waText = "quiero informacion de credito";
            } else if (optLabel.includes("arrendamiento") || optLabel.includes("leasing")) {
              waText = "quiero informacion de arrendamiento";
            } else if (optLabel.includes("ubic") || optLabel.includes("dónde") || optLabel.includes("donde")) {
              waText = "quiero agendar una cita";
            } else if (optLabel.includes("manejo") || optLabel.includes("prueba")) {
              waText = "quiero agendar una prueba de manejo";
            }
            
            optionsContainer.innerHTML = "";
            
            var waBtn = document.createElement("button");
            waBtn.className = "option-btn";
            waBtn.style.background = "#25d366";
            waBtn.style.color = "#fff";
            waBtn.innerText = "💬 Hablar con Luis Fernando";
            waBtn.addEventListener("click", function() {
              window.open("https://wa.me/525521787900?text=" + encodeURIComponent(waText), "_blank");
            });
            optionsContainer.appendChild(waBtn);
          }
          
          var menuBtn = document.createElement("button");
          menuBtn.className = "option-btn";
          menuBtn.innerText = "⬅️ Menú Principal";
          menuBtn.addEventListener("click", function() {
            appendMessage("Menú Principal", false);
            initChat();
          });
          optionsContainer.appendChild(menuBtn);
        }, 800);
      }
      
      function handleTextQuery() {
        var query = input.value.trim().toLowerCase();
        if (!query) return;
        
        appendMessage(input.value, false);
        input.value = "";
        
        appendMessage("Pensando...", true);
        
        setTimeout(function() {
          var msgs = body.querySelectorAll(".bot-message");
          for (var idx = msgs.length - 1; idx >= 0; idx--) {
            if (msgs[idx].innerText.includes("Pensando")) {
              msgs[idx].remove();
              break;
            }
          }
          
          // Filtrar por palabras financieras, buró de crédito o entregas
          var replyMsg = "";
          var queryWaText = "Hola Luis Fernando Martínez, solicito información y asistencia.";
          
          if (query.includes("crédito") || query.includes("credito") || query.includes("buró") || query.includes("buro")) {
            replyMsg = "Entendido. Para darte una respuesta precisa sobre tu crédito o buró de crédito, te pondré en contacto directo con nuestro asesor experto en la materia, Luis Fernando Martínez, por WhatsApp. Él analizará tu caso personalmente para darte la mejor opción. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.";
            queryWaText = "quiero informacion de credito";
          } else if (query.includes("arrendamiento") || query.includes("leasing")) {
            replyMsg = "Entendido. Para darte una cotización exacta de arrendamiento y explicarte los beneficios fiscales, te pondré en contacto directo con nuestro asesor experto, Luis Fernando Martínez, a través de WhatsApp. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.";
            queryWaText = "quiero informacion de arrendamiento";
          } else if (query.includes("contado") || query.includes("precio")) {
            replyMsg = "Entendido. Para ofrecerte el mejor precio de contado y descuentos vigentes, te pondré en contacto directo con tu asesor experto en la materia, Luis Fernando Martínez, a través de WhatsApp. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.";
            queryWaText = "quiero informacion de contado";
          } else if (query.includes("entrega") || query.includes("entregar") || query.includes("tiempo")) {
            replyMsg = "Entendido. Para darte los tiempos exactos de entrega de las unidades en inventario o pedido especial, te pondré en contacto directo con tu asesor experto en la materia, Luis Fernando Martínez, a través de WhatsApp. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.";
            queryWaText = "quiero informacion de entrega";
          } else if (query.includes("cotiz") || query.includes("informe") || query.includes("información") || query.includes("informacion") || query.includes("info")) {
            replyMsg = "Entendido. Para darte una cotización exacta o brindarte informes detallados sobre cualquier unidad, te pondré en contacto directo con tu asesor experto en la materia, Luis Fernando Martínez, a través de WhatsApp. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.";
            queryWaText = "quiero cotizacion e informes";
          } else if (query.includes("ubicaci") || query.includes("donde est") || query.includes("dónde est") || query.includes("direcci") || query.includes("cita") || query.includes("agendar")) {
            replyMsg = "Entendido. Para darte nuestra ubicación exacta, coordinar tu visita a nuestra sala de ventas o agendar una cita con nuestro asesor experto Luis Fernando Martínez, te pondré en contacto directo por WhatsApp. Por favor, haz clic en el botón de abajo para que te enviemos la información.";
            queryWaText = "quiero agendar una cita";
          }
          
          if (replyMsg) {
            appendMessage(replyMsg, true);
            optionsContainer.innerHTML = "";
            
            var waBtn = document.createElement("button");
            waBtn.className = "option-btn";
            waBtn.style.background = "#25d366";
            waBtn.style.color = "#fff";
            waBtn.innerText = "💬 Hablar con Luis Fernando";
            waBtn.addEventListener("click", function() {
              window.open("https://wa.me/525521787900?text=" + encodeURIComponent(queryWaText), "_blank");
            });
            optionsContainer.appendChild(waBtn);
            
            var backBtn = document.createElement("button");
            backBtn.className = "option-btn";
            backBtn.innerText = "⬅️ Menú Principal";
            backBtn.addEventListener("click", function() {
              initChat();
            });
            optionsContainer.appendChild(backBtn);
            return;
          }
          
          var matchedFaq = null;
          kb.faq.options.forEach(function(opt) {
            var labelLower = opt.label.toLowerCase();
            var replyLower = opt.reply.toLowerCase();
            
            if (labelLower.includes(query) || query.includes(labelLower.replace(/[^a-z0-9 ]/g, "").trim()) || replyLower.includes(query)) {
              matchedFaq = opt;
            }
          });
          
          if (matchedFaq) {
            appendMessage(matchedFaq.reply, true);
          } else {
            appendMessage("Entendido. Para aclarar tus dudas de manera detallada y ofrecerte la mejor alternativa, te pondré en contacto directo con tu asesor experto en la materia, Luis Fernando Martínez, a través de WhatsApp. Por favor, haz clic en el botón de abajo para iniciar tu atención personalizada.", true);
            optionsContainer.innerHTML = "";
            
            var waBtn = document.createElement("button");
            waBtn.className = "option-btn";
            waBtn.style.background = "#25d366";
            waBtn.style.color = "#fff";
            waBtn.innerText = "💬 Hablar con Luis Fernando";
            waBtn.addEventListener("click", function() {
              window.open("https://wa.me/525521787900?text=Hola%20Luis%20Fernando%20Mart%C3%ADnez,%20necesito%20aclarar%20unas%20dudas%20detalladas.", "_blank");
            });
            optionsContainer.appendChild(waBtn);
            
            var backBtn = document.createElement("button");
            backBtn.className = "option-btn";
            backBtn.innerText = "⬅️ Menú Principal";
            backBtn.addEventListener("click", function() {
              initChat();
            });
            optionsContainer.appendChild(backBtn);
          }
        }, 600);
      }
      
      sendBtn.addEventListener("click", handleTextQuery);
      input.addEventListener("keypress", function(e) {
        if (e.key === "Enter") {
          handleTextQuery();
        }
      });
      
      function initChat() {
        body.innerHTML = "";
        appendMessage(config.welcome, true);
        loadOptions(config.options);
      }
      
      initChat();
    });

    // Slider Carousel Script for Multi-Photos & Auto-Timer + Promo Alternation
    var carouselStates = {};
    var promoBannerStates = {};

    window.syncCardPromoBanner = function(id, slideIdx) {
      var pState = promoBannerStates[id];
      if (!pState || !pState.promos || pState.promos.length <= 1) return;
      var targetIdx = slideIdx % pState.promos.length;
      if (pState.currentIdx === targetIdx) return;
      pState.currentIdx = targetIdx;
      var promo = pState.promos[targetIdx];

      var stickerEl = document.getElementById('sticker-' + id);
      if (stickerEl) {
        stickerEl.style.opacity = '0.3';
        setTimeout(function() {
          var sIcon = stickerEl.querySelector('.sticker-icon');
          var sText = stickerEl.querySelector('.sticker-text');
          if (sIcon) sIcon.textContent = promo.icon;
          if (sText) sText.textContent = promo.text;
          stickerEl.style.opacity = '1';
        }, 120);
      }

      var bannerEl = document.getElementById('banner-' + id);
      if (bannerEl) {
        bannerEl.style.opacity = '0.35';
        setTimeout(function() {
          var bIcon = bannerEl.querySelector('.banner-icon');
          var bTag = bannerEl.querySelector('.banner-tag');
          var bText = bannerEl.querySelector('.banner-text');
          var bStep = bannerEl.querySelector('.banner-step-pill');
          if (bIcon) bIcon.textContent = promo.icon;
          if (bTag) bTag.textContent = promo.tag;
          if (bText) bText.textContent = promo.text;
          if (bStep) bStep.textContent = (targetIdx + 1) + '/' + pState.promos.length;
          bannerEl.style.opacity = '1';
        }, 120);
      }
    };

    window.cycleCardPromoBanner = function(id, event) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var cState = carouselStates[id];
      if (cState && cState.totalSlides > 1) {
        moveCarousel(id, 1, event);
        return;
      }
      var pState = promoBannerStates[id];
      if (!pState || !pState.promos || pState.promos.length <= 1) return;
      var nextIdx = (pState.currentIdx + 1) % pState.promos.length;
      syncCardPromoBanner(id, nextIdx);
    };

    function startCarouselTimer(id) {
      var state = carouselStates[id];
      if (!state || !state.intervalMs || state.intervalMs <= 0 || state.totalSlides <= 1) return;
      if (state.timer) clearInterval(state.timer);
      state.timer = setInterval(function() {
        moveCarousel(id, 1, null, true);
      }, state.intervalMs);
    }

    function stopCarouselTimer(id) {
      var state = carouselStates[id];
      if (state && state.timer) {
        clearInterval(state.timer);
        state.timer = null;
      }
    }

    window.initCarousels = function() {
      // Inicializar estados de letreros dobles (Promo 1 / Promo 2)
      document.querySelectorAll('.card[data-promos]').forEach(function(cardEl) {
        var id = cardEl.getAttribute('data-id');
        var rawPromos = cardEl.getAttribute('data-promos');
        var promoInterval = parseInt(cardEl.getAttribute('data-promo-interval') || '3000', 10);
        if (id && rawPromos) {
          try {
            var parsedPromos = JSON.parse(decodeURIComponent(rawPromos));
            if (Array.isArray(parsedPromos) && parsedPromos.length > 1) {
              promoBannerStates[id] = {
                promos: parsedPromos,
                currentIdx: 0,
                intervalMs: promoInterval,
                timer: null
              };
            }
          } catch (e) {}
        }
      });

      document.querySelectorAll('.carousel').forEach(function(el) {
        var id = el.id.replace('carousel-', '');
        var track = el.querySelector('.carousel-track');
        var slides = el.querySelectorAll('.carousel-slide');
        var indicators = el.querySelectorAll('.indicator');
        var intervalMs = parseInt(el.getAttribute('data-interval') || '0', 10);
        
        carouselStates[id] = {
          currentIdx: 0,
          totalSlides: slides.length,
          track: track,
          indicators: indicators,
          intervalMs: intervalMs,
          timer: null
        };

        if (intervalMs > 0 && slides.length > 1) {
          startCarouselTimer(id);
        }
        
        // Touch/Swipe support
        var startX = 0;
        var isDragging = false;
        
        el.addEventListener('touchstart', function(e) {
          startX = e.touches[0].clientX;
          isDragging = true;
          stopCarouselTimer(id);
        }, { passive: true });
        
        el.addEventListener('touchend', function(e) {
          if (!isDragging) return;
          var endX = e.changedTouches[0].clientX;
          var diff = startX - endX;
          if (Math.abs(diff) > 50) {
            if (diff > 0) {
              moveCarousel(id, 1);
            } else {
              moveCarousel(id, -1);
            }
          } else {
            startCarouselTimer(id);
          }
          isDragging = false;
        }, { passive: true });
        
        // Mouse drag/swipe support
        el.addEventListener('mousedown', function(e) {
          startX = e.clientX;
          isDragging = true;
          stopCarouselTimer(id);
        });
        
        el.addEventListener('mouseup', function(e) {
          if (!isDragging) return;
          var endX = e.clientX;
          var diff = startX - endX;
          if (Math.abs(diff) > 50) {
            if (diff > 0) {
              moveCarousel(id, 1);
            } else {
              moveCarousel(id, -1);
            }
          } else {
            startCarouselTimer(id);
          }
          isDragging = false;
        });
      });

      // Si una tarjeta tiene 2 letreros promocionales pero solo 1 foto (sin carrusel activo), alternar el letrero con timer
      Object.keys(promoBannerStates).forEach(function(id) {
        var cState = carouselStates[id];
        var pState = promoBannerStates[id];
        if ((!cState || !cState.intervalMs || cState.totalSlides <= 1) && pState && pState.intervalMs > 0) {
          pState.timer = setInterval(function() {
            var nextIdx = (pState.currentIdx + 1) % pState.promos.length;
            syncCardPromoBanner(id, nextIdx);
          }, pState.intervalMs);
        }
      });
    };

    window.moveCarousel = function(id, dir, event, isAuto) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var state = carouselStates[id];
      if (!state) return;
      
      var nextIdx = state.currentIdx + dir;
      if (nextIdx < 0) {
        nextIdx = state.totalSlides - 1;
      } else if (nextIdx >= state.totalSlides) {
        nextIdx = 0;
      }
      
      setCarouselSlide(id, nextIdx, event, isAuto);
    };

    window.setCarouselSlide = function(id, idx, event, isAuto) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var state = carouselStates[id];
      if (!state) return;
      
      // Pausar cualquier video activo en este carrusel
      var carouselEl = document.getElementById('carousel-' + id);
      if (carouselEl) {
        var vids = carouselEl.querySelectorAll('video');
        vids.forEach(function(v) {
          if (!v.paused) {
            v.pause();
          }
        });
      }

      state.currentIdx = idx;
      state.track.style.transform = 'translateX(-' + (idx * 100) + '%)';
      
      state.indicators.forEach(function(ind, i) {
        if (i === idx) {
          ind.classList.add('active');
        } else {
          ind.classList.remove('active');
        }
      });

      // Sincronizar el letrero promocional si tiene 2 promociones configuradas
      syncCardPromoBanner(id, idx);

      // Si el cambio fue manual por el usuario, reiniciar el reloj del timer para darle tiempo completo de lectura
      if (!isAuto && state.intervalMs > 0) {
        startCarouselTimer(id);
      }
    };

    // Auto-focus and highlight car when arriving with #auto-[id]
    function checkHashAndFocus() {
      if (!window.location.hash) return;
      var hash = window.location.hash.replace('#', '');
      var targetCard = document.getElementById(hash) || document.getElementById('auto-' + hash);
      if (!targetCard) {
        var allCards = document.querySelectorAll('.card');
        for (var i = 0; i < allCards.length; i++) {
          if (allCards[i].id === hash || allCards[i].id === 'auto-' + hash || (allCards[i].getAttribute('data-id') === hash)) {
            targetCard = allCards[i];
            break;
          }
        }
      }
      if (targetCard) {
        setTimeout(function() {
          targetCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
          var details = targetCard.querySelector('.card-details-accordion');
          if (details) details.open = true;
          var acColor = targetCard.style.borderTopColor || 'var(--acento)';
          targetCard.style.transition = 'all 0.4s ease';
          targetCard.style.boxShadow = '0 0 35px ' + acColor + ', 0 10px 30px rgba(0,0,0,0.3)';
          targetCard.style.transform = 'scale(1.025)';
          setTimeout(function() {
            targetCard.style.boxShadow = '';
            targetCard.style.transform = '';
          }, 3500);

          // Registrar evento en Google Analytics (view_shared_car)
          if (!targetCard.dataset.trackedView) {
            targetCard.dataset.trackedView = 'true';
            try {
              var carNameEl = targetCard.querySelector('.model-name span') || targetCard.querySelector('.model-name');
              var carName = carNameEl ? carNameEl.textContent.trim() : (targetCard.getAttribute('data-id') || 'Auto');
              if (typeof gtag === 'function') {
                gtag('event', 'view_shared_car', {
                  'car_name': carName,
                  'brand_name': '${brand}',
                  'car_id': hash,
                  'source': 'enlace_directo_cliente'
                });
              }
            } catch (e) {}
          }
        }, 350);
      }
    }
    window.addEventListener('DOMContentLoaded', checkHashAndFocus);
    window.addEventListener('hashchange', checkHashAndFocus);

    // Video Lightbox Modal functions
    window.openVideoModal = function(url, title, brandName, carName, posterUrl, event) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var modal = document.getElementById('videoPlayerModal');
      var player = document.getElementById('videoModalPlayer');
      var titleEl = document.getElementById('videoModalTitle');
      var loader = document.getElementById('videoModalLoader');
      if (!modal || !player) return;

      if (titleEl) titleEl.textContent = title || 'Video del Vehículo';
      if (posterUrl) {
        player.poster = posterUrl;
      } else {
        player.removeAttribute('poster');
      }

      if (loader) loader.style.display = 'flex';

      // Asignación directa en el elemento para arranque inmediato de buffer
      player.src = url;
      player.load();
      modal.style.display = 'flex';
      setTimeout(function() {
        modal.classList.add('show');
        var playPromise = player.play();
        if (playPromise !== undefined) {
          playPromise.catch(function(err) { console.log('Autoplay notice:', err); });
        }
      }, 30);

      if (typeof gtag === 'function') {
        gtag('event', 'play_video_modal', {
          'video_title': title,
          'car_name': carName,
          'brand_name': brandName
        });
      }
    };

    // Eventos de estado de carga para el reproductor
    document.addEventListener('DOMContentLoaded', function() {
      var playerEl = document.getElementById('videoModalPlayer');
      var loaderEl = document.getElementById('videoModalLoader');
      if (playerEl && loaderEl) {
        playerEl.addEventListener('playing', function() { loaderEl.style.display = 'none'; });
        playerEl.addEventListener('canplay', function() { loaderEl.style.display = 'none'; });
        playerEl.addEventListener('waiting', function() { loaderEl.style.display = 'flex'; });
        playerEl.addEventListener('error', function() { loaderEl.style.display = 'none'; });
      }
    });

    window.closeVideoModal = function(event) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var modal = document.getElementById('videoPlayerModal');
      var player = document.getElementById('videoModalPlayer');
      var loader = document.getElementById('videoModalLoader');
      if (!modal) return;

      if (player) {
        player.pause();
        player.removeAttribute('src');
        player.removeAttribute('poster');
        player.load();
      }
      if (loader) loader.style.display = 'none';
      modal.classList.remove('show');
      setTimeout(function() {
        modal.style.display = 'none';
      }, 300);
    };

    document.addEventListener('keydown', function(e) {
      if (e.key === 'Escape') {
        window.closeVideoModal(e);
        if (typeof window.closeFichaModal === 'function') {
          window.closeFichaModal(e);
        }
      }
    });

    // Ficha Técnica Interactiva Lightbox Modal functions
    window.openFichaModal = function(url, carName, brandName, event) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var modal = document.getElementById('fichaTecnicaModal');
      var iframe = document.getElementById('fichaModalIframe');
      var titleEl = document.getElementById('fichaModalTitle');
      var extLink = document.getElementById('fichaModalExternalLink');
      var loader = document.getElementById('fichaModalLoader');
      if (!modal || !iframe) {
        window.open(url, '_blank');
        return;
      }

      if (titleEl) titleEl.textContent = carName ? ('Ficha Técnica · ' + carName) : 'Ficha Técnica Interactiva';
      if (extLink) extLink.href = url;
      if (loader) loader.style.display = 'flex';

      iframe.onload = function() {
        if (loader) loader.style.display = 'none';
      };
      iframe.src = url;
      modal.style.display = 'flex';
      document.body.style.overflow = 'hidden';
      setTimeout(function() {
        modal.classList.add('show');
      }, 25);

      if (typeof gtag === 'function') {
        gtag('event', 'open_ficha_interactiva', {
          'car_name': carName || '',
          'brand_name': brandName || '',
          'ficha_url': url
        });
      }
    };

    window.closeFichaModal = function(event) {
      if (event) {
        event.preventDefault();
        event.stopPropagation();
      }
      var modal = document.getElementById('fichaTecnicaModal');
      var iframe = document.getElementById('fichaModalIframe');
      var loader = document.getElementById('fichaModalLoader');
      if (!modal || modal.style.display === 'none') return;

      modal.classList.remove('show');
      document.body.style.overflow = '';
      setTimeout(function() {
        modal.style.display = 'none';
        if (iframe) iframe.src = 'about:blank';
        if (loader) loader.style.display = 'none';
      }, 280);
    };

    window.addEventListener('message', function(e) {
      if (e && e.data && e.data.type === 'CLOSE_FICHA_MODAL') {
        window.closeFichaModal();
      } else if (e && e.data && e.data.type === 'FICHA_READY') {
        var loader = document.getElementById('fichaModalLoader');
        if (loader) loader.style.display = 'none';
      }
    });

    // Initialize carousels
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', initCarousels);
    } else {
      initCarousels();
    }
  </script>
 </body>
</html>`;

  const fileName = `promo-${brand}.html`;
  fs.writeFileSync(path.join(promoDir, fileName), fullHtml, 'utf8');
}

// Generate index.html dynamically from template
function generateIndexHtml(dbData) {
  const templatePath = path.join(__dirname, '..', 'index_template.html');
  const outputPath = path.join(__dirname, '..', 'index.html');
  
  if (!fs.existsSync(templatePath)) {
    console.error('index_template.html not found!');
    return;
  }
  
  let html = fs.readFileSync(templatePath, 'utf8');
  const landing = dbData.landing || {};
  
  // Featured Car Spotlight section
  let featuredCarHtml = '';
  const featured = landing.featuredCar || {};
  if (featured.enabled && featured.vehicleKey && featured.vehicleKey.includes('::')) {
    const [fBrand, fId] = featured.vehicleKey.split('::');
    const fList = dbData[fBrand] || [];
    const fVehicle = fList.find(x => x.id === fId);

    if (fVehicle) {
      const fImg = optimizeCloudinaryUrl(fVehicle.image || '');
      const fAccent = fVehicle.accentColor || (fBrand === 'demos' ? '#00e5ff' : '#CC4400');
      const fBadge = (featured.customBadge && featured.customBadge.trim()) ? featured.customBadge.trim() : (fBrand === 'demos' ? '🔥 OPORTUNIDAD DESTACADA DEL MES' : '⭐ PROMOCIÓN EXCLUSIVA 0 KM');
      const fTagline = (featured.customTagline && featured.customTagline.trim()) ? featured.customTagline.trim() : '¡Aprovecha nuestro precio especial de liquidación con entrega inmediata!';
      const fBtnText = (featured.customButtonText && featured.customButtonText.trim()) ? featured.customButtonText.trim() : 'Ver Promoción y Detalles';
      const fTargetUrl = `paginas_promo/promo-${fBrand}.html#auto-${fVehicle.id}`;
      
      // Key features snippet (up to 3 bullets)
      let fBenefitsSnippet = '';
      const validFBenefits = (fVehicle.benefits || []).filter(b => b && b.trim()).slice(0, 3);
      if (validFBenefits.length > 0) {
        const items = validFBenefits.map(b => `<li class="d-flex align-items-start gap-2 mb-2 text-white-50"><i class="fa-solid fa-circle-check" style="color: #00e5ff; font-size: 0.88rem; margin-top: 3px; flex-shrink: 0;"></i> <span class="text-white" style="font-size: clamp(0.82rem, 2.8vw, 0.92rem); line-height: 1.35; word-break: break-word;">${b}</span></li>`).join('');
        fBenefitsSnippet = `<ul class="list-unstyled mb-4 p-3 rounded-3 text-start" style="background: rgba(255,255,255,0.05); border: 1px solid rgba(255,255,255,0.1);">${items}</ul>`;
      }

      featuredCarHtml = `
    <!-- Sección: Auto Destacado (Oferta Estrella) -->
    <section id="auto-destacado" class="py-5 position-relative overflow-hidden" style="background: linear-gradient(135deg, #07101e 0%, #0d1a30 100%); border-top: 2px solid #00e5ff; border-bottom: 2px solid #00e5ff;">
        <div style="position: absolute; top: -40%; right: -15%; width: 500px; height: 500px; background: radial-gradient(circle, rgba(0, 229, 255, 0.16) 0%, transparent 70%); filter: blur(60px); pointer-events: none;"></div>
        <div class="container py-3 position-relative" style="z-index: 2;">
            <div class="row align-items-center justify-content-center g-4">
                <div class="col-lg-6 text-center">
                    <div class="position-relative d-inline-block w-100" style="max-width: 520px;">
                        <a href="${fTargetUrl}" class="d-block overflow-hidden rounded-4 shadow-lg text-decoration-none" style="border: 2px solid rgba(255,255,255,0.15);">
                            <img src="${fImg}" alt="${fVehicle.name}" class="img-fluid rounded-4 w-100" style="object-fit: cover; max-height: 400px; transition: transform 0.4s ease;" onmouseover="this.style.transform='scale(1.03)'" onmouseout="this.style.transform='scale(1)'">
                        </a>
                        <span class="position-absolute top-0 start-0 m-3 badge rounded-pill px-3 py-2 text-uppercase fw-bold shadow" style="background: #000; color: #fff; font-size: 0.78rem; letter-spacing: 0.5px; border: 1px solid rgba(255,255,255,0.2);">
                            ${fBrand === 'demos' ? '⚡ AUTO DEMO LIQUIDACIÓN' : '⭐ ' + fBrand.toUpperCase() + ' 0 KM'}
                        </span>
                    </div>
                </div>

                <div class="col-lg-6 text-white text-center text-lg-start ps-lg-4">
                    <div class="d-inline-flex align-items-center gap-2 px-3 py-1 rounded-pill mb-3 shadow-sm" style="background: rgba(0, 229, 255, 0.12); border: 1px solid rgba(0, 229, 255, 0.45); color: #ffffff; font-size: clamp(0.75rem, 2.8vw, 0.85rem); font-weight: 700; letter-spacing: 0.5px; max-width: 100%; white-space: normal; text-align: center;">
                        ${fBadge}
                    </div>

                    <h2 class="display-5 fw-bold mb-2 text-white text-uppercase" style="font-family: 'Montserrat', sans-serif; font-size: clamp(1.5rem, 4.5vw, 2.5rem); line-height: 1.2; word-break: break-word;">
                        ${fVehicle.name}
                    </h2>

                    <p class="lead mb-3 text-white-50" style="font-size: clamp(0.88rem, 3vw, 1rem); line-height: 1.45; word-break: break-word;">
                        ${fTagline}
                    </p>

                    <div class="d-flex align-items-center flex-wrap justify-content-center justify-content-lg-start gap-2 gap-sm-3 mb-3">
                        ${fVehicle.listPrice ? `
                            <span class="fw-bold" style="color: #ffffff; text-decoration: line-through; text-decoration-color: #ef4444; text-decoration-thickness: 2.5px; font-size: clamp(1rem, 3.5vw, 1.25rem); white-space: nowrap;">
                                ${fVehicle.listPrice}
                            </span>
                        ` : ''}
                        <span class="display-6 fw-bold" style="color: #ffffff; font-size: clamp(1.7rem, 6vw, 2.4rem); text-shadow: 0 0 20px rgba(255, 255, 255, 0.25); white-space: nowrap; line-height: 1;">
                            ${fVehicle.price}
                        </span>
                        <span class="badge bg-success rounded-pill px-2 py-1" style="font-size: 0.75rem; white-space: nowrap;">¡OFERTA EXCLUSIVA!</span>
                    </div>

                    ${fBenefitsSnippet}

                    <div class="d-flex flex-column flex-sm-row gap-3 justify-content-center justify-content-lg-start mt-3">
                        <a href="${fTargetUrl}" class="btn btn-glow btn-lg px-4 py-3 rounded-pill fw-bold text-uppercase text-decoration-none shadow" style="color: #ffffff; border: none; font-size: 0.95rem;" onclick="if(typeof gtag==='function') { gtag('event', 'click_featured_car', { 'car_name': '${fVehicle.name}', 'brand_name': '${fBrand}' }); }">
                            <i class="fa-solid fa-car me-2"></i> ${fBtnText} <i class="fa-solid fa-arrow-right ms-2"></i>
                        </a>
                        <a href="${fVehicle.whatsapp}" target="_blank" rel="noopener" class="btn btn-outline-light btn-lg px-4 py-3 rounded-pill fw-bold text-uppercase text-decoration-none" style="font-size: 0.95rem; border-color: rgba(255,255,255,0.3);" onclick="if(typeof gtag==='function') { gtag('event', 'click_whatsapp_cotizar', { 'car_name': '${fVehicle.name}', 'brand_name': '${fBrand}' }); }">
                            <i class="fa-brands fa-whatsapp me-2 text-success" style="font-size: 1.2rem;"></i> Cotizar por WhatsApp
                        </a>
                    </div>
                </div>
            </div>
        </div>
    </section>
      `;
    }
  }
  html = html.replace(/\{\{FEATURED_CAR_SECTION\}\}/g, featuredCarHtml);

  // Carousel background images (desktop & mobile)
  const carousel = landing.carousel || [];
  const carouselMobile = landing.carouselMobile || [];
  for (let i = 0; i < 4; i++) {
    const val = optimizeCloudinaryUrl(carousel[i] || `imagenes/carrusel_${i + 1}.jpg`, 'banner');
    const valMobile = optimizeCloudinaryUrl(carouselMobile[i] || val, 'banner');
    html = html.replace(new RegExp(`\\{\\{CAROUSEL_${i + 1}\\}\\}`, 'g'), val);
    html = html.replace(new RegExp(`\\{\\{CAROUSEL_${i + 1}_MOBILE\\}\\}`, 'g'), valMobile);
  }
  
  // Newsletter registration popup
  const popupImg = optimizeCloudinaryUrl(landing.newsletterPopupImage || '', 'banner');
  html = html.replace(/\{\{NEWSLETTER_POPUP_IMAGE\}\}/g, popupImg);

  // Dynamic Backgrounds (Cloudinary or local fallback)
  const bodyBg = optimizeCloudinaryUrl(landing.bodyBg || 'imagenes/fondo_escritorio.png', 'background');
  const bodyBgMobile = optimizeCloudinaryUrl(landing.bodyBgMobile || 'imagenes/fondo_movil.png', 'background');
  html = html.replace(/\{\{BODY_BG\}\}/g, bodyBg);
  html = html.replace(/\{\{BODY_BG_MOBILE\}\}/g, bodyBgMobile);
  
  // Featured promos
  const promos = landing.promos || [];
  for (let i = 0; i < 4; i++) {
    const p = promos[i] || {};
    const img = optimizeCloudinaryUrl(p.image || '');
    const name = p.name || '';
    const desc = p.description || '';
    const wa = p.whatsapp || '';
    
    const target = (wa.startsWith('http') || wa.startsWith('https') || wa.startsWith('//') || wa.startsWith('wa.me')) ? 'target="_blank"' : '';
    html = html.replace(new RegExp(`\\{\\{OFFER_${i + 1}_IMAGE\\}\\}`, 'g'), img);
    html = html.replace(new RegExp(`\\{\\{OFFER_${i + 1}_NAME\\}\\}`, 'g'), name);
    html = html.replace(new RegExp(`\\{\\{OFFER_${i + 1}_DESC\\}\\}`, 'g'), desc);
    html = html.replace(new RegExp(`\\{\\{OFFER_${i + 1}_WA\\}\\}`, 'g'), wa);
    html = html.replace(new RegExp(`\\{\\{OFFER_${i + 1}_TARGET\\}\\}`, 'g'), target);
  }
  
  // Brand modules images
  const brandsImages = landing.brandsImages || {};
  const brandKeys = ['ram', 'dodge', 'jeep', 'fiat', 'peugeot', 'leapmotor', 'demos'];
  brandKeys.forEach(bk => {
    const val = brandsImages[bk] || `imagenes/marca_${bk}.jpg`;
    html = html.replace(new RegExp(`\\{\\{BRAND_IMAGE_${bk.toUpperCase()}\\}\\}`, 'g'), val);
  });
  
  // Reemplazar reglas de Chatbot y avatar en Landing Page
  const rulesPath = path.join(__dirname, 'chatbot_rules.json');
  let chatbotRules = {};
  if (fs.existsSync(rulesPath)) {
    try {
      chatbotRules = JSON.parse(fs.readFileSync(rulesPath, 'utf8'));
    } catch (e) {
      console.error('Error loading chatbot rules:', e);
    }
  }
  
  const portal = dbData.portal || {};
  const avatar = optimizeCloudinaryUrl(portal.avatar || 'https://res.cloudinary.com/dbxa0pozm/image/upload/v1775709817/Luis_tarjeta_gd45h6.jpg');

  html = html.replace(/\{\{CHATBOT_RULES\}\}/g, JSON.stringify(chatbotRules));
  html = html.replace(/\{\{CHATBOT_AVATAR\}\}/g, avatar);
  
  fs.writeFileSync(outputPath, html, 'utf8');
  console.log('index.html successfully generated.');
}

// Portal Config Endpoint
app.post('/api/portal-config', (req, res) => {
  const dbData = readData();
  dbData.portal = req.body;
  writeData(dbData);

  // Generate portal HTML
  generatePortalHtml(dbData);

  // Git Push automatically for the welcome portal repo
  const PORTAL_DIR = 'C:/Users/luism/Documents/portal_bienvenida';
  if (fs.existsSync(PORTAL_DIR)) {
    exec('git add .', { cwd: PORTAL_DIR }, (err, stdout, stderr) => {
      if (err) {
        console.error('Error running git add in portal:', stderr);
        return res.json({ success: true, warning: 'Guardado localmente, pero falló git add para el portal.' });
      }
      const commitMsg = `Portal Update - ${new Date().toISOString()}`;
      exec(`git commit -m "${commitMsg}"`, { cwd: PORTAL_DIR }, (err, stdout, stderr) => {
        exec('git push', { cwd: PORTAL_DIR }, (err, stdout, stderr) => {
          if (err) {
            console.error('Error running git push in portal:', stderr);
            return res.json({ success: true, warning: 'Guardado localmente, pero falló git push para el portal.' });
          }
          res.json({ success: true, message: 'Portal actualizado y publicado en GitHub Pages con éxito!' });
        });
      });
    });
  } else {
    res.json({ success: true, warning: 'Guardado localmente, pero la carpeta del portal bienvenida no fue encontrada.' });
  }
});

// Generate HTML for the welcome portal (Link Hub)
function generatePortalHtml(data) {
  const portal = data.portal || {};
  const name = portal.name || 'Luis';
  const role = portal.role || 'Tu Asesor Automotriz de Confianza';
  const avatar = optimizeCloudinaryUrl(portal.avatar || 'https://res.cloudinary.com/dbxa0pozm/image/upload/v1775709817/Luis_tarjeta_gd45h6.jpg');
  
  const headerType = portal.headerType || 'text';
  const brandTitle = portal.brandTitle || 'Aurum Autos';
  const brandSubtitle = portal.brandSubtitle || 'Car Portfolio';
  const logoUrl = optimizeCloudinaryUrl(portal.logoUrl || '');
  
  const bgType = portal.bgType || 'gradient';
  const bgImageUrl = optimizeCloudinaryUrl(portal.bgImageUrl || '');
  
  const buttons = portal.buttons || [];

  // Background style
  let bodyBgStyle = 'background: var(--bg-gradient);';
  if (bgType === 'image' && bgImageUrl) {
    bodyBgStyle = `background: url('${bgImageUrl}') no-repeat center center fixed; background-size: cover;`;
  }

  // Header content
  let headerHtml = `<h1 class="brand-title">${brandTitle}</h1><p class="brand-subtitle">${brandSubtitle}</p>`;
  if (headerType === 'logo' && logoUrl) {
    headerHtml = `<img src="${logoUrl}" alt="${brandTitle}" style="max-height: 80px; margin-bottom: 25px; object-fit: contain; max-width: 100%;">`;
  }

  // Generate buttons dynamic styling and HTML
  let buttonsHtml = '';
  let buttonsCss = '';
  buttons.forEach((btn, idx) => {
    const text = btn.text || '';
    const url = btn.url || '#';
    const color = btn.color || '#ffffff';
    const icon = btn.icon || 'fa-solid fa-arrow-right-long';
    
    buttonsHtml += `
      <a href="${url}" class="portal-btn btn-custom-${idx}">
        <span>${text}</span>
        <i class="${icon}"></i>
      </a>
    `;

    buttonsCss += `
    .btn-custom-${idx} {
      box-shadow: 0 0 15px rgba(255, 255, 255, 0.03);
    }
    .btn-custom-${idx}:hover {
      border-color: ${color};
      box-shadow: 0 0 25px ${color}40;
      background: ${color}10;
      transform: translateY(-3px);
    }
    .btn-custom-${idx}:hover i {
      transform: translateX(5px);
      color: ${color};
    }
    `;
  });

  const fullHtml = `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>${brandTitle} | ${brandSubtitle}</title>
  
  <!-- FontAwesome Icons -->
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
  
  <!-- Google Fonts -->
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Montserrat:wght@300;400;600;700&display=swap" rel="stylesheet">

  <style>
    /* VARIABLES */
    :root {
      --bg-gradient: radial-gradient(circle at center, #0e1726 0%, #05080f 100%);
      --silver-primary: #e0e0e0;
      --silver-glow: rgba(255, 255, 255, 0.8);
      --glass-bg: rgba(255, 255, 255, 0.03);
      --glass-border: rgba(255, 255, 255, 0.08);
      --glass-border-hover: rgba(255, 255, 255, 0.25);
    }

    /* GLOBAL STYLES */
    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    body {
      font-family: 'Montserrat', sans-serif;
      ${bodyBgStyle}
      color: #ffffff;
      min-height: 100vh;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      padding: 20px;
      overflow-x: hidden;
      position: relative;
    }

    /* LUXURY GEOMETRIC BACKGROUND ACCENTS */
    body::before, body::after {
      content: '';
      position: absolute;
      width: 1px;
      height: 100%;
      background: linear-gradient(to bottom, transparent, rgba(255, 255, 255, 0.05), transparent);
      z-index: 1;
      pointer-events: none;
    }
    body::before { left: 20%; transform: rotate(15deg); }
    body::after { right: 20%; transform: rotate(-15deg); }

    /* CONTAINER */
    .portal-container {
      width: 100%;
      max-width: 440px;
      text-align: center;
      z-index: 10;
      display: flex;
      flex-direction: column;
      align-items: center;
      padding: 30px 20px;
    }

    /* LOGO AND BRANDING */
    .brand-title {
      font-size: 1.8rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 4px;
      background: linear-gradient(135deg, #ffffff 30%, #a6afb8 70%, #ffffff 100%);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      margin-bottom: 5px;
      text-shadow: 0 0 20px rgba(255, 255, 255, 0.1);
    }

    .brand-subtitle {
      font-size: 0.75rem;
      font-weight: 300;
      text-transform: uppercase;
      letter-spacing: 6px;
      color: #8fa0b5;
      margin-bottom: 35px;
    }

    /* AVATAR FRAME */
    .avatar-wrapper {
      position: relative;
      width: 170px;
      height: 170px;
      margin-bottom: 25px;
    }

    .avatar-ring {
      position: absolute;
      top: -5px;
      left: -5px;
      width: 180px;
      height: 180px;
      border-radius: 50%;
      border: 1px solid rgba(255, 255, 255, 0.15);
      background: transparent;
      box-shadow: 0 0 15px rgba(255, 255, 255, 0.05);
      animation: pulseGlow 4s infinite ease-in-out;
    }

    .avatar-img {
      width: 100%;
      height: 100%;
      border-radius: 50%;
      object-fit: cover;
      border: 3px solid rgba(255, 255, 255, 0.8);
      box-shadow: 0 10px 30px rgba(0, 0, 0, 0.5), 0 0 25px rgba(255, 255, 255, 0.1);
    }

    /* PRESENTATION TEXT */
    .advisor-name {
      font-size: 1.6rem;
      font-weight: 600;
      letter-spacing: 2px;
      color: #ffffff;
      margin-bottom: 8px;
    }

    .advisor-role {
      font-size: 0.85rem;
      font-weight: 400;
      letter-spacing: 3px;
      color: #a0aec0;
      text-transform: uppercase;
      margin-bottom: 45px;
      border-bottom: 1px solid rgba(255, 255, 255, 0.1);
      padding-bottom: 15px;
      width: 80%;
    }

    /* LINKTREE BUTTON STACK */
    .links-stack {
      width: 100%;
      display: flex;
      flex-direction: column;
      gap: 20px;
      margin-bottom: 40px;
    }

    .portal-btn {
      display: flex;
      align-items: center;
      justify-content: space-between;
      width: 100%;
      padding: 18px 25px;
      background: var(--glass-bg);
      border: 1px solid var(--glass-border);
      border-radius: 12px;
      color: #ffffff;
      text-decoration: none;
      font-size: 0.95rem;
      font-weight: 600;
      letter-spacing: 1.5px;
      text-transform: uppercase;
      backdrop-filter: blur(10px);
      -webkit-backdrop-filter: blur(10px);
      transition: all 0.4s cubic-bezier(0.165, 0.84, 0.44, 1);
      box-shadow: 0 4px 15px rgba(0, 0, 0, 0.2);
    }

    .portal-btn i {
      font-size: 1.1rem;
      transition: transform 0.3s ease;
    }

    /* Dynamic buttons glow styling */
    ${buttonsCss}

    /* FOOTER */
    .portal-footer {
      margin-top: auto;
      font-size: 0.7rem;
      color: #4a5568;
      letter-spacing: 2px;
      text-transform: uppercase;
      z-index: 10;
    }

    /* KEYFRAMES */
    @keyframes pulseGlow {
      0%, 100% {
        transform: scale(1);
        opacity: 0.5;
        border-color: rgba(255, 255, 255, 0.15);
      }
      50% {
        transform: scale(1.05);
        opacity: 0.9;
        border-color: rgba(255, 255, 255, 0.4);
        box-shadow: 0 0 20px rgba(255, 255, 255, 0.15);
      }
    }

    /* RESPONSIVE DESIGN (Desktop version optimization) */
    @media (min-width: 768px) {
      .portal-container {
        max-width: 520px;
        background: rgba(255, 255, 255, 0.01);
        border: 1px solid rgba(255, 255, 255, 0.02);
        border-radius: 24px;
        padding: 50px 40px;
        box-shadow: 0 20px 50px rgba(0, 0, 0, 0.4);
        backdrop-filter: blur(5px);
      }
      
      .brand-title {
        font-size: 2.2rem;
      }
      
      .advisor-name {
        font-size: 1.8rem;
      }
    }
  </style>
</head>
<body>

  <div class="portal-container">
    <!-- BRANDING -->
    ${headerHtml}

    <!-- AVATAR -->
    <div class="avatar-wrapper">
      <div class="avatar-ring"></div>
      <img src="${avatar}" alt="${name}" class="avatar-img">
    </div>

    <!-- PRESENTATION -->
    <h2 class="advisor-name">${name}</h2>
    <p class="advisor-role">${role}</p>

    <!-- BUTTONS STACK -->
    <div class="links-stack">
      ${buttonsHtml}
    </div>

    <!-- FOOTER -->
    <p class="portal-footer">&copy; ${new Date().getFullYear()} ${brandTitle}. Todos los derechos reservados.</p>
  </div>

</body>
</html>`;

  const PORTAL_DIR = 'C:/Users/luism/Documents/portal_bienvenida';
  if (fs.existsSync(PORTAL_DIR)) {
    fs.writeFileSync(path.join(PORTAL_DIR, 'index.html'), fullHtml, 'utf8');
    console.log('[+] Portal index.html successfully generated.');
  }
}

// Generate all initial HTMLs on startup if database has info
if (require.main === module) {
  app.listen(PORT, () => {
    console.log(`Server running on http://localhost:${PORT}`);
    const data = readData();
    generateIndexHtml(data);
    generatePortalHtml(data);
    Object.keys(data).forEach(brand => {
      if (brand !== 'landing' && brand !== 'portal') {
        generateHtmlForBrand(brand, data[brand]);
      }
    });
  });
}

module.exports = {
  generateIndexHtml,
  generateHtmlForBrand,
  generatePortalHtml,
  readData,
  writeData,
  buildExportRows,
  generateExcelWorkbookBuffer,
  applyMassSpreadsheetUpdate,
  htmlDescriptionToExcel,
  excelDescriptionToHtml,
  benefitsToExcel,
  excelToBenefits
};
