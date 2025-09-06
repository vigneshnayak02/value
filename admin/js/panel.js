// Check authentication status
const isAuthenticated = localStorage.getItem('isAdminAuthenticated') === 'true';
if (!isAuthenticated) {
    window.location.href = 'login.html';
}

import { db, ref, onValue, set, remove, storage, get } from '../../js/firebase-config.js';
import { ref as storageRef, uploadBytes, getDownloadURL } from "https://www.gstatic.com/firebasejs/10.8.0/firebase-storage.js";
import { processExcelData, importProductsToFirebase } from './excel-import.js';

// Firebase References
const productsRef = ref(db, 'products');
const settingsRef = ref(db, 'settings');

// DOM Elements
const productForm = document.getElementById('productForm');
const productFormElement = document.getElementById('productFormElement');
const formTitle = document.getElementById('formTitle');
const productsTableBody = document.getElementById('productsTableBody');
const myShopProductsTableBody = document.getElementById('myShopProductsTableBody');
const addProductBtn = document.getElementById('addProductBtn');
const deleteSelectedBtn = document.getElementById('deleteSelectedBtn');
const logoutBtn = document.getElementById('logoutBtn');
const themeToggle = document.getElementById('themeToggle');
const featuredVisibleToggle = document.getElementById('featuredVisible');
const allProductsVisibleToggle = document.getElementById('allProductsVisible');
const myShopVisibleToggle = document.getElementById('myShopVisible');
const imageUrlInput = document.getElementById('imageUrl');
const imageFileInput = document.getElementById('imageFile');
const imagePreview = document.getElementById('imagePreview');
const excelFileInput = document.getElementById('excelFileInput');
const importExcelBtn = document.getElementById('importExcelBtn');

// Filter Elements
const adminSearchInput = document.getElementById('adminSearchInput');
const adminCategoryFilter = document.getElementById('adminCategoryFilter');
const showFeaturedOnlyBtn = document.getElementById('showFeaturedOnly');
const clearFiltersBtn = document.getElementById('clearFilters');

// My Shop Filter Elements
const myShopSearchInput = document.getElementById('myShopSearchInput');
const myShopCategoryFilter = document.getElementById('myShopCategoryFilter');
const myShopFeaturedOnlyBtn = document.getElementById('myShopFeaturedOnly');
const myShopClearFiltersBtn = document.getElementById('myShopClearFilters');

// Filter State
let currentFilters = {
    main: {
        search: '',
        category: '',
        featuredOnly: false
    },
    myShop: {
    search: '',
    category: '',
    featuredOnly: false
    }
};

// Global variable to store images
let productImages = [];

// Generate unique ID
function generateUniqueId() {
    return Date.now().toString(36) + Math.random().toString(36).substr(2);
}

// Firebase Operations
async function updateProducts(products) {
    try {
        await set(productsRef, products);
        showNotification('Products updated successfully!');
    } catch (error) {
        console.error('Error updating products:', error);
        showNotification('Error updating products', 'error');
    }
}

async function updateSettings(settings) {
    try {
        await set(settingsRef, settings);
        showNotification('Settings updated successfully!');
    } catch (error) {
        console.error('Error updating settings:', error);
        showNotification('Error updating settings', 'error');
    }
}

// Initialize image preview handlers
function setupImagePreview() {
    // Clear productImages when showing form
    productImages = [];
    
    imageFileInput.addEventListener('change', async (e) => {
        if (e.target.files && e.target.files.length > 0) {
            for (const file of e.target.files) {
                // Check file size (max 2MB)
                if (file.size > 2 * 1024 * 1024) {
                    showNotification(`Image ${file.name} is too large (max 2MB)`, 'error');
                    continue;
        }

                // Check file type
                if (!file.type.startsWith('image/')) {
                    showNotification(`File ${file.name} is not an image`, 'error');
                    continue;
                }

                try {
                    const base64Image = await convertImageToBase64(file);
                    // Check if image already exists in productImages
                    if (!productImages.includes(base64Image)) {
                        productImages.push(base64Image);
                        showNotification(`Image ${file.name} added successfully!`, 'success');
                    } else {
                        showNotification(`Image ${file.name} already exists`, 'warning');
                    }
                } catch (error) {
                    console.error('Error reading image:', error);
                    showNotification(`Error reading image ${file.name}`, 'error');
                }
            }
            updateImagePreview();
        }
    });
}

function showImagePreview(src) {
    imagePreview.innerHTML = `
        <img src="${src}" alt="Preview" style="max-width: 200px; max-height: 200px; object-fit: contain;">
        <div style="margin-top: 10px; color: green;">✓ Image ready for upload</div>
    `;
    imagePreview.classList.add('active');
}

// Product Form Management
function showProductForm(product = null) {
    formTitle.textContent = product ? 'Edit Product' : 'Add New Product';
    productForm.style.display = 'block';
    productFormElement.reset(); // Reset form first
    imagePreview.innerHTML = ''; // Clear preview
    imagePreview.classList.remove('active');
    
    // Clear existing image URLs
    const imageUrlList = document.querySelector('.image-url-list');
    imageUrlList.innerHTML = '';
    
    // Reset productImages array
    productImages = [];

    if (product) {
        document.getElementById('productId').value = product.id;
        document.getElementById('title').value = product.title || '';
        document.getElementById('brand').value = product.brand || '';
        document.getElementById('category').value = product.category || '';
        document.getElementById('originalPrice').value = product.originalPrice || '';
        document.getElementById('discountedPrice').value = product.discountedPrice || '';
        document.getElementById('discountPercentage').value = product.discountPercentage || '';
        document.getElementById('rating').value = product.rating || '';
        document.getElementById('ratingCount').value = product.ratingCount || '';
        document.getElementById('offerTag').value = product.offerTag || '';
        document.getElementById('deliveryInfo').value = product.deliveryInfo || '';
        document.getElementById('description').value = product.description || '';
        document.getElementById('productUrl').value = product.productUrl || '';
        document.getElementById('whatsappNumber').value = product.whatsappNumber || '919951806045';
        document.getElementById('featured').checked = product.featured || false;
        document.getElementById('myShop').checked = product.myShop || false;

        // Handle multiple images
        if (product.images && Array.isArray(product.images)) {
            // Add all images to productImages array
            productImages = [...product.images];
            
            // Create URL inputs for each image
            product.images.forEach((imageUrl, index) => {
                if (index === 0) {
                    // Set the first image to the main image URL input
                    imageUrlInput.value = imageUrl;
                } else {
                    // Add additional image URLs
                    addImageUrlInput(imageUrl);
                }
            });
            
            // Update image preview
            updateImagePreview();
        } else if (product.imageUrl) {
            // Handle legacy single image
            imageUrlInput.value = product.imageUrl;
            productImages = [product.imageUrl];
            updateImagePreview();
        }
    } else {
        document.getElementById('productId').value = '';
        document.getElementById('whatsappNumber').value = '919951806045';
        // Add one empty image URL input
        addImageUrlInput();
    }

    // Scroll to the form for better visibility
    productForm.scrollIntoView({ behavior: 'smooth' });
}

function hideProductForm() {
    productForm.style.display = 'none';
    productFormElement.reset();
    imagePreview.innerHTML = '';
    imagePreview.classList.remove('active');
}

// Firebase Operations
async function convertImageToBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = (error) => reject(error);
        reader.readAsDataURL(file);
    });
}

async function handleFormSubmit(event) {
    event.preventDefault();
    showNotification('Processing... Please wait', 'success');
    
    const formData = new FormData(event.target);
    const productId = formData.get('productId') || generateUniqueId();

    try {
        // Get all image URLs from inputs
        const imageUrlInputs = document.querySelectorAll('.image-url-input');
        const imageUrls = Array.from(imageUrlInputs)
            .map(input => input.value)
            .filter(url => url.trim() !== '');

        // Create a Set to store unique images
        const uniqueImages = new Set([...imageUrls]);
        
        // Add uploaded images only if they're not already in the set
        productImages.forEach(image => {
            if (!uniqueImages.has(image)) {
                uniqueImages.add(image);
            }
        });

        // Convert Set back to array
        const allImages = Array.from(uniqueImages).filter(Boolean);

        const product = {
            id: productId,
            title: formData.get('title'),
            description: formData.get('description'),
            brand: formData.get('brand'),
            category: formData.get('category'),
            originalPrice: parseFloat(formData.get('originalPrice')),
            discountedPrice: parseFloat(formData.get('discountedPrice')),
            discountPercentage: parseInt(formData.get('discountPercentage')) || 0,
            rating: parseFloat(formData.get('rating')) || 0,
            ratingCount: parseInt(formData.get('ratingCount')) || 0,
            featured: formData.get('featured') === 'on',
            myShop: formData.get('myShop') === 'on',
            productUrl: formData.get('productUrl'),
            deliveryInfo: formData.get('deliveryInfo'),
            offerTag: formData.get('offerTag'),
            whatsappNumber: formData.get('whatsappNumber')
        };

        // Only add images if there are any
        if (allImages.length > 0) {
            product.images = allImages;
            product.imageUrl = allImages[0]; // Keep first image as main image for compatibility
        }

        // Update the existing product or create a new one
        await set(ref(db, `products/${productId}`), product);
        showNotification('✅ Product saved successfully!');
        hideProductForm();
        displayProducts();
    } catch (error) {
        console.error('Error saving product:', error);
        showNotification('❌ Error saving product: ' + error.message, 'error');
    }
}

// Product Display Management
function displayProducts() {
    const productsListener = onValue(productsRef, (snapshot) => {
        const productsData = snapshot.val() || {};
        let products = Object.keys(productsData).map(key => ({ id: key, ...productsData[key] }));
        
        // Separate My Shop products from regular products
        let regularProducts = products.filter(product => !product.myShop);
        let myShopProducts = products.filter(product => product.myShop);

        // Apply filters to regular products
        let filteredProducts = [...regularProducts];
        if (currentFilters.main.search) {
            const searchTerm = currentFilters.main.search.toLowerCase();
            filteredProducts = filteredProducts.filter(product =>
                (product.title?.toLowerCase() || '').includes(searchTerm) ||
                (product.brand?.toLowerCase() || '').includes(searchTerm) ||
                (product.description?.toLowerCase() || '').includes(searchTerm) ||
                (product.category?.toLowerCase() || '').includes(searchTerm)
            );
        }
        if (currentFilters.main.category) {
            filteredProducts = filteredProducts.filter(product =>
                product.category === currentFilters.main.category
            );
        }
        if (currentFilters.main.featuredOnly) {
            filteredProducts = filteredProducts.filter(product =>
                product.featured
            );
        }

        // Apply filters to My Shop products
        let filteredMyShopProducts = [...myShopProducts];
        if (currentFilters.myShop.search) {
            const searchTerm = currentFilters.myShop.search.toLowerCase();
            filteredMyShopProducts = filteredMyShopProducts.filter(product =>
                (product.title?.toLowerCase() || '').includes(searchTerm) ||
                (product.brand?.toLowerCase() || '').includes(searchTerm) ||
                (product.description?.toLowerCase() || '').includes(searchTerm) ||
                (product.category?.toLowerCase() || '').includes(searchTerm)
            );
        }
        if (currentFilters.myShop.category) {
            filteredMyShopProducts = filteredMyShopProducts.filter(product =>
                product.category === currentFilters.myShop.category
            );
        }
        if (currentFilters.myShop.featuredOnly) {
            filteredMyShopProducts = filteredMyShopProducts.filter(product =>
                product.featured
            );
        }

        // Update main products table
        productsTableBody.innerHTML = filteredProducts.map(product => `
            <tr>
                <td>
                    <input type="checkbox" class="product-checkbox" data-product-id="${product.id}" onchange="updateDeleteButton()">
                </td>
                <td class="image-cell">
                    <div class="product-image-container">
                        <img src="${product.images?.[0] || product.imageUrl || 'https://via.placeholder.com/50'}" 
                             alt="${product.title}" 
                             class="product-image"
                             onerror="this.src='https://via.placeholder.com/50'"
                             title="${product.images?.length > 1 ? `+${product.images.length - 1} more images` : ''}">
                        ${product.images?.length > 1 ? `<span class="image-count">+${product.images.length - 1}</span>` : ''}
                    </div>
                </td>
                <td>${product.title || 'N/A'}</td>
                <td>${product.brand || 'N/A'}</td>
                <td>${product.category || 'N/A'}</td>
                <td>${product.discountedPrice ? `₹${product.discountedPrice}` : 'N/A'}</td>
                <td>${product.featured ? 'Yes' : 'No'}</td>
                <td>
                    <button class="btn btn-primary btn-sm" onclick='editProduct(${JSON.stringify(product).replace(/'/g, "&#39;")})'>Edit</button>
                    <button class="btn btn-secondary btn-sm" onclick='duplicateProduct(${JSON.stringify(product).replace(/'/g, "&#39;")})'>
                        <i class="fas fa-copy"></i>
                    </button>
                    <button class="btn btn-danger btn-sm" onclick="deleteProduct('${product.id}')">Delete</button>
                </td>
            </tr>
        `).join('');

        // Update My Shop products table
        myShopProductsTableBody.innerHTML = filteredMyShopProducts.map(product => `
            <tr>
                <td>
                    <input type="checkbox" class="my-shop-checkbox" data-product-id="${product.id}" onchange="updateDeleteButton()">
                </td>
                <td class="image-cell">
                    <div class="product-image-container">
                        <img src="${product.images?.[0] || product.imageUrl || 'https://via.placeholder.com/50'}" 
                             alt="${product.title}" 
                             class="product-image"
                             onerror="this.src='https://via.placeholder.com/50'"
                             title="${product.images?.length > 1 ? `+${product.images.length - 1} more images` : ''}">
                        ${product.images?.length > 1 ? `<span class="image-count">+${product.images.length - 1}</span>` : ''}
                    </div>
                </td>
                <td>${product.title || 'N/A'}</td>
                <td>${product.brand || 'N/A'}</td>
                <td>${product.category || 'N/A'}</td>
                <td>${product.discountedPrice ? `₹${product.discountedPrice}` : 'N/A'}</td>
                <td>
                    <button class="btn btn-primary btn-sm" onclick='editProduct(${JSON.stringify(product).replace(/'/g, "&#39;")})'>Edit</button>
                    <button class="btn btn-secondary btn-sm" onclick='duplicateProduct(${JSON.stringify(product).replace(/'/g, "&#39;")})'>
                        <i class="fas fa-copy"></i>
                    </button>
                    <button class="btn btn-danger btn-sm" onclick="deleteProduct('${product.id}')">Delete</button>
                </td>
            </tr>
        `).join('');

        // Update category filters
        updateCategoryFilter(regularProducts, adminCategoryFilter, 'main');
        updateCategoryFilter(myShopProducts, myShopCategoryFilter, 'myShop');
        updateDeleteButton();
    });

    // Clean up listener when function is called again
    if (window.currentProductsListener) {
        window.currentProductsListener();
    }
    window.currentProductsListener = productsListener;
}

// Bulk Selection Functions
function toggleSelectAll(checkbox) {
    const checkboxes = document.querySelectorAll('.product-checkbox');
    checkboxes.forEach(cb => cb.checked = checkbox.checked);
    updateDeleteButton();
}

function toggleSelectAllMyShop(checkbox) {
    const checkboxes = document.querySelectorAll('.my-shop-checkbox');
    checkboxes.forEach(cb => cb.checked = checkbox.checked);
    updateDeleteButton();
}

function updateDeleteButton() {
    const regularCheckboxes = document.querySelectorAll('.product-checkbox:checked');
    const myShopCheckboxes = document.querySelectorAll('.my-shop-checkbox:checked');
    const totalSelected = regularCheckboxes.length + myShopCheckboxes.length;
    
    deleteSelectedBtn.style.display = totalSelected > 0 ? 'inline-block' : 'none';
    deleteSelectedBtn.textContent = `Delete Selected (${totalSelected})`;
}

async function deleteSelectedProducts() {
    const regularCheckboxes = document.querySelectorAll('.product-checkbox:checked');
    const myShopCheckboxes = document.querySelectorAll('.my-shop-checkbox:checked');
    const totalSelected = regularCheckboxes.length + myShopCheckboxes.length;
    
    if (totalSelected === 0) return;

    const productIds = [
        ...Array.from(regularCheckboxes).map(cb => cb.dataset.productId),
        ...Array.from(myShopCheckboxes).map(cb => cb.dataset.productId)
    ];

    if (!confirm(`Are you sure you want to delete ${totalSelected} selected products?`)) return;

    try {
        for (const productId of productIds) {
            const productRef = ref(db, `products/${productId}`);
            await remove(productRef);
        }
        showNotification(`✅ ${totalSelected} products deleted successfully!`);
        document.getElementById('selectAllCheckbox').checked = false;
        document.getElementById('selectAllMyShopCheckbox').checked = false;
        updateDeleteButton();
    } catch (error) {
        console.error('Error deleting products:', error);
        showNotification(`❌ Error deleting products: ${error.message}`, 'error');
    }
}

// Product Operations
async function deleteProduct(productId) {
    if (!productId) {
        showNotification('Error: Product ID is missing.', 'error');
        return;
    }
    if (!confirm(`Are you sure you want to delete product ID: ${productId}?`)) return;

    const productRef = ref(db, `products/${productId}`);

    try {
        await remove(productRef);
        showNotification(`Product ${productId} deleted successfully!`);
    } catch (error) {
        console.error('Error deleting product:', error);
        showNotification(`Error deleting product: ${error.message}`, 'error');
    }
}

async function duplicateProduct(product) {
    const duplicatedProduct = {
        ...product,
        id: generateUniqueId(), // Generate new ID
        title: `${product.title || 'Product'} (Copy)`
    };
    
    try {
        await set(ref(db, `products/${duplicatedProduct.id}`), duplicatedProduct);
        showNotification('Product duplicated successfully!');
        displayProducts(); // Refresh the table
    } catch (error) {
        console.error('Error duplicating product:', error);
        showNotification('Error duplicating product', 'error');
    }
}

// Filter Management
function updateCategoryFilter(products, filterElement, section) {
    if (!filterElement) return;
    
    const categories = [...new Set(products.map(product => product.category))];
    filterElement.innerHTML = `
        <option value="">All Categories</option>
        ${categories.map(category => `
            <option value="${category}" ${currentFilters[section].category === category ? 'selected' : ''}>
                ${category}
            </option>
        `).join('')}
    `;
}

function handleSearchInput(e, section) {
    currentFilters[section].search = e.target.value;
    displayProducts();
}

function handleCategoryChange(e, section) {
    currentFilters[section].category = e.target.value;
    displayProducts();
}

function handleFeaturedToggle(section) {
    currentFilters[section].featuredOnly = !currentFilters[section].featuredOnly;
    const button = section === 'main' ? showFeaturedOnlyBtn : myShopFeaturedOnlyBtn;
    button.classList.toggle('active');
    displayProducts();
}

function clearFilters(section) {
    currentFilters[section] = {
        search: '',
        category: '',
        featuredOnly: false
    };
    
    if (section === 'main') {
    adminSearchInput.value = '';
    adminCategoryFilter.value = '';
    showFeaturedOnlyBtn.classList.remove('active');
    } else {
        myShopSearchInput.value = '';
        myShopCategoryFilter.value = '';
        myShopFeaturedOnlyBtn.classList.remove('active');
    }
    
    displayProducts();
}

// Theme Management
function toggleTheme() {
    document.body.classList.toggle('dark-mode');
    const isDarkMode = document.body.classList.contains('dark-mode');
    themeToggle.innerHTML = isDarkMode ? '<i class="fas fa-sun"></i>' : '<i class="fas fa-moon"></i>';
    localStorage.setItem('darkMode', isDarkMode);
}

// Visibility Management
async function handleVisibilityChange() {
    const settings = {
        sectionVisibility: {
            featuredProducts: featuredVisibleToggle.checked,
            allProducts: allProductsVisibleToggle.checked,
            myShop: myShopVisibleToggle.checked
        }
    };
    try {
        await updateSettings(settings);
        showNotification('Visibility settings updated successfully!');
    } catch (error) {
        console.error('Error updating visibility settings:', error);
        showNotification('Error updating visibility settings', 'error');
    }
}

// Notifications
function showNotification(message, type = 'success') {
    // Remove any existing notifications first
    const existingNotifications = document.querySelectorAll('.notification');
    existingNotifications.forEach(notification => notification.remove());

    const notification = document.createElement('div');
    notification.className = `notification ${type}`;
    notification.textContent = message;
    notification.style.position = 'fixed';
    notification.style.top = '20px';
    notification.style.right = '20px';
    notification.style.padding = '15px 25px';
    notification.style.borderRadius = '5px';
    notification.style.backgroundColor = type === 'success' ? '#4CAF50' : '#f44336';
    notification.style.color = 'white';
    notification.style.boxShadow = '0 2px 5px rgba(0,0,0,0.2)';
    notification.style.zIndex = '1000';
    notification.style.animation = 'slideIn 0.5s ease-out';
    notification.style.minWidth = '300px';
    
    // Add CSS animation
    const style = document.createElement('style');
    style.textContent = `
        @keyframes slideIn {
            from {
                transform: translateX(100%);
                opacity: 0;
            }
            to {
                transform: translateX(0);
                opacity: 1;
            }
        }
        @keyframes slideOut {
            from {
                transform: translateX(0);
                opacity: 1;
            }
            to {
                transform: translateX(100%);
                opacity: 0;
            }
        }
    `;
    document.head.appendChild(style);
    
    document.body.appendChild(notification);
    
    // Set a clear timeout for exactly 3 seconds
    const timeoutId = setTimeout(() => {
        notification.style.animation = 'slideOut 0.5s ease-in';
        notification.addEventListener('animationend', () => {
        notification.remove();
            style.remove();
        });
    }, 3000);

    // Store the timeout ID on the notification element
    notification.dataset.timeoutId = timeoutId;
}

// Excel Import Functions
async function handleExcelImport(event) {
    const file = event.target.files[0];
    if (!file) {
        showNotification('No file selected', 'error');
        return;
    }

    // Check file extension
    const fileExtension = file.name.split('.').pop().toLowerCase();
    if (!['xlsx', 'xls'].includes(fileExtension)) {
        showNotification('Please select an Excel file (.xlsx or .xls)', 'error');
        return;
    }

    // Reset the file input to ensure it triggers change event next time
    event.target.value = '';

    try {
        const reader = new FileReader();
        reader.onload = async function(e) {
            try {
                console.log('Reading Excel file...');
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                
                // Get the first sheet
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                console.log('Sheet loaded:', workbook.SheetNames[0]);
                
                // Convert to JSON with header: 1 to get array of arrays
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                console.log('Excel data rows:', jsonData.length);

                if (jsonData.length < 2) {
                    throw new Error('Excel file is empty or contains only headers');
                }

                // Show processing notification
                showNotification('Processing Excel file...', 'success');

                // Process the Excel data
                console.log('Processing Excel data...');
                const products = processExcelData(jsonData);
                console.log('Processed products:', products.length);
                
                // Import products to Firebase
                console.log('Importing to Firebase...');
                const importedCount = await importProductsToFirebase(products);
                
                // Show success notification with count
                showNotification(`✅ Successfully imported ${importedCount} products from Excel!`, 'success');
                displayProducts(); // Refresh the display
            } catch (error) {
                console.error('Excel processing error:', error);
                showNotification(`❌ Error processing Excel file: ${error.message}`, 'error');
            }
        };

        reader.onerror = function(error) {
            console.error('FileReader error:', error);
            showNotification('❌ Error reading the file', 'error');
        };

        reader.readAsArrayBuffer(file);
    } catch (error) {
        console.error('Excel import error:', error);
        showNotification(`❌ Error reading Excel file: ${error.message}`, 'error');
    }
}

// Function to add new image URL input
function addImageUrlInput(initialValue = '') {
    const imageUrlList = document.querySelector('.image-url-list');
    const inputGroup = document.createElement('div');
    inputGroup.className = 'image-url-input-group';
    inputGroup.innerHTML = `
        <input type="url" class="image-url-input" placeholder="Enter image URL" value="${initialValue}">
        <button type="button" class="remove-url" onclick="removeImageUrl(this)">
            <i class="fas fa-times"></i>
        </button>
    `;
    imageUrlList.appendChild(inputGroup);
}

// Function to remove image URL input
function removeImageUrl(button) {
    button.closest('.image-url-input-group').remove();
}

// Function to remove image from preview
function removeImage(index) {
    productImages.splice(index, 1);
    updateImagePreview();
}

// Function to update image preview
function updateImagePreview() {
    const previewContainer = document.getElementById('imagePreview');
    previewContainer.innerHTML = productImages.map((image, index) => `
        <div class="image-preview-item">
            <img src="${image}" alt="Preview ${index + 1}">
            <button type="button" class="remove-image" onclick="removeImage(${index})">
                <i class="fas fa-times"></i>
            </button>
        </div>
    `).join('');
}

// Initialize
function initializeAdminPanel() {
    setupImagePreview();
    displayProducts();
    
    // Event Listeners
    addProductBtn.addEventListener('click', () => showProductForm());
    deleteSelectedBtn.addEventListener('click', deleteSelectedProducts);
    productFormElement.addEventListener('submit', handleFormSubmit);
    logoutBtn.addEventListener('click', () => {
        localStorage.removeItem('isAdminAuthenticated');
        window.location.href = 'login.html';
    });
    themeToggle.addEventListener('click', toggleTheme);
    featuredVisibleToggle.addEventListener('change', handleVisibilityChange);
    allProductsVisibleToggle.addEventListener('change', handleVisibilityChange);
    myShopVisibleToggle.addEventListener('change', handleVisibilityChange);
    adminSearchInput.addEventListener('input', (e) => handleSearchInput(e, 'main'));
    adminCategoryFilter.addEventListener('change', (e) => handleCategoryChange(e, 'main'));
    showFeaturedOnlyBtn.addEventListener('click', () => handleFeaturedToggle('main'));
    clearFiltersBtn.addEventListener('click', () => clearFilters('main'));

    // Excel import event listeners
    importExcelBtn.addEventListener('click', () => {
        // Clear the file input before clicking
        excelFileInput.value = '';
        excelFileInput.click();
    });
    excelFileInput.addEventListener('change', handleExcelImport);

    // My Shop filter event listeners
    if (myShopSearchInput) {
        myShopSearchInput.addEventListener('input', (e) => handleSearchInput(e, 'myShop'));
    }
    if (myShopCategoryFilter) {
        myShopCategoryFilter.addEventListener('change', (e) => handleCategoryChange(e, 'myShop'));
    }
    if (myShopFeaturedOnlyBtn) {
        myShopFeaturedOnlyBtn.addEventListener('click', () => handleFeaturedToggle('myShop'));
    }
    if (myShopClearFiltersBtn) {
        myShopClearFiltersBtn.addEventListener('click', () => clearFilters('myShop'));
    }

    // Load initial theme
    const savedTheme = localStorage.getItem('darkMode') === 'true';
    if (savedTheme) {
        document.body.classList.add('dark-mode');
        themeToggle.innerHTML = '<i class="fas fa-sun"></i>';
    }

    // Load initial visibility settings
    onValue(settingsRef, (snapshot) => {
        const settings = snapshot.val() || { 
            sectionVisibility: { 
                featuredProducts: true, 
                allProducts: true,
                myShop: true 
            } 
        };
        if (featuredVisibleToggle) featuredVisibleToggle.checked = settings.sectionVisibility.featuredProducts;
        if (allProductsVisibleToggle) allProductsVisibleToggle.checked = settings.sectionVisibility.allProducts;
        if (myShopVisibleToggle) myShopVisibleToggle.checked = settings.sectionVisibility.myShop;
    }, { onlyOnce: true });
}

// Make functions available globally
window.showProductForm = showProductForm;
window.hideProductForm = hideProductForm;
window.editProduct = showProductForm;
window.duplicateProduct = duplicateProduct;
window.deleteProduct = deleteProduct;
window.toggleSelectAll = toggleSelectAll;
window.toggleSelectAllMyShop = toggleSelectAllMyShop;
window.updateDeleteButton = updateDeleteButton;
window.deleteSelectedProducts = deleteSelectedProducts;
window.addImageUrlInput = addImageUrlInput;
window.removeImageUrl = removeImageUrl;
window.removeImage = removeImage;

// Initialize event listeners and admin panel
document.addEventListener('DOMContentLoaded', () => {
    initializeAdminPanel();
    
    // Set up form submission handler
    productFormElement.addEventListener('submit', handleFormSubmit);
    
    // Set up Excel import handler with click event
    importExcelBtn.addEventListener('click', () => {
        // Clear the file input before clicking
        excelFileInput.value = '';
        excelFileInput.click();
    });
    
    // Set up Excel file input change event
    excelFileInput.addEventListener('change', handleExcelImport);
    
    // Set up other event listeners
    addProductBtn.addEventListener('click', () => showProductForm());
    logoutBtn.addEventListener('click', () => {
        localStorage.removeItem('isAdminAuthenticated');
        window.location.href = 'login.html';
    });
    
    // Set up filter event listeners
    adminSearchInput.addEventListener('input', (e) => handleSearchInput(e, 'main'));
    adminCategoryFilter.addEventListener('change', (e) => handleCategoryChange(e, 'main'));
    showFeaturedOnlyBtn.addEventListener('click', () => handleFeaturedToggle('main'));
    clearFiltersBtn.addEventListener('click', () => clearFilters('main'));
    
    // Set up theme toggle
    themeToggle.addEventListener('click', toggleTheme);
    
    // Set up visibility toggles
    featuredVisibleToggle.addEventListener('change', handleVisibilityChange);
    allProductsVisibleToggle.addEventListener('change', handleVisibilityChange);
    myShopVisibleToggle.addEventListener('change', handleVisibilityChange);
    
    // Set up image preview
    setupImagePreview();
});