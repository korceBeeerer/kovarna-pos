// Konfigurace
const API_URL = window.location.origin;

// Stav aplikace
let products = [];
let cart = [];
let stornoMode = false; // true = položky v košíku se z Excelu odečtou
let nextCartId = 1; // vlastní id položek v košíku - nezávisí na pořadí produktů v seznamu,
                    // který se během dne může obnovit (nové položky v Excelu)

// DOM elementy
const productsGrid = document.getElementById('productsGrid');
const cartItems = document.getElementById('cartItems');
const totalPrice = document.getElementById('totalPrice');
const clearBtn = document.getElementById('clearBtn');
const saveBtn = document.getElementById('saveBtn');
const customOrderBtn = document.getElementById('customOrderBtn');
const backupBtn = document.getElementById('backupBtn');
const eurRateInput = document.getElementById('eurRate');
const customOrderModal = document.getElementById('customOrderModal');
const closeModal = document.getElementById('closeModal');
const customOrderForm = document.getElementById('customOrderForm');
const serverStatus = document.getElementById('serverStatus');
const statusText = document.getElementById('statusText');
const notification = document.getElementById('notification');
const stornoModeBtn = document.getElementById('stornoModeBtn');
const cartPanel = document.getElementById('cartPanel');
const cartTitle = document.getElementById('cartTitle');
const settingsBtn = document.getElementById('settingsBtn');
const settingsModal = document.getElementById('settingsModal');
const closeSettings = document.getElementById('closeSettings');
const settingsForm = document.getElementById('settingsForm');
const excelFileInput = document.getElementById('excelFile');
const excelPathStatus = document.getElementById('excelPathStatus');
const currentExcelFile = document.getElementById('currentExcelFile');
const downloadExcelBtn = document.getElementById('downloadExcelBtn');
const uploadExcelBtn = document.getElementById('uploadExcelBtn');
const excelMonthStatus = document.getElementById('excelMonthStatus');
const monthWarning = document.getElementById('monthWarning');
const monthWarningText = document.getElementById('monthWarningText');
const monthWarningBtn = document.getElementById('monthWarningBtn');

// Funkce pro získání EUR kurzu
function getEurRate() {
    const rate = parseFloat(eurRateInput.value) || 25;
    return rate;
}

// Funkce pro převod CZK na EUR
function convertToEur(czk) {
    return czk / getEurRate();
}

// Inicializace
document.addEventListener('DOMContentLoaded', () => {
    loadProducts();
    loadConfig();
    checkServerConnection();
    setupEventListeners();
    renderCart();
});

// Načtení nastavení - pokud Excel soubor neexistuje, rovnou otevři nastavení
async function loadConfig() {
    try {
        const response = await fetch(`${API_URL}/api/config`);
        const data = await response.json();
        if (data.success) {
            updateExcelFileInfo(data);
            if (!data.exists) {
                openSettingsModal();
                showNotification('Excel soubor nenalezen - nahrajte ho v Nastavení', 'error');
            }
        }
    } catch (error) {
        console.error('Chyba při načítání nastavení:', error);
    }
}

function updateExcelFileInfo(config) {
    currentExcelFile.textContent = config.excel_filename || '-';
    currentExcelFile.title = config.excel_file || '';
    excelPathStatus.textContent = config.exists ? '✓ Soubor nalezen' : '✗ Soubor nenalezen';
    excelPathStatus.className = `settings-status ${config.exists ? 'ok' : 'error'}`;
    downloadExcelBtn.style.display = config.exists ? '' : 'none';

    // Měsíc, pro který je Excel nahraný, a upozornění při změně měsíce
    if (config.month_error) {
        excelMonthStatus.textContent = `✗ Nahráno pro: ${config.excel_month_label}`;
        excelMonthStatus.className = 'settings-status error';
    } else {
        excelMonthStatus.textContent = config.excel_month_label ? `✓ Nahráno pro: ${config.excel_month_label}` : '';
        excelMonthStatus.className = 'settings-status ok';
    }
    monthWarningText.textContent = '⚠ ' + (config.month_error || '');
    monthWarning.classList.toggle('active', Boolean(config.month_error));
}

function openSettingsModal() {
    settingsModal.classList.add('active');
}

function closeSettingsModal() {
    settingsModal.classList.remove('active');
    settingsForm.reset();
}

// Nahrání nového Excel souboru
async function saveSettings(event) {
    event.preventDefault();

    const file = excelFileInput.files[0];
    if (!file) {
        showNotification('Vyberte Excel soubor', 'error');
        return;
    }

    const formData = new FormData();
    formData.append('file', file);

    try {
        uploadExcelBtn.disabled = true;
        uploadExcelBtn.textContent = 'Nahrávání...';

        const response = await fetch(`${API_URL}/api/config/upload`, {
            method: 'POST',
            body: formData
        });

        if (response.status === 413) {
            showNotification('Soubor je příliš velký (max. 50 MB)', 'error');
            return;
        }

        const result = await response.json();

        if (response.ok && result.success) {
            updateExcelFileInfo(result);
            closeSettingsModal();
            showNotification(result.message + ', načítám produkty', 'success');
            loadProducts();
        } else {
            showNotification(result.error || 'Neznámá chyba', 'error');
        }
    } catch (error) {
        showNotification('Chyba připojení k serveru: ' + error.message, 'error');
    } finally {
        uploadExcelBtn.disabled = false;
        uploadExcelBtn.textContent = 'Nahrát a použít';
    }
}

// Kontrola připojení k serveru
async function checkServerConnection() {
    try {
        const response = await fetch(`${API_URL}/api/health`);
        if (response.ok) {
            updateServerStatus(true);
        } else {
            updateServerStatus(false);
        }
    } catch (error) {
        updateServerStatus(false);
    }
}

function updateServerStatus(connected) {
    const indicator = serverStatus.querySelector('.status-indicator');
    if (connected) {
        indicator.classList.add('connected');
        indicator.classList.remove('error');
        statusText.textContent = 'Připojeno k serveru';
    } else {
        indicator.classList.remove('connected');
        indicator.classList.add('error');
        statusText.textContent = 'Chyba připojení';
    }
}

// Pravidelné obnovení seznamu produktů (nové položky v Excelu, nový den).
// Při chybě nic nehlásí a nechá dosavadní seznam.
async function refreshProducts() {
    try {
        const response = await fetch(`${API_URL}/api/products`);
        if (!response.ok) return;
        const data = await response.json();
        if (!data.success || !data.products || data.products.length === 0) return;

        if (JSON.stringify(data.products) !== JSON.stringify(products)) {
            products = data.products;
            renderProducts();
            console.log(`Seznam produktů obnoven (den ${data.day}, ${data.products.length} produktů)`);
        }
    } catch (error) {
        console.warn('Obnovení produktů se nepovedlo:', error);
    }
}

// Načtení produktů z Excelu (přes API)
async function loadProducts() {
    try {
        const response = await fetch(`${API_URL}/api/products`);
        if (response.ok) {
            const data = await response.json();
            if (data.success && data.products) {
                products = data.products;
                renderProducts();
                console.log(`Načteno ${data.products.length} produktů z Excelu (den ${data.day})`);
            } else {
                showNotification('Chyba při načítání produktů: ' + (data.error || 'Neznámá chyba'), 'error');
                loadDefaultProducts();
            }
        } else {
            showNotification('Server není dostupný, používám výchozí produkty', 'error');
            loadDefaultProducts();
        }
    } catch (error) {
        console.error('Chyba při načítání produktů:', error);
        showNotification('Chyba připojení, používám výchozí produkty', 'error');
        loadDefaultProducts();
    }
}

// Záložní výchozí produkty (pokud Excel není dostupný)
function loadDefaultProducts() {
    products = [
        { id: 1, name: 'Podkova', price: 150 },
        { id: 2, name: 'Klíč malý', price: 200 },
        { id: 3, name: 'Klíč velký', price: 350 },
        { id: 4, name: 'Nůž', price: 500 },
        { id: 5, name: 'Mečík', price: 1200 },
        { id: 6, name: 'Sekera', price: 800 }
    ];
    renderProducts();
}

// Vykreslení produktů - textová okýnka bez obrázků
function renderProducts() {
    productsGrid.innerHTML = '';

    products.forEach(product => {
        const card = document.createElement('div');
        card.className = 'product-card';
        card.onclick = () => addToCart(product);

        card.innerHTML = `
            <div class="product-name">${product.name}</div>
            <div class="product-price">${product.price} Kč</div>
        `;

        productsGrid.appendChild(card);
    });
}

// Přidání do košíku - stejný produkt = stejný název a cena (v Excelu je
// stejný název víckrát s různou cenou, id se po obnovení seznamu může změnit)
function addToCart(product) {
    const existingItem = cart.find(item => item.name === product.name && item.price === product.price);

    if (existingItem) {
        existingItem.quantity++;
    } else {
        cart.push({
            id: nextCartId++,
            name: product.name,
            price: product.price,
            quantity: 1
        });
    }

    renderCart();
    showNotification(stornoMode ? 'Přidáno ke stornu' : 'Přidáno do košíku', 'success');
}

// Vykreslení košíku
function renderCart() {
    if (cart.length === 0) {
        cartItems.innerHTML = stornoMode
            ? '<p class="empty-cart">Vyberte produkty, které chcete stornovat</p>'
            : '<p class="empty-cart">Košík je prázdný</p>';
        totalPrice.innerHTML = '0 Kč<br><span class="price-eur">0 EUR</span>';
        saveBtn.disabled = true;
        return;
    }

    saveBtn.disabled = false;
    cartItems.innerHTML = '';

    cart.forEach(item => {
        const cartItem = document.createElement('div');
        cartItem.className = 'cart-item';

        const itemTotal = item.price * item.quantity;
        const itemTotalEur = convertToEur(itemTotal);

        cartItem.innerHTML = `
            <div class="cart-item-info">
                <div class="cart-item-name">${item.name}</div>
                <div class="cart-item-price">
                    ${item.price} Kč / ks
                    <span class="price-eur-small">(${convertToEur(item.price).toFixed(2)} EUR)</span>
                </div>
                <div class="cart-item-total">
                    ${itemTotal} Kč
                    <span class="price-eur-small">(${itemTotalEur.toFixed(2)} EUR)</span>
                </div>
            </div>
            <div class="cart-item-controls">
                <button class="quantity-btn" onclick="decreaseQuantity(${item.id})">-</button>
                <span class="quantity">${item.quantity}</span>
                <button class="quantity-btn" onclick="increaseQuantity(${item.id})">+</button>
            </div>
        `;

        cartItems.appendChild(cartItem);
    });

    updateTotal();
}

// Zvýšení množství
function increaseQuantity(productId) {
    const item = cart.find(item => item.id === productId);
    if (item) {
        item.quantity++;
        renderCart();
    }
}

// Snížení množství
function decreaseQuantity(productId) {
    const item = cart.find(item => item.id === productId);
    if (item) {
        item.quantity--;
        if (item.quantity <= 0) {
            cart = cart.filter(i => i.id !== productId);
        }
        renderCart();
    }
}

// Aktualizace celkové ceny
function updateTotal() {
    const total = cart.reduce((sum, item) => sum + (item.price * item.quantity), 0);
    const totalEur = convertToEur(total);
    const sign = stornoMode ? '−' : '';
    totalPrice.innerHTML = `${sign}${total} Kč<br><span class="price-eur">${sign}${totalEur.toFixed(2)} EUR</span>`;
}

// Vymazání košíku
function clearCart() {
    if (cart.length === 0) return;

    // Bez potvrzovacího okna - obsluha si to nepřeje (zdržuje)
    cart = [];
    renderCart();
    showNotification('Košík byl vyprázdněn', 'info');
}

// Přepnutí mezi prodejem a stornem
function toggleStornoMode() {
    // Přepnutí vyprázdní košík - bez potvrzovacího okna
    stornoMode = !stornoMode;
    cart = [];

    cartPanel.classList.toggle('storno-mode', stornoMode);
    stornoModeBtn.classList.toggle('active', stornoMode);
    stornoModeBtn.textContent = stornoMode ? 'Zpět na prodej' : 'Storno';
    cartTitle.textContent = stornoMode ? 'Storno' : 'Košík';
    saveBtn.textContent = getSaveButtonText();

    renderCart();
    showNotification(stornoMode ? 'Režim storna zapnut' : 'Režim prodeje', 'info');
}

function getSaveButtonText() {
    return stornoMode ? 'Stornovat položky' : 'Uložit objednávku';
}

// Uložení objednávky (nebo storna)
async function saveOrder() {
    if (cart.length === 0) {
        showNotification('Košík je prázdný', 'error');
        return;
    }

    const total = cart.reduce((sum, item) => sum + (item.price * item.quantity), 0);

    const orderData = {
        items: cart,
        total: total
    };

    try {
        saveBtn.disabled = true;
        saveBtn.textContent = 'Ukládání...';

        const endpoint = stornoMode ? 'storno' : 'order';
        const response = await fetch(`${API_URL}/api/${endpoint}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(orderData)
        });

        const result = await response.json();

        if (response.ok && result.success) {
            showNotification(stornoMode ? 'Položky byly stornovány!' : 'Objednávka byla uložena!', 'success');
            cart = [];
            renderCart();
        } else {
            showNotification('Chyba při ukládání: ' + (result.error || 'Neznámá chyba'), 'error');
            loadConfig(); // Např. začal nový měsíc - zobraz upozornění
        }
    } catch (error) {
        showNotification('Chyba připojení k serveru: ' + error.message, 'error');
        updateServerStatus(false);
    } finally {
        saveBtn.disabled = cart.length === 0;
        saveBtn.textContent = getSaveButtonText();
    }
}

// Přidání zakázky
function openCustomOrderModal() {
    customOrderModal.classList.add('active');
}

function closeCustomOrderModal() {
    customOrderModal.classList.remove('active');
    customOrderForm.reset();
}

function addCustomOrder(event) {
    event.preventDefault();

    const name = document.getElementById('customName').value;
    const price = parseInt(document.getElementById('customPrice').value);
    const quantity = parseInt(document.getElementById('customQuantity').value);

    // Vytvoř speciální položku přímo do košíku
    const customItem = {
        id: nextCartId++,
        name: name,
        price: price,
        quantity: quantity
    };

    cart.push(customItem);
    renderCart();
    closeCustomOrderModal();
    showNotification(`Zakázka "${name}" přidána ${stornoMode ? 'ke stornu' : 'do košíku'}`, 'success');
}

// Zobrazení notifikace
let notificationTimer = null;

function showNotification(message, type = 'info') {
    notification.textContent = message;
    notification.className = `notification ${type} show`;

    // Časovač předchozí hlášky by jinak schoval tuhle předčasně
    clearTimeout(notificationTimer);

    // Delší hlášky zůstanou déle, ať se dají dočíst; chyby ještě déle.
    // Kliknutím na hlášku se zavře hned.
    const readingTime = message.length * 70;
    const duration = type === 'error'
        ? Math.min(Math.max(8000, 4000 + readingTime), 20000)
        : Math.min(Math.max(2500, 1500 + readingTime), 8000);
    notificationTimer = setTimeout(hideNotification, duration);
}

function hideNotification() {
    clearTimeout(notificationTimer);
    notification.classList.remove('show');
}

// Vytvoření zálohy Excelu
async function createBackup() {
    try {
        backupBtn.disabled = true;
        backupBtn.innerHTML = '<span class="backup-icon">⏳</span><span class="backup-text">Zálohování...</span>';

        const response = await fetch(`${API_URL}/api/backup`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            }
        });

        const result = await response.json();

        if (response.ok && result.success) {
            showNotification('Záloha úspěšně vytvořena: ' + result.backup_filename, 'success');
        } else {
            showNotification('Chyba při zálohování: ' + (result.message || result.error || 'Neznámá chyba'), 'error');
        }
    } catch (error) {
        showNotification('Chyba připojení k serveru: ' + error.message, 'error');
    } finally {
        backupBtn.disabled = false;
        backupBtn.innerHTML = '<span class="backup-icon">💾</span><span class="backup-text">Zálohovat</span>';
    }
}

// Event listeners
function setupEventListeners() {
    clearBtn.addEventListener('click', clearCart);
    saveBtn.addEventListener('click', saveOrder);
    backupBtn.addEventListener('click', createBackup);
    customOrderBtn.addEventListener('click', openCustomOrderModal);
    closeModal.addEventListener('click', closeCustomOrderModal);
    customOrderForm.addEventListener('submit', addCustomOrder);
    stornoModeBtn.addEventListener('click', toggleStornoMode);
    settingsBtn.addEventListener('click', openSettingsModal);
    monthWarningBtn.addEventListener('click', openSettingsModal);
    closeSettings.addEventListener('click', closeSettingsModal);
    settingsForm.addEventListener('submit', saveSettings);
    notification.addEventListener('click', hideNotification);

    // Zavření nastavení kliknutím mimo okno
    settingsModal.addEventListener('click', (e) => {
        if (e.target === settingsModal) {
            closeSettingsModal();
        }
    });

    // Přepočítání cen při změně EUR kurzu
    eurRateInput.addEventListener('input', () => {
        renderCart(); // Přepočítá košík s novým kurzem
    });

    // Zavření modalu kliknutím mimo něj
    customOrderModal.addEventListener('click', (e) => {
        if (e.target === customOrderModal) {
            closeCustomOrderModal();
        }
    });

    // Pravidelná kontrola připojení
    setInterval(checkServerConnection, 30000); // Každých 30 sekund
    setInterval(loadConfig, 5 * 60 * 1000); // Kontrola změny měsíce každých 5 minut
    setInterval(refreshProducts, 5 * 60 * 1000); // Nové položky v Excelu / nový den (produkty z dnešního dne)
}

// Globální funkce pro HTML onclick
window.addToCart = addToCart;
window.increaseQuantity = increaseQuantity;
window.decreaseQuantity = decreaseQuantity;
