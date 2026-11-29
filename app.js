// ==========================================
// Vocab Nexus PWA Install & Service Worker
// ==========================================
(function () {
    let deferredPrompt = null;

    function setInstallButtonsVisibility(visible) {
        const ids = ['installAppBtn', 'installAppBtnTop'];
        ids.forEach((id) => {
            const btn = document.getElementById(id);
            if (btn) {
                btn.style.display = visible ? 'block' : 'none';
            }
        });
    }

    window.addEventListener('beforeinstallprompt', (e) => {
        e.preventDefault();
        deferredPrompt = e;
        setInstallButtonsVisibility(true);
    });

    window.addEventListener('appinstalled', () => {
        deferredPrompt = null;
        setInstallButtonsVisibility(false);
        if (typeof window.showToast === 'function') {
            window.showToast('Vocab Nexus 應用程式已安裝完成', 'success');
        }
    });

    window.installPWA = async function () {
        if (deferredPrompt) {
            deferredPrompt.prompt();
            const { outcome } = await deferredPrompt.userChoice;
            if (outcome === 'accepted') {
                setInstallButtonsVisibility(false);
            }
            deferredPrompt = null;
        } else if (typeof Swal !== 'undefined') {
            Swal.fire({
                title: '安裝應用程式',
                html: '請點擊瀏覽器選單中的 <b>「安裝應用程式」</b>，或於 iOS Safari 點擊下方 <b>「分享」</b> 按鈕後選擇 <b>「加入主畫面」</b>。',
                confirmButtonText: '我知道了',
                confirmButtonColor: '#0066FF',
            });
        }
    };

    if ('serviceWorker' in navigator) {
        window.addEventListener('load', () => {
            navigator.serviceWorker
                .register('./sw.js')
                .catch((err) => console.warn('Service Worker registration failed:', err));
        });
    }
})();
