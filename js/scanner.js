/**
 * Camera Barcode Scanner Module
 * Uses native BarcodeDetector API where supported (Android Chrome / modern Safari / macOS)
 * with smooth manual entry fallback so scanning a product pack at home or in-store is effortless.
 */

class BarcodeScannerController {
  constructor() {
    this.stream = null;
    this.animFrame = null;
    this.active = false;
  }

  isCameraAvailable() {
    return Boolean(navigator.mediaDevices && navigator.mediaDevices.getUserMedia);
  }

  hasNativeDetector() {
    return 'BarcodeDetector' in window;
  }

  async start(videoEl, onDetected, onStatus) {
    this.stop();
    if (!this.isCameraAvailable()) {
      onStatus?.('Camera access is not available in this browser — enter or paste barcode below.');
      return false;
    }

    try {
      this.stream = await navigator.mediaDevices.getUserMedia({
        video: {
          facingMode: { ideal: 'environment' },
          width: { ideal: 1280 },
          height: { ideal: 720 }
        },
        audio: false
      });

      videoEl.srcObject = this.stream;
      await videoEl.play();
      this.active = true;

      if (!this.hasNativeDetector()) {
        onStatus?.('Camera preview active. Native barcode recognition requires enabling BarcodeDetector or typing the EAN digits below.');
        return true;
      }

      const detector = new window.BarcodeDetector({
        formats: ['ean_13', 'ean_8', 'upc_a', 'upc_e', 'code_128', 'qr_code']
      });
      onStatus?.('Point camera steadily at product barcode...');

      const scanFrame = async () => {
        if (!this.active) return;
        try {
          if (videoEl.readyState >= 2) {
            const barcodes = await detector.detect(videoEl);
            if (barcodes && barcodes.length > 0 && barcodes[0].rawValue) {
              const code = String(barcodes[0].rawValue).trim();
              if (code) {
                if (navigator.vibrate) navigator.vibrate(40);
                this.stop();
                onDetected(code);
                return;
              }
            }
          }
        } catch (e) {
          // Continue scanning next frame
        }
        this.animFrame = window.setTimeout(scanFrame, 220);
      };

      scanFrame();
      return true;
    } catch (err) {
      this.stop();
      onStatus?.('Camera permission denied or unavailable — enter barcode manually below.');
      return false;
    }
  }

  stop() {
    this.active = false;
    if (this.animFrame) {
      window.clearTimeout(this.animFrame);
      this.animFrame = null;
    }
    if (this.stream) {
      this.stream.getTracks().forEach((t) => t.stop());
      this.stream = null;
    }
  }
}

export const barcodeScanner = new BarcodeScannerController();
