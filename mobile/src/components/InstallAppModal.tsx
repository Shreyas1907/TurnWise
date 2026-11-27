import React, { useState, useEffect } from 'react';
import {
  View,
  Text,
  TouchableOpacity,
  StyleSheet,
  Modal,
  ScrollView,
  Platform,
  Linking,
  Alert
} from 'react-native';
import { Colors, Shadows, Radii, Spacing, Typography } from '../theme/tokens';

interface InstallAppModalProps {
  visible: boolean;
  onClose: () => void;
  deferredPrompt?: any;
}

export const InstallAppModal: React.FC<InstallAppModalProps> = ({
  visible,
  onClose,
  deferredPrompt
}) => {
  const [installSuccess, setInstallSuccess] = useState(false);

  const handleNativeInstall = async () => {
    if (deferredPrompt) {
      try {
        deferredPrompt.prompt();
        const { outcome } = await deferredPrompt.userChoice;
        if (outcome === 'accepted') {
          setInstallSuccess(true);
        }
      } catch (e) {
        console.warn('Install prompt error', e);
      }
    } else {
      const msg = 'To install TurnWise on your device:\n\n• Android (Chrome): Tap the top-right menu (⋮) ➔ select "Install app" or "Add to Home screen".\n\n• iPhone (Safari): Tap the Share button (⎋) at the bottom ➔ select "Add to Home Screen".';
      if (Platform.OS === 'web' && typeof window !== 'undefined') {
        window.alert(msg);
      } else {
        Alert.alert('Install TurnWise', msg);
      }
    }
  };

  const handleDownloadApk = () => {
    const apkUrl = 'https://github.com/Shreyas1907/TurnWise/releases/tag/v1.0.0';
    if (Platform.OS === 'web' && typeof window !== 'undefined') {
      window.open(apkUrl, '_blank');
    } else {
      Linking.openURL(apkUrl);
    }
  };

  return (
    <Modal
      visible={visible}
      transparent
      animationType="fade"
      onRequestClose={onClose}
    >
      <View style={styles.overlay}>
        <View style={styles.modalBox}>
          {/* Header */}
          <View style={styles.headerRow}>
            <View style={{ flexDirection: 'row', alignItems: 'center', gap: 8 }}>
              <Text style={{ fontSize: 24 }}>📲</Text>
              <View>
                <Text style={styles.headerTitle}>GET MOBILE APP</Text>
                <Text style={styles.headerSubtitle}>Install TurnWise on your Phone</Text>
              </View>
            </View>
            <TouchableOpacity onPress={onClose} style={styles.closeBtn} activeOpacity={0.7}>
              <Text style={styles.closeBtnText}>✕</Text>
            </TouchableOpacity>
          </View>

          <ScrollView style={styles.bodyScroll} showsVerticalScrollIndicator={false}>
            {/* Hero Highlights */}
            <View style={styles.heroCard}>
              <View style={styles.heroBadgeRow}>
                <View style={styles.heroBadge}>
                  <Text style={styles.heroBadgeText}>OFFLINE READY</Text>
                </View>
                <View style={[styles.heroBadge, { backgroundColor: 'rgba(16, 185, 129, 0.2)' }]}>
                  <Text style={[styles.heroBadgeText, { color: '#10B981' }]}>ON-DEVICE A* ENGINE</Text>
                </View>
              </View>
              <Text style={styles.heroTitle}>TurnWise for Android & iOS</Text>
              <Text style={styles.heroDesc}>
                Install directly onto your mobile phone for full-screen navigation with zero network required!
              </Text>
            </View>

            {/* Direct PWA Install Button (Always available) */}
            {!installSuccess ? (
              <TouchableOpacity
                style={styles.directInstallBtn}
                onPress={handleNativeInstall}
                activeOpacity={0.85}
              >
                <Text style={{ fontSize: 22 }}>⚡</Text>
                <View style={{ flex: 1 }}>
                  <Text style={styles.directInstallTitle}>1-Tap Direct Install on Phone</Text>
                  <Text style={styles.directInstallSub}>
                    {deferredPrompt ? 'Tap to launch the native install dialog' : 'Tap for instant installation guide'}
                  </Text>
                </View>
                <Text style={{ color: '#FFFFFF', fontSize: 18, fontWeight: 'bold' }}>➔</Text>
              </TouchableOpacity>
            ) : (
              <View style={styles.successCard}>
                <Text style={{ fontSize: 20 }}>🎉</Text>
                <Text style={styles.successText}>App added to your device home screen!</Text>
              </View>
            )}

            {/* Method 1: Mobile Browser 1-Tap Install */}
            <View style={styles.guideCard}>
              <View style={styles.guideHeader}>
                <Text style={styles.guideStepNumber}>1</Text>
                <Text style={styles.guideTitle}>Install via Phone Browser (PWA)</Text>
              </View>
              <Text style={styles.guideDesc}>
                Open this website on your phone in Chrome or Safari:
              </Text>

              <View style={styles.platformSteps}>
                <View style={styles.platformRow}>
                  <Text style={styles.platformIcon}>🤖</Text>
                  <View style={{ flex: 1 }}>
                    <Text style={styles.platformName}>Android (Chrome / Edge / Samsung)</Text>
                    <Text style={styles.platformInstruction}>
                      Tap top-right menu <Text style={styles.boldText}>(⋮)</Text> ➔ Select <Text style={styles.boldText}>"Install app"</Text> or <Text style={styles.boldText}>"Add to Home screen"</Text>.
                    </Text>
                  </View>
                </View>

                <View style={styles.platformRow}>
                  <Text style={styles.platformIcon}>🍎</Text>
                  <View style={{ flex: 1 }}>
                    <Text style={styles.platformName}>iPhone / iPad (Safari)</Text>
                    <Text style={styles.platformInstruction}>
                      Tap the <Text style={styles.boldText}>Share button (⎋)</Text> ➔ Scroll down and tap <Text style={styles.boldText}>"Add to Home Screen"</Text>.
                    </Text>
                  </View>
                </View>
              </View>
            </View>

            {/* Method 2: Standalone Android APK Package */}
            <View style={styles.guideCard}>
              <View style={styles.guideHeader}>
                <Text style={styles.guideStepNumber}>2</Text>
                <Text style={styles.guideTitle}>Standalone Release & Package</Text>
              </View>
              <Text style={styles.guideDesc}>
                Open the official GitHub Release to view package downloads and details:
              </Text>

              <TouchableOpacity
                style={styles.apkDownloadBtn}
                onPress={handleDownloadApk}
                activeOpacity={0.85}
              >
                <Text style={{ fontSize: 22 }}>📦</Text>
                <View style={{ flex: 1 }}>
                  <Text style={styles.apkDownloadTitle}>Open TurnWise v1.0.0 Release</Text>
                  <Text style={styles.apkDownloadSub}>Official GitHub Release • Standalone Package</Text>
                </View>
                <Text style={styles.apkDownloadArrow}>➔</Text>
              </TouchableOpacity>
            </View>

            {/* Method 3: Scan QR code with Phone */}
            <View style={styles.guideCard}>
              <View style={styles.guideHeader}>
                <Text style={styles.guideStepNumber}>3</Text>
                <Text style={styles.guideTitle}>Scan QR Code on Phone</Text>
              </View>
              <Text style={styles.guideDesc}>
                Viewing this on a laptop? Point your phone camera at this link:
              </Text>
              <View style={styles.qrContainer}>
                <View style={styles.qrBox}>
                  <Text style={styles.qrCodeIcon}>📱</Text>
                  <Text style={styles.qrUrlText}>shreyas1907.github.io/TurnWise</Text>
                </View>
                <Text style={styles.qrHint}>Instant camera detection ➔ 1-Tap open & install</Text>
              </View>
            </View>

            {/* Offline Navigation Capabilities */}
            <View style={styles.featuresListCard}>
              <Text style={styles.featuresListTitle}>WHAT MAKES THE MOBILE APP SPECIAL?</Text>
              <View style={styles.featureItem}>
                <Text style={styles.featureCheck}>✓</Text>
                <Text style={styles.featureText}>
                  <Text style={{ fontWeight: '700', color: '#FFFFFF' }}>100% Offline Capability: </Text>
                  On-device A* corridor pathfinder calculates indoor routes in &lt; 2ms without internet.
                </Text>
              </View>
              <View style={styles.featureItem}>
                <Text style={styles.featureCheck}>✓</Text>
                <Text style={styles.featureText}>
                  <Text style={{ fontWeight: '700', color: '#FFFFFF' }}>Fullscreen Experience: </Text>
                  No browser address bar or tabs—feels like a Play Store native app.
                </Text>
              </View>
              <View style={styles.featureItem}>
                <Text style={styles.featureCheck}>✓</Text>
                <Text style={styles.featureText}>
                  <Text style={{ fontWeight: '700', color: '#FFFFFF' }}>Step-Free Accessibility: </Text>
                  Tailored wheelchair elevator guidance, tactile maps & elderly walking speed budgets.
                </Text>
              </View>
            </View>

            <View style={{ height: 20 }} />
          </ScrollView>

          {/* Footer Close */}
          <View style={styles.footerRow}>
            <TouchableOpacity style={styles.doneBtn} onPress={onClose} activeOpacity={0.85}>
              <Text style={styles.doneBtnText}>Close</Text>
            </TouchableOpacity>
          </View>
        </View>
      </View>
    </Modal>
  );
};

const styles = StyleSheet.create({
  overlay: {
    flex: 1,
    backgroundColor: 'rgba(0, 0, 0, 0.75)',
    justifyContent: 'center',
    alignItems: 'center',
    padding: 16
  },
  modalBox: {
    width: '100%',
    maxWidth: 540,
    maxHeight: '90%',
    backgroundColor: '#0F172A',
    borderRadius: Radii.lg,
    borderWidth: 1.5,
    borderColor: '#1E293B',
    overflow: 'hidden',
    ...Shadows.floating
  },
  headerRow: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    paddingHorizontal: 16,
    paddingVertical: 14,
    borderBottomWidth: 1,
    borderBottomColor: '#1E293B',
    backgroundColor: '#111827'
  },
  headerTitle: {
    fontSize: 14,
    fontWeight: '800',
    color: '#F8FAFC',
    letterSpacing: 0.6
  },
  headerSubtitle: {
    fontSize: 11,
    color: '#94A3B8',
    marginTop: 1
  },
  closeBtn: {
    width: 32,
    height: 32,
    borderRadius: 16,
    backgroundColor: '#1E293B',
    alignItems: 'center',
    justifyContent: 'center'
  },
  closeBtnText: {
    color: '#94A3B8',
    fontSize: 14,
    fontWeight: 'bold'
  },
  bodyScroll: {
    paddingHorizontal: 16,
    paddingVertical: 14
  },
  heroCard: {
    backgroundColor: '#1E293B',
    borderRadius: Radii.md,
    padding: 14,
    marginBottom: 14,
    borderWidth: 1,
    borderColor: '#334155'
  },
  heroBadgeRow: {
    flexDirection: 'row',
    gap: 8,
    marginBottom: 8
  },
  heroBadge: {
    paddingHorizontal: 8,
    paddingVertical: 3,
    borderRadius: 4,
    backgroundColor: 'rgba(56, 189, 248, 0.15)'
  },
  heroBadgeText: {
    fontSize: 9,
    fontWeight: '800',
    color: '#38BDF8',
    letterSpacing: 0.5
  },
  heroTitle: {
    fontSize: 16,
    fontWeight: '800',
    color: '#FFFFFF',
    marginBottom: 4
  },
  heroDesc: {
    fontSize: 12,
    color: '#CBD5E1',
    lineHeight: 18
  },
  directInstallBtn: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 12,
    backgroundColor: '#165B33',
    borderRadius: Radii.md,
    padding: 14,
    marginBottom: 14,
    borderWidth: 1.5,
    borderColor: '#059669',
    ...Shadows.card
  },
  directInstallTitle: {
    fontSize: 14,
    fontWeight: '800',
    color: '#FFFFFF'
  },
  directInstallSub: {
    fontSize: 11,
    color: 'rgba(255, 255, 255, 0.85)',
    marginTop: 2
  },
  successCard: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 10,
    backgroundColor: 'rgba(16, 185, 129, 0.15)',
    padding: 12,
    borderRadius: Radii.md,
    borderWidth: 1,
    borderColor: '#10B981',
    marginBottom: 14
  },
  successText: {
    color: '#10B981',
    fontSize: 13,
    fontWeight: '700'
  },
  guideCard: {
    backgroundColor: '#1E293B',
    borderRadius: Radii.md,
    padding: 14,
    marginBottom: 12,
    borderWidth: 1,
    borderColor: '#334155'
  },
  guideHeader: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
    marginBottom: 8
  },
  guideStepNumber: {
    width: 22,
    height: 22,
    borderRadius: 11,
    backgroundColor: '#2563EB',
    color: '#FFFFFF',
    fontSize: 12,
    fontWeight: '800',
    textAlign: 'center',
    lineHeight: 22
  },
  guideTitle: {
    fontSize: 13,
    fontWeight: '800',
    color: '#FFFFFF'
  },
  guideDesc: {
    fontSize: 11,
    color: '#94A3B8',
    marginBottom: 10
  },
  platformSteps: {
    gap: 10
  },
  platformRow: {
    flexDirection: 'row',
    alignItems: 'flex-start',
    gap: 10,
    backgroundColor: '#0F172A',
    padding: 10,
    borderRadius: Radii.sm,
    borderWidth: 1,
    borderColor: '#334155'
  },
  platformIcon: {
    fontSize: 18,
    marginTop: 2
  },
  platformName: {
    fontSize: 12,
    fontWeight: '700',
    color: '#38BDF8',
    marginBottom: 2
  },
  platformInstruction: {
    fontSize: 11,
    color: '#CBD5E1',
    lineHeight: 16
  },
  boldText: {
    fontWeight: '800',
    color: '#FFFFFF'
  },
  apkDownloadBtn: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 12,
    backgroundColor: '#1E242C',
    borderRadius: Radii.sm,
    padding: 12,
    borderWidth: 1.5,
    borderColor: '#3B82F6'
  },
  apkDownloadTitle: {
    fontSize: 13,
    fontWeight: '800',
    color: '#FFFFFF'
  },
  apkDownloadSub: {
    fontSize: 10,
    color: '#94A3B8',
    marginTop: 1
  },
  apkDownloadArrow: {
    fontSize: 16,
    color: '#60A5FA'
  },
  qrContainer: {
    alignItems: 'center',
    padding: 12,
    backgroundColor: '#0F172A',
    borderRadius: Radii.sm,
    borderWidth: 1,
    borderColor: '#334155'
  },
  qrBox: {
    alignItems: 'center',
    padding: 12,
    backgroundColor: '#1E293B',
    borderRadius: 8,
    marginBottom: 8,
    borderWidth: 1,
    borderColor: '#475569'
  },
  qrCodeIcon: {
    fontSize: 36,
    marginBottom: 4
  },
  qrUrlText: {
    fontSize: 12,
    fontWeight: '700',
    color: '#10B981',
    letterSpacing: 0.4
  },
  qrHint: {
    fontSize: 10,
    color: '#94A3B8'
  },
  featuresListCard: {
    backgroundColor: '#181C21',
    borderRadius: Radii.md,
    padding: 14,
    borderWidth: 1,
    borderColor: '#2D3748'
  },
  featuresListTitle: {
    fontSize: 10,
    fontWeight: '800',
    color: '#94A3B8',
    letterSpacing: 0.8,
    marginBottom: 10
  },
  featureItem: {
    flexDirection: 'row',
    alignItems: 'flex-start',
    gap: 8,
    marginBottom: 8
  },
  featureCheck: {
    color: '#10B981',
    fontSize: 12,
    fontWeight: '900',
    marginTop: 2
  },
  featureText: {
    flex: 1,
    fontSize: 11,
    color: '#94A3B8',
    lineHeight: 16
  },
  footerRow: {
    paddingHorizontal: 16,
    paddingVertical: 12,
    borderTopWidth: 1,
    borderTopColor: '#1E293B',
    backgroundColor: '#111827',
    alignItems: 'flex-end'
  },
  doneBtn: {
    paddingHorizontal: 20,
    paddingVertical: 8,
    backgroundColor: '#334155',
    borderRadius: Radii.sm
  },
  doneBtnText: {
    color: '#FFFFFF',
    fontSize: 12,
    fontWeight: '700'
  }
});
