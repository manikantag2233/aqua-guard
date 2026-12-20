import React, { useRef, useState } from 'react';
import {
  StyleSheet,
  SafeAreaView,
  StatusBar,
  Platform,
  View,
  Text,
  TouchableOpacity,
} from 'react-native';
import { WebView } from 'react-native-webview';
import dashboardHtml from './dashboardHtml';

function getWebSimulatorUrl() {
  if (typeof window !== 'undefined') {
    const webHost = window.location.hostname || 'localhost';
    return `http://${webHost}:8000/?demo=true`;
  }
  return 'http://localhost:8000/?demo=true';
}

const DEMO_INIT_JS = `
  try {
    sessionStorage.setItem('aqua_guard_logged_in', 'true');
  } catch (e) {}
  true;
`;

export default function App() {
  const webViewRef = useRef(null);
  const [errorMessage, setErrorMessage] = useState(null);

  if (Platform.OS === 'web') {
    return (
      <iframe
        src={getWebSimulatorUrl()}
        title="Aqua Guard Simulator"
        style={{
          width: '100vw',
          height: '100vh',
          border: 'none',
          display: 'block',
          backgroundColor: '#0b1218',
        }}
      />
    );
  }

  return (
    <SafeAreaView style={styles.container}>
      <StatusBar barStyle="light-content" backgroundColor="#0b1218" />
      {errorMessage ? (
        <View style={styles.errorBox}>
          <Text style={styles.errorTitle}>Failed to load Aqua Guard Simulator</Text>
          <Text style={styles.errorDetail}>{errorMessage}</Text>
          <TouchableOpacity
            style={styles.retryBtn}
            onPress={() => {
              setErrorMessage(null);
              webViewRef.current?.reload();
            }}
          >
            <Text style={styles.retryText}>Retry</Text>
          </TouchableOpacity>
        </View>
      ) : (
        <WebView
          ref={webViewRef}
          source={{ html: dashboardHtml, baseUrl: 'https://localhost/?demo=true' }}
          style={styles.webview}
          originWhitelist={['*']}
          mixedContentMode="always"
          javaScriptEnabled={true}
          domStorageEnabled={true}
          allowsInlineMediaPlayback={true}
          mediaPlaybackRequiresUserAction={false}
          injectedJavaScriptBeforeContentLoaded={DEMO_INIT_JS}
          startInLoadingState={true}
          onError={(syntheticEvent) => {
            const { description } = syntheticEvent.nativeEvent;
            setErrorMessage(description || 'WebView error');
          }}
          onHttpError={(syntheticEvent) => {
            const { statusCode } = syntheticEvent.nativeEvent;
            setErrorMessage(`HTTP status ${statusCode}`);
          }}
        />
      )}
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    backgroundColor: '#0b1218',
  },
  webview: {
    flex: 1,
    backgroundColor: '#0b1218',
  },
  errorBox: {
    flex: 1,
    justifyContent: 'center',
    alignItems: 'center',
    padding: 24,
  },
  errorTitle: {
    color: '#4fc3f7',
    fontSize: 18,
    fontWeight: '700',
    marginBottom: 8,
    textAlign: 'center',
  },
  errorDetail: {
    color: '#ef5350',
    fontSize: 12,
    marginBottom: 20,
    textAlign: 'center',
  },
  retryBtn: {
    backgroundColor: '#4fc3f7',
    paddingHorizontal: 20,
    paddingVertical: 10,
    borderRadius: 10,
  },
  retryText: {
    color: '#0b1218',
    fontWeight: '700',
    fontSize: 14,
  },
});
