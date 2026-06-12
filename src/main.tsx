import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';

// Polyfill Promise.withResolvers (needed for latest pdfjs-dist in some environments)
if (typeof (Promise as any).withResolvers === 'undefined') {
  (Promise as any).withResolvers = function() {
    let resolve, reject;
    const promise = new Promise((res, rej) => {
      resolve = res;
      reject = rej;
    });
    return { promise, resolve, reject };
  };
}

// Polyfill Promise.try (needed for some newer libs)
if (typeof (Promise as any).try === 'undefined') {
  (Promise as any).try = function(fn: () => any) {
    return new Promise((resolve) => resolve(fn()));
  };
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
