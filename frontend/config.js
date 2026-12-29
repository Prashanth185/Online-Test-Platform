// API Configuration
// Replace this with your actual Render backend URL
const API_BASE_URL = 'https://online-test-platform-backend.onrender.com';

// API endpoints
const API_ENDPOINTS = {
    testSettings: `${API_BASE_URL}/api/test-settings`,
    questions: `${API_BASE_URL}/api/questions`,
    submit: `${API_BASE_URL}/api/submit`,
    results: `${API_BASE_URL}/api/results`,
    upload: `${API_BASE_URL}/api/upload`,
    accessWindow: `${API_BASE_URL}/api/access-window`
};

// Export for use in other files
if (typeof module !== 'undefined' && module.exports) {
    module.exports = { API_BASE_URL, API_ENDPOINTS };
}
