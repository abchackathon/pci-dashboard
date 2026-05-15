// Sample, non-sensitive dataset for GitHub Pages demos.
// For real data, generate `dashboard-data.js` using scripts/Build-ComplianceData.ps1 (kept out of git by default).

(function () {
    window.COMPLIANCE_DATA = {
        source: {
            fileCount: 1,
            firstDate: '2026-05-14',
            lastDate: '2026-05-14',
            latestFile: 'SAMPLE_DATA_ONLY.csv'
        },
        dates: ['2026-05-14'],
        latestMids: [
            {
                delegate: 'DELEGATE-ALPHA',
                mid: '100000001',
                accountName: 'Alpha Restaurant Group',
                tradingAsName: 'Alpha Grill',
                programStatus: 'OPEN',
                overallCompliance: true,
                validationStatus: 'VALIDATED',
                saqComplianceStatus: 'COMPLIANT',
                scanRequired: false,
                scanComplianceStatus: 'COMPLIANT',
                pciContactName: 'Sample Contact',
                emailAddress: 'sample@example.com',
                contact: 'Sample Contact'
            },
            {
                delegate: 'DELEGATE-ALPHA',
                mid: '100000002',
                accountName: 'Alpha Restaurant Group',
                tradingAsName: 'Alpha Cafe',
                programStatus: 'OPEN',
                overallCompliance: false,
                validationStatus: 'VALIDATIONEXPIRED',
                saqComplianceStatus: 'COMPLIANT',
                scanRequired: true,
                scanComplianceStatus: 'NOT_COMPLIANT',
                pciContactName: 'Sample Contact',
                emailAddress: 'sample@example.com',
                contact: 'Sample Contact'
            },
            {
                delegate: 'DELEGATE-BRAVO',
                mid: '200000001',
                accountName: 'Bravo Stores Inc',
                tradingAsName: 'Bravo Market',
                programStatus: 'OPEN',
                overallCompliance: false,
                validationStatus: 'NEVERVALIDATED',
                saqComplianceStatus: 'NOTCOMPLIANT',
                scanRequired: false,
                scanComplianceStatus: 'COMPLIANT',
                pciContactName: '',
                emailAddress: 'bravo@example.com',
                contact: 'bravo@example.com'
            }
        ],
        delegateHistory: {
            current: {
                'DELEGATE-ALPHA': [[0, 2, 1]],
                'DELEGATE-BRAVO': [[0, 1, 0]]
            },
            all: {
                'DELEGATE-ALPHA': [[0, 2, 1]],
                'DELEGATE-BRAVO': [[0, 1, 0]]
            }
        }
    };
})();

