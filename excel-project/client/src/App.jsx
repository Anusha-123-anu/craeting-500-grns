import React, { useState, useCallback } from 'react';

const App = () => {
	const [selectedFile, setSelectedFile] = useState(null);
	const [loading, setLoading] = useState(false);
	const [results, setResults] = useState([]);
	const [overallMessage, setOverallMessage] = useState('');
	const [errorMessage, setErrorMessage] = useState('');

	// Default to port 5001 which matches server/.env in this workspace.
	const SERVER_URL = 'http://localhost:5001/api/upload';

	const handleFileChange = (event) => {
		const file = event.target.files[0];
		if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
			setSelectedFile(file);
			setErrorMessage('');
		} else {
			setSelectedFile(null);
			setErrorMessage('Please select a valid .xlsx Excel file.');
		}
		setResults([]);
		setOverallMessage('');
	};

	const handleUpload = useCallback(async () => {
		if (!selectedFile) {
			setErrorMessage('Please select an Excel file to upload.');
			return;
		}

		setLoading(true);
		setErrorMessage('');
		setResults([]);
		setOverallMessage('Uploading and processing...');

		const formData = new FormData();
		formData.append('excelFile', selectedFile);

		try {
			const response = await fetch(SERVER_URL, {
				method: 'POST',
				body: formData,
			});

			const data = await response.json();

			if (!response.ok) {
				throw new Error(data.error || 'Server error occurred during processing.');
			}

			setOverallMessage(data.message);
			setResults(data.results || []);

		} catch (error) {
			console.error('Upload Failed:', error);
			setErrorMessage(`Upload failed: ${error.message}. Is the Node server running on port 5001?`);
			setOverallMessage('');
			setResults([]);
		} finally {
			setLoading(false);
			setSelectedFile(null);
			const el = document.getElementById('file-upload');
			if (el) el.value = '';
		}
	}, [selectedFile]);

	return (
		<div style={{ padding: 24, fontFamily: 'Arial, sans-serif' }}>
			<h1>SAP Bulk Material Document Creator (GRN)</h1>
			<p>Upload an Excel file (.xlsx) containing GRN details for bulk processing.</p>

			<div style={{ marginTop: 16, marginBottom: 16 }}>
				<input
					id="file-upload"
					type="file"
					accept=".xlsx"
					onChange={handleFileChange}
					disabled={loading}
				/>
				<button
					onClick={handleUpload}
					disabled={!selectedFile || loading}
					style={{ marginLeft: 12 }}
				>
					{loading ? 'Processing...' : 'Upload & Create Documents'}
				</button>
			</div>

			{errorMessage && <div style={{ color: 'red', marginBottom: 8 }}>{errorMessage}</div>}
			{overallMessage && !errorMessage && <div style={{ color: 'blue', marginBottom: 8 }}>{overallMessage}</div>}

			{results.length > 0 && (
				<div style={{ marginTop: 12 }}>
					<h2>Processing Results ({results.length} rows)</h2>
					<table border="1" cellPadding="6" cellSpacing="0" style={{ borderCollapse: 'collapse' }}>
						<thead>
							<tr>
								<th>Ref PO</th>
								<th>Status</th>
								<th>Material Document</th>
								<th>Message / Error</th>
							</tr>
						</thead>
						<tbody>
							{results.map((result, index) => (
								<tr key={index} style={{ background: result.status === 'Error' ? '#FFF5F5' : undefined }}>
									<td>{result.reference}</td>
									<td>{result.status}</td>
									<td>{result.documentNumber || 'N/A'}</td>
									<td style={{ maxWidth: 400, overflow: 'hidden', textOverflow: 'ellipsis' }}>{result.message}</td>
								</tr>
							))}
						</tbody>
					</table>
				</div>
			)}
		</div>
	);
};

export default App;
