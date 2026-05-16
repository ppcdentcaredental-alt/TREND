document.addEventListener('DOMContentLoaded', () => {
    const fileInput = document.getElementById('fileInput');
    const uploadZone = document.getElementById('upload-zone');
    const dashboard = document.getElementById('dashboard');
    const loader = id('loader');
    const shiftSelector = id('shiftSelector');
    const resetBtn = id('resetBtn');
    const printBtn = id('printBtn');
    
    let allShiftData = {}; 

    function id(name) { return document.getElementById(name); }

    fileInput.onchange = (e) => {
        const file = e.target.files[0];
        if (file) handleFileUpload(file);
    };

    async function handleFileUpload(file) {
        loader.classList.remove('hidden');
        const formData = new FormData();
        formData.append('file', file);

        try {
            const response = await fetch('/upload', {
                method: 'POST',
                body: formData
            });

            const result = await response.json();
            if (result.success) {
                allShiftData = result.data;
                initDashboard(allShiftData);
                uploadZone.classList.add('hidden');
                dashboard.classList.remove('hidden');
            } else {
                alert('Error: ' + result.error);
            }
        } catch (error) {
            console.error('Upload failed:', error);
            alert('Upload failed. Current file structure might not match.');
        } finally {
            loader.classList.add('hidden');
        }
    }

    function initDashboard(data) {
        shiftSelector.innerHTML = '';
        const shifts = Object.keys(data);
        if (shifts.length === 0) {
            alert('No data found for Sundays.');
            return;
        }
        
        shifts.forEach(shift => {
            const option = document.createElement('option');
            option.value = shift;
            option.textContent = 'Shift ' + shift;
            shiftSelector.appendChild(option);
        });

        renderTable();
    }

    shiftSelector.onchange = renderTable;

    resetBtn.onclick = () => {
        dashboard.classList.add('hidden');
        uploadZone.classList.remove('hidden');
        fileInput.value = '';
    };

    if (printBtn) {
        printBtn.onclick = () => {
            window.print();
        };
    }

    const downloadBtn = id('downloadBtn');
    if (downloadBtn) {
        downloadBtn.onclick = async () => {
            const selectedShift = shiftSelector.value;
            const data = allShiftData[selectedShift];
            
            if (!data || data.length === 0) {
                alert('No data available to download.');
                return;
            }
            
            loader.classList.remove('hidden');
            try {
                const response = await fetch('/export', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ data: data, shift: selectedShift })
                });
                
                if (response.ok) {
                    const blob = await response.blob();
                    const url = window.URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = `Trend_Report_Shift_${selectedShift}_${new Date().toLocaleDateString('en-GB').replace(/\//g, '-')}.xlsx`;
                    document.body.appendChild(a);
                    a.click();
                    window.URL.revokeObjectURL(url);
                    a.remove();
                } else {
                    const err = await response.json();
                    alert('Export failed: ' + (err.error || 'Unknown error'));
                }
            } catch (error) {
                console.error('Export failed:', error);
                alert('Export failed. Please check server logs.');
            } finally {
                loader.classList.add('hidden');
            }
        };
    }

    function renderTable() {
        const selectedShift = shiftSelector.value;
        const data = allShiftData[selectedShift] || [];
        const tableBody = id('tableBody');
        tableBody.innerHTML = '';

        if (data.length > 0) {
            // Update date headers from first department data
            const trends = data[0].trends;
            id('date1').textContent = trends[0].date;
            id('date2').textContent = trends[1].date;
            id('date3').textContent = trends[2].date;
        }

        data.forEach((d, index) => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${d.department}</td>
                <td>${d.trends[0].target}</td>
                <td>${d.trends[0].achieved}</td>
                <td>${d.trends[1].target}</td>
                <td>${d.trends[1].achieved}</td>
                <td>${d.trends[2].target}</td>
                <td>${d.trends[2].achieved}</td>
                <td><strong>${Math.round(d.avg_target)}</strong></td>
                <td><strong>${Math.round(d.avg_achieved)}</strong></td>
            `;
            tableBody.appendChild(tr);
        });
    }
});
