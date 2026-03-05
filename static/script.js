// تحديث تاريخ اليوم
document.getElementById('date').valueAsDate = new Date();

// معالج تغيير المعيار
document.getElementById('standard').addEventListener('change', async function() {
    if (!this.value) {
        document.getElementById('parametersSection').style.display = 'none';
        return;
    }

    try {
        const response = await fetch(`/get_params/${this.value}`);
        const params = await response.json();
        
        const parametersContainer = document.getElementById('parametersContainer');
        parametersContainer.innerHTML = '';

        for (const [key, param] of Object.entries(params)) {
            const div = document.createElement('div');
            div.className = 'param-input-group';
            div.innerHTML = `
                <label>${param.name}</label>
                <input type="number" name="${key}" step="0.01" placeholder="القيمة">
                <span style="align-self: flex-end;">وحدة: ${param.unit}</span>
            `;
            parametersContainer.appendChild(div);
        }

        document.getElementById('parametersSection').style.display = 'block';
    } catch (error) {
        console.error('خطأ في جلب المقاييس:', error);
        alert('حدث خطأ في تحميل المقاييس');
    }
});

// معالج النموذج
document.getElementById('analysisForm').addEventListener('submit', async function(e) {
    e.preventDefault();

    const standard = document.getElementById('standard').value;
    if (!standard) {
        alert('يرجى اختيار معيار التقييم');
        return;
    }

    const measurements = {};
    const inputs = document.querySelectorAll('.param-input-group input[type="number"]');
    
    let hasValues = false;
    inputs.forEach(input => {
        if (input.value) {
            measurements[input.name] = input.value;
            hasValues = true;
        }
    });

    if (!hasValues) {
        alert('يرجى إدخال قيمة واحدة على الأقل');
        return;
    }

    const formData = {
        standard: standard,
        measurements: measurements,
        sample_name: document.getElementById('sampleName').value,
        location: document.getElementById('location').value,
        date: document.getElementById('date').value
    };

    try {
        const response = await fetch('/analyze', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(formData)
        });

        if (!response.ok) {
            throw new Error('فشل التحليل');
        }

        const results = await response.json();
        displayResults(results);
    } catch (error) {
        console.error('خطأ:', error);
        alert('حدث خطأ في التحليل: ' + error.message);
    }
});

function displayResults(data) {
    // ملخص النتائج
    const wqiColor = getWQIColor(data.overall_color);
    const summaryCard = document.getElementById('summaryCard');
    summaryCard.innerHTML = `
        <div style="text-align: center; margin-bottom: 20px;">
            <h3>اسم العينة: ${data.sample_name}</h3>
            <p>الموقع: ${data.location} | التاريخ: ${data.date}</p>
            <p>المعيار: ${data.standard_name} (${data.standard_org})</p>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 20px; align-items: center;">
            <div style="text-align: center;">
                <div class="wqi-overall ${wqiColor}">${data.wqi}</div>
                <div style="font-size: 1.5em; font-weight: bold;">${data.overall}</div>
            </div>
            <div class="summary-stats">
                <div class="stat-box">
                    <h4>✅ ناجح</h4>
                    <div class="value">${data.passed}</div>
                </div>
                <div class="stat-box">
                    <h4>⚠️ تحذير</h4>
                    <div class="value">${data.warnings}</div>
                </div>
                <div class="stat-box">
                    <h4>❌ فاشل</h4>
                    <div class="value">${data.failed}</div>
                </div>
                <div class="stat-box">
                    <h4>📊 الإجمالي</h4>
                    <div class="value">${data.total}</div>
                </div>
            </div>
        </div>
    `;

    // جدول النتائج
    const tbody = document.getElementById('resultsTableBody');
    tbody.innerHTML = '';

    data.results.forEach(result => {
        const statusClass = `status-${result.status}`;
        const statusText = getStatusText(result.status);
        const recommendation = result.recommendation ? 
            `<div class="recommendation">${result.recommendation}</div>` : 
            '<span style="color: #999;">بدون توصيات</span>';

        const row = `
            <tr>
                <td><strong>${result.name}</strong></td>
                <td>${result.value}</td>
                <td>${result.unit}</td>
                <td>${result.min}</td>
                <td>${result.max}</td>
                <td><span class="status-badge ${statusClass}">${statusText}</span></td>
                <td>${recommendation}</td>
            </tr>
        `;
        tbody.innerHTML += row;
    });

    document.getElementById('resultsSection').style.display = 'block';
    document.getElementById('resultsSection').scrollIntoView({ behavior: 'smooth' });
}

function getStatusText(status) {
    const statusMap = {
        'pass': '✅ ناجح',
        'warning': '⚠️ تحذير',
        'fail': '❌ فاشل'
    };
    return statusMap[status] || status;
}

function getWQIColor(colorClass) {
    const colorMap = {
        'excellent': 'overall-excellent',
        'good': 'overall-good',
        'acceptable': 'overall-acceptable',
        'poor': 'overall-poor'
    };
    return colorMap[colorClass] || '';
}

function printResults() {
    window.print();
}

function downloadResults() {
    alert('ميزة التنزيل (PDF) قيد التطوير');
    // سيتم إضافة هذه الميزة لاحقاً
}
