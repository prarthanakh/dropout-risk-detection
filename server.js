const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const bodyParser = require('body-parser');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');
require('dotenv').config();

const app = express();

// Middleware
app.use(cors());
app.use(bodyParser.json());
app.use(bodyParser.urlencoded({ extended: true }));
app.use(express.static('public'));

// File upload configuration
const upload = multer({ dest: 'uploads/' });

// MongoDB Connection
mongoose.connect(process.env.MONGODB_URI, {
    useNewUrlParser: true,
    useUnifiedTopology: true
})
.then(() => console.log('✓ MongoDB Connected Successfully'))
.catch(err => console.error('✗ MongoDB Connection Error:', err));

// ==================== SCHEMAS ====================

// School Schema
const schoolSchema = new mongoose.Schema({
    schoolName: {
        type: String,
        required: true,
        unique: true
    },
    area: {
        type: String,
        required: true
    },
    totalStudents: {
        type: Number,
        default: 0
    },
    boysDropoutRate: {
        type: Number,
        required: true
    },
    girlsDropoutRate: {
        type: Number,
        required: true
    },
    overallDropoutRate: {
        type: Number,
        required: true
    },
    mainReason: {
        type: String,
        default: 'Not specified'
    },
    createdAt: {
        type: Date,
        default: Date.now
    }
});

// Student Schema
const studentSchema = new mongoose.Schema({
    schoolId: {
        type: mongoose.Schema.Types.ObjectId,
        ref: 'School',
        required: true
    },
    schoolName: {
        type: String,
        required: true
    },
    studentName: {
        type: String,
        required: true
    },
    studentClass: {
        type: String,
        required: true
    },
    gender: {
    type: String,
    enum: ['Male', 'Female'],
    required: true
     },
    marks: {
        type: Number,
        required: true,
        min: 0,
        max: 100
    },
    attendance: {
        type: Number,
        required: true,
        min: 0,
        max: 100
    },
    feesPaid: {
        type: Number,
        required: true,
        min: 0,
        max: 100
    },
    riskLevel: {
        type: String,
        enum: ['Safe', 'Medium Risk', 'High Risk', null],
        default: null
    },
    enrollmentStatus: {
    type: String,
    enum: ['Active', 'Dropped Out'],
    default: 'Active'
},
    createdAt: {
        type: Date,
        default: Date.now
    }
});

const School = mongoose.model('School', schoolSchema);
const Student = mongoose.model('Student', studentSchema);

function normalizeExcelHeader(header) {
    return String(header || '')
        .trim()
        .toLowerCase()
        .replace(/[%()]/g, '')
        .replace(/[^a-z0-9]/g, '');
}

function getExcelValue(row, possibleColumns) {
    for (const column of possibleColumns) {
        if (row[column] !== undefined && row[column] !== null && row[column] !== '') {
            return row[column];
        }
    }

    const normalizedColumns = Object.keys(row).reduce((acc, key) => {
        acc[normalizeExcelHeader(key)] = row[key];
        return acc;
    }, {});

    for (const column of possibleColumns) {
        const value = normalizedColumns[normalizeExcelHeader(column)];
        if (value !== undefined && value !== null && value !== '') {
            return value;
        }
    }

    return undefined;
}

function parsePercentageValue(value) {
    if (value === undefined || value === null || value === '') {
        return 0;
    }

    if (typeof value === 'number') {
        return Number.isFinite(value) ? value : 0;
    }

    const normalizedValue = String(value).trim();
    const fractionMatch = normalizedValue.match(/^(\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)$/);

    if (fractionMatch) {
        const numerator = Number(fractionMatch[1]);
        const denominator = Number(fractionMatch[2]);
        return denominator ? (numerator / denominator) * 100 : 0;
    }

    const numericValue = Number(normalizedValue.replace(/,/g, '').replace('%', ''));
    return Number.isFinite(numericValue) ? numericValue : 0;
}

function clampPercentage(value) {
    return Math.min(100, Math.max(0, parsePercentageValue(value)));
}

function normalizeGenderValue(value) {
    const gender = String(value || '').trim().toLowerCase();

    if (['male', 'm', 'boy', 'boys'].includes(gender)) {
        return 'Male';
    }

    if (['female', 'f', 'girl', 'girls'].includes(gender)) {
        return 'Female';
    }

    return value ? String(value).trim() : undefined;
}

function normalizeEnrollmentStatus(value) {
    const status = String(value || '').trim().toLowerCase().replace(/[_-]+/g, ' ');

    if (
        status === 'dropped out' ||
        status === 'dropout' ||
        status === 'drop out' ||
        status === 'droppedout' ||
        status === 'dropped' ||
        status === 'left' ||
        status === 'inactive' ||
        status === 'not active'
    ) {
        return 'Dropped Out';
    }

    if (status === 'active' || status === 'enrolled' || status === 'present' || status === 'studying') {
        return 'Active';
    }

    return value ? String(value).trim() : undefined;
}

function calculateRateNumber(part, total) {
    return total > 0 ? Number(((part / total) * 100).toFixed(2)) : 0;
}

async function updateSchoolDropoutRates(schoolId) {
    const school = await School.findById(schoolId);
    if (!school) return null;

    const summary = await calculateSchoolDropoutSummary(schoolId);
    school.boysDropoutRate = summary.boysDropoutRate;
    school.girlsDropoutRate = summary.girlsDropoutRate;
    school.overallDropoutRate = summary.overallDropoutRate;
    // Keep school's totalStudents in sync with the actual number of Student records
    school.totalStudents = summary.totalStudents;
    await school.save();

    return {
        summary,
        school
    };
}

async function calculateSchoolDropoutSummary(schoolId) {
    const students = await Student.find({ schoolId });
    const totalStudents = students.length;
    const boys = students.filter(student => student.gender === 'Male');
    const girls = students.filter(student => student.gender === 'Female');
    const droppedOutStudents = students.filter(student => student.enrollmentStatus === 'Dropped Out').length;
    const droppedOutBoys = boys.filter(student => student.enrollmentStatus === 'Dropped Out').length;
    const droppedOutGirls = girls.filter(student => student.enrollmentStatus === 'Dropped Out').length;

    return {
        totalStudents,
        droppedOutStudents,
        boysDropoutRate: calculateRateNumber(droppedOutBoys, boys.length),
        girlsDropoutRate: calculateRateNumber(droppedOutGirls, girls.length),
        overallDropoutRate: calculateRateNumber(droppedOutStudents, totalStudents)
    };
}

// ==================== SCHOOL ROUTES ====================

// Get all schools
app.get('/api/schools', async (req, res) => {
    try {
        const schools = await School.find().sort({ schoolName: 1 });
        res.json(schools);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Get single school by ID
app.get('/api/schools/:id', async (req, res) => {
    try {
        const school = await School.findById(req.params.id);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }
        res.json(school);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Add new school
app.post('/api/schools', async (req, res) => {
    const school = new School({
        schoolName: req.body.schoolName,
        area: req.body.area,
        totalStudents: req.body.totalStudents || 0,
        boysDropoutRate: req.body.boysDropoutRate,
        girlsDropoutRate: req.body.girlsDropoutRate,
        overallDropoutRate: req.body.overallDropoutRate,
        mainReason: req.body.mainReason || 'Not specified'
    });

    try {
        const newSchool = await school.save();
        res.status(201).json(newSchool);
    } catch (error) {
        res.status(400).json({ message: error.message });
    }
});

// Get school statistics
app.get('/api/schools/stats', async (req, res) => {
    try {
        const schools = await School.find();
        
        const totalSchools = schools.length;
        const totalStudents = schools.reduce((sum, school) => sum + school.totalStudents, 0);
        const avgDropout = schools.length > 0 
            ? (schools.reduce((sum, school) => sum + school.overallDropoutRate, 0) / schools.length).toFixed(1)
            : 0;
        const highRiskSchools = schools.filter(school => school.overallDropoutRate > 15).length;

        res.json({
            totalSchools,
            totalStudents,
            avgDropout,
            highRiskSchools
        });
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Update school
app.put('/api/schools/:id', async (req, res) => {
    try {
        const school = await School.findById(req.params.id);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        school.schoolName = req.body.schoolName || school.schoolName;
        school.area = req.body.area || school.area;
        school.totalStudents = req.body.totalStudents !== undefined ? req.body.totalStudents : school.totalStudents;
        school.boysDropoutRate = req.body.boysDropoutRate !== undefined ? req.body.boysDropoutRate : school.boysDropoutRate;
        school.girlsDropoutRate = req.body.girlsDropoutRate !== undefined ? req.body.girlsDropoutRate : school.girlsDropoutRate;
        school.overallDropoutRate = req.body.overallDropoutRate !== undefined ? req.body.overallDropoutRate : school.overallDropoutRate;
        school.mainReason = req.body.mainReason || school.mainReason;

        const updatedSchool = await school.save();
        res.json(updatedSchool);
    } catch (error) {
        res.status(400).json({ message: error.message });
    }
});

// Delete school
app.delete('/api/schools/:id', async (req, res) => {
    try {
        const school = await School.findById(req.params.id);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        // Also delete all students associated with this school
        await Student.deleteMany({ schoolId: req.params.id });
        await school.deleteOne();
        
        res.json({ message: 'School and associated students deleted successfully' });
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// ==================== STUDENT ROUTES ====================

// Get all students for a specific school
app.get('/api/students/school/:schoolId', async (req, res) => {
    try {
        const students = await Student.find({ schoolId: req.params.schoolId }).sort({ createdAt: -1 });
        res.json(students);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Get all students
app.get('/api/students', async (req, res) => {
    try {
        const students = await Student.find().sort({ createdAt: -1 });
        res.json(students);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Add new student
app.post('/api/students', async (req, res) => {
    try {
        const school = await School.findById(req.body.schoolId);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        const student = new Student({
            schoolId: req.body.schoolId,
            schoolName: school.schoolName,
            studentName: req.body.studentName,
            gender: normalizeGenderValue(req.body.gender),
            studentClass: req.body.studentClass,
            marks: req.body.marks,
            attendance: req.body.attendance,
            feesPaid: req.body.feesPaid,
            enrollmentStatus: normalizeEnrollmentStatus(req.body.enrollmentStatus) || 'Active'
        });

        const newStudent = await student.save();
        await updateSchoolDropoutRates(req.body.schoolId);

        res.status(201).json(newStudent);
    } catch (error) {
        res.status(400).json({ message: error.message });
    }
});

// Import students from Excel
app.post('/api/students/import/:schoolId', upload.single('file'), async (req, res) => {
    try {
        const school = await School.findById(req.params.schoolId);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        if (!req.file) {
            return res.status(400).json({ message: 'No file uploaded' });
        }

        // Read the Excel file
        const workbook = xlsx.readFile(req.file.path);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const data = xlsx.utils.sheet_to_json(worksheet);

        const students = [];
        
        for (let row of data) {
            // Map common column name variations
            const studentName = getExcelValue(row, ['Student Name', 'Name', 'StudentName', 'student_name']);
            const studentClass = getExcelValue(row, ['Class', 'Grade', 'StudentClass', 'class']);
            const gender = normalizeGenderValue(getExcelValue(row, ['Gender', 'gender', 'Sex', 'sex']));
            const marks = getExcelValue(row, ['Marks', 'Marks (%)', 'Mark %', 'Marks Percent', 'Marks Percentage', 'marks', 'Score', 'Score (%)']);
            const attendance = getExcelValue(row, ['Attendance', 'Attendance (%)', 'Attendance %', 'Attendance Percent', 'Attendance Percentage', 'attendance', 'Attandance', 'Attandance (%)', 'Attandance %']);
            const feesPaid = getExcelValue(row, ['Fees Paid', 'Fee Paid', 'Fees Paid (%)', 'Fees Paid %', 'Fee Paid (%)', 'Fee Paid %', 'Fees', 'Fees (%)', 'Fees Percent', 'Fees Percentage', 'FeesPaid', 'fees_paid']);
            const enrollmentStatus = normalizeEnrollmentStatus(
                getExcelValue(row, ['Enrollment Status', 'EnrollmentStatus', 'enrollment_status', 'Status', 'status'])
            );
            if (studentName) {
                const student = new Student({
                    schoolId: req.params.schoolId,
                    schoolName: school.schoolName,
                    studentName,
                    gender,
                    enrollmentStatus: enrollmentStatus || 'Active',
                    studentClass: studentClass ? String(studentClass) : 'Not specified',
                    marks: clampPercentage(marks),
                    attendance: clampPercentage(attendance),
                    feesPaid: clampPercentage(feesPaid)
                });

                students.push(student);
            }
        }

        if (students.length === 0) {
            // Clean up uploaded file
            fs.unlinkSync(req.file.path);
            return res.status(400).json({ 
                message: 'No valid student data found in the file. Please ensure columns are named: Student Name, Class, Marks, Attendance, Fees Paid' 
            });
        }

        const savedStudents = await Student.insertMany(students);
        
        const rateUpdate = await updateSchoolDropoutRates(req.params.schoolId);

        // Clean up uploaded file
        fs.unlinkSync(req.file.path);

        res.status(201).json({ 
            message: `Successfully imported ${savedStudents.length} students`,
            students: savedStudents,
            school: rateUpdate ? rateUpdate.school : null,
            dropoutSummary: rateUpdate ? rateUpdate.summary : null
        });
    } catch (error) {
        // Clean up uploaded file if it exists
        if (req.file && fs.existsSync(req.file.path)) {
            fs.unlinkSync(req.file.path);
        }
        res.status(400).json({ message: error.message });
    }
});
// app.get('/api/dropout-rate/:schoolId', async (req, res) => {
//     try {

//         const totalStudents = await Student.countDocuments({
//             schoolId: req.params.schoolId
//         });

//         const droppedOutStudents = await Student.countDocuments({
//             schoolId: req.params.schoolId,
//             enrollmentStatus: 'Dropped Out'
//         });

//         const dropoutRate =
//             totalStudents > 0
//                 ? ((droppedOutStudents / totalStudents) * 100).toFixed(2)
//                 : 0;

//         res.json({
//             totalStudents,
//             droppedOutStudents,
//             dropoutRate
//         });

//     } catch (error) {
//         res.status(500).json({
//             message: error.message
//         });
//     }
// });
// Calculate risk for all students of a school
app.post('/api/students/analyze-risk/:schoolId', async (req, res) => {
    try {
        const students = await Student.find({ schoolId: req.params.schoolId });
        
        for (let student of students) {
            // Simple if-else logic for risk assessment
            let riskLevel = '';
            
            // High Risk: Any of the criteria falls in high risk category
            if (student.marks < 40 || student.attendance < 60 || student.feesPaid < 50) {
                riskLevel = 'High Risk';
            }
            // Medium Risk: Any of the criteria falls in medium risk category
            else if (student.marks < 60 || student.attendance < 75 || student.feesPaid < 80) {
                riskLevel = 'Medium Risk';
            }
            // Low Risk: All criteria are in safe zone
            else {
                riskLevel = 'Safe';
            }
            
            student.riskLevel = riskLevel;
            await student.save();
        }

        const updatedStudents = await Student.find({ schoolId: req.params.schoolId }).sort({ createdAt: -1 });
        res.json(updatedStudents);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});
app.get('/api/dropout-rate/:schoolId', async (req, res) => {
    try {
        const school = await School.findById(req.params.schoolId);
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        const summary = await calculateSchoolDropoutSummary(req.params.schoolId);
        res.json(summary);

    } catch (error) {
        res.status(500).json({
            message: error.message
        });
    }
});

// Export students data as Excel
app.get('/api/students/export/:schoolId', async (req, res) => {
    try {
        const students = await Student.find({ schoolId: req.params.schoolId }).sort({ studentName: 1 });
        const school = await School.findById(req.params.schoolId);
        
        if (!school) {
            return res.status(404).json({ message: 'School not found' });
        }

        // Prepare data for Excel
        const data = students.map(student => ({
            'Student Name': student.studentName,
            'Class': student.studentClass,
            'Gender': student.gender,
            'Marks (%)': student.marks,
            'Attendance (%)': student.attendance,
            'Fees Paid (%)': student.feesPaid,
            'Enrollment Status': student.enrollmentStatus,
            'Risk Level': student.riskLevel || 'Not Analyzed'
        }));

        // Create workbook and worksheet
        const workbook = xlsx.utils.book_new();
        const worksheet = xlsx.utils.json_to_sheet(data);

        // Set column widths
        worksheet['!cols'] = [
            { wch: 25 }, // Student Name
            { wch: 15 }, // Class
            { wch: 10 }, // Gender
            { wch: 12 }, // Marks
            { wch: 15 }, // Attendance
            { wch: 15 }, // Fees Paid
            { wch: 20 }, // Enrollment Status
            { wch: 15 }  // Risk Level
        ];

        xlsx.utils.book_append_sheet(workbook, worksheet, 'Student Risk Analysis');

        // Generate buffer
        const buffer = xlsx.write(workbook, { type: 'buffer', bookType: 'xlsx' });

        // Set headers for download
        res.setHeader('Content-Disposition', `attachment; filename="${school.schoolName.replace(/[^a-z0-9]/gi, '_')}_Student_Risk_Analysis.xlsx"`);
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        
        res.send(buffer);
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Update student
app.put('/api/students/:id', async (req, res) => {
    try {
        const student = await Student.findById(req.params.id);
        if (!student) {
            return res.status(404).json({ message: 'Student not found' });
        }

        student.studentName = req.body.studentName || student.studentName;
        student.studentClass = req.body.studentClass || student.studentClass;
        student.gender = normalizeGenderValue(req.body.gender) || student.gender;
        student.marks = req.body.marks !== undefined ? req.body.marks : student.marks;
        student.attendance = req.body.attendance !== undefined ? req.body.attendance : student.attendance;
        student.feesPaid = req.body.feesPaid !== undefined ? req.body.feesPaid : student.feesPaid;
        student.enrollmentStatus = normalizeEnrollmentStatus(req.body.enrollmentStatus) || student.enrollmentStatus;

        const updatedStudent = await student.save();
        await updateSchoolDropoutRates(student.schoolId);
        res.json(updatedStudent);
    } catch (error) {
        res.status(400).json({ message: error.message });
    }
});

// Delete student
app.delete('/api/students/:id', async (req, res) => {
    try {
        const student = await Student.findById(req.params.id);
        if (!student) {
            return res.status(404).json({ message: 'Student not found' });
        }

        const schoolId = student.schoolId;
        await student.deleteOne();
        await updateSchoolDropoutRates(schoolId);

        res.json({ message: 'Student deleted successfully' });
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Delete all students for a school
app.delete('/api/students/school/:schoolId', async (req, res) => {
    try {
        await Student.deleteMany({ schoolId: req.params.schoolId });
        await updateSchoolDropoutRates(req.params.schoolId);

        res.json({ message: 'All students deleted successfully' });
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// ==================== INITIALIZATION ROUTE ====================

// Initialize database with real data from PDF
app.get('/api/initialize', async (req, res) => {
    try {
        // Clear existing data
        await School.deleteMany({});
        await Student.deleteMany({});

        // Real schools data from PDF
        const schoolsData = [
            { name: 'Govt High School, Yelahanka', area: 'Yelahanka', boys: 11.8, girls: 9.6, reason: 'Financial constraints' },
            { name: 'Govt High School, Hebbal', area: 'Hebbal', boys: 13.2, girls: 10.7, reason: 'Child labor & poverty' },
            { name: 'Govt High School, KR Puram', area: 'KR Puram', boys: 15.4, girls: 12.9, reason: 'Financial constraints' },
            { name: 'Govt High School, Whitefield', area: 'Whitefield', boys: 10.9, girls: 8.5, reason: 'Migration to other areas' },
            { name: 'Govt High School, Electronic City', area: 'Electronic City', boys: 12.7, girls: 10.2, reason: 'Academic difficulties' },
            { name: 'Govt High School, Rajajinagar', area: 'Rajajinagar', boys: 9.8, girls: 7.9, reason: 'Lack of parental support' },
            { name: 'Govt High School, Malleshwaram', area: 'Malleshwaram', boys: 8.9, girls: 6.8, reason: 'Transfer to private schools' },
            { name: 'Govt High School, Jayanagar', area: 'Jayanagar', boys: 10.1, girls: 8.1, reason: 'Migration to other cities' },
            { name: 'Govt High School, Banashankari', area: 'Banashankari', boys: 11.6, girls: 9.3, reason: 'Financial constraints' },
            { name: 'Govt High School, Basavanagudi', area: 'Basavanagudi', boys: 9.5, girls: 7.4, reason: 'Health issues' },
            { name: 'Govt High School, Indiranagar', area: 'Indiranagar', boys: 10.8, girls: 8.6, reason: 'Family relocation' },
            { name: 'Govt High School, Mahadevapura', area: 'Mahadevapura', boys: 14.9, girls: 12.1, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Marathahalli', area: 'Marathahalli', boys: 15.7, girls: 13.4, reason: 'Financial constraints' },
            { name: 'Govt High School, Bellandur', area: 'Bellandur', boys: 16.2, girls: 13.9, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Sarjapur Road', area: 'Sarjapur Road', boys: 17.4, girls: 14.8, reason: 'Child labor & poverty' },
            { name: 'Govt High School, HSR Layout', area: 'HSR Layout', boys: 11.3, girls: 9.1, reason: 'Academic difficulties' },
            { name: 'Govt High School, BTM Layout', area: 'BTM Layout', boys: 10.7, girls: 8.7, reason: 'Academic difficulties' },
            { name: 'Govt High School, Koramangala', area: 'Koramangala', boys: 9.9, girls: 7.8, reason: 'Transfer to private schools' },
            { name: 'Govt High School, Vijayanagar', area: 'Vijayanagar', boys: 12.1, girls: 9.8, reason: 'Financial constraints' },
            { name: 'Govt High School, Nagarbhavi', area: 'Nagarbhavi', boys: 13.6, girls: 11.0, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Kengeri', area: 'Kengeri', boys: 16.8, girls: 14.1, reason: 'Child labor & poverty' },
            { name: 'Govt High School, RR Nagar', area: 'RR Nagar', boys: 11.4, girls: 9.0, reason: 'Financial constraints' },
            { name: 'Govt High School, Peenya', area: 'Peenya', boys: 18.3, girls: 15.5, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Dasarahalli', area: 'Dasarahalli', boys: 17.1, girls: 14.3, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Yeshwanthpur', area: 'Yeshwanthpur', boys: 12.5, girls: 10.4, reason: 'Financial constraints' },
            { name: 'Govt High School, Shivajinagar', area: 'Shivajinagar', boys: 19.2, girls: 16.7, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Frazer Town', area: 'Frazer Town', boys: 13.8, girls: 11.5, reason: 'Financial constraints' },
            { name: 'Govt High School, Ulsoor', area: 'Ulsoor', boys: 10.4, girls: 8.2, reason: 'Migration to other areas' },
            { name: 'Govt High School, CV Raman Nagar', area: 'CV Raman Nagar', boys: 11.1, girls: 8.9, reason: 'Academic difficulties' },
            { name: 'Govt High School, Bommanahalli', area: 'Bommanahalli', boys: 15.9, girls: 13.1, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Begur', area: 'Begur', boys: 16.5, girls: 13.7, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Anekal', area: 'Anekal', boys: 20.1, girls: 17.4, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Devanahalli', area: 'Devanahalli', boys: 18.6, girls: 15.9, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Nelamangala', area: 'Nelamangala', boys: 17.3, girls: 14.6, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Hoskote', area: 'Hoskote', boys: 16.7, girls: 13.8, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Magadi Road', area: 'Magadi Road', boys: 14.2, girls: 11.7, reason: 'Financial constraints' },
            { name: 'Govt High School, Chikkabanavara', area: 'Chikkabanavara', boys: 15.1, girls: 12.4, reason: 'Child labor & poverty' },
            { name: 'Govt High School, Attibele', area: 'Attibele', boys: 19.4, girls: 16.8, reason: 'Child labor & poverty' },
            { name: 'Govt High School, JP Nagar', area: 'JP Nagar', boys: 10.3, girls: 8.0, reason: 'Migration to other areas' },
            { name: 'Govt High School, Padmanabhanagar', area: 'Padmanabhanagar', boys: 9.6, girls: 7.3, reason: 'Transfer to private schools' }
        ];

        const schools = schoolsData.map(school => ({
            schoolName: school.name,
            area: school.area,
            totalStudents: Math.floor(Math.random() * 400) + 400, // Random students between 400-800
            boysDropoutRate: school.boys,
            girlsDropoutRate: school.girls,
            overallDropoutRate: parseFloat(((school.boys + school.girls) / 2).toFixed(1)),
            mainReason: school.reason
        }));

        await School.insertMany(schools);
//         const insertedSchools = await School.find();

// for (let school of insertedSchools) {

//     let dummyStudents = [];

//     for (let i = 1; i <= 100; i++) {

//         let marks = Math.floor(Math.random() * 100);
//         let attendance = Math.floor(Math.random() * 100);
//         let feesPaid = Math.floor(Math.random() * 100);

//         let riskLevel = 'Safe';

//         if (marks < 40 || attendance < 60 || feesPaid < 50) {
//             riskLevel = 'High Risk';
//         }
//         else if (marks < 60 || attendance < 75 || feesPaid < 80) {
//             riskLevel = 'Medium Risk';
//         }

//         let enrollmentStatus =
//             Math.random() < 0.1
//                 ? 'Dropped Out'
//                 : 'Active';

//         dummyStudents.push({
//             schoolId: school._id,
//             schoolName: school.schoolName,
//             studentName: `Student ${i}`,
//             studentClass: '10',
//             marks,
//             attendance,
//             feesPaid,
//             riskLevel,
//             enrollmentStatus
//         });
//     }

//     await Student.insertMany(dummyStudents);
// }

        res.json({ 
            message: 'Database initialized with 40 schools from PDF data successfully',
            schoolsCount: schools.length 
        });
    } catch (error) {
        res.status(500).json({ message: error.message });
    }
});

// Root route
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'index.html'));
});

// Start server
const PORT = process.env.PORT || 5000;
app.listen(PORT, () => {
    console.log('╔════════════════════════════════════════════════════════╗');
    console.log('║   Bangalore Dropout Analysis System - Server Running  ║');
    console.log('╠════════════════════════════════════════════════════════╣');
    console.log(`║   🌐 Server URL: http://localhost:${PORT}                 ║`);
    console.log(`║   📊 API Endpoint: http://localhost:${PORT}/api            ║`);
    console.log('║   💾 Database: MongoDB Connected                       ║');
    console.log('╚════════════════════════════════════════════════════════╝');
    console.log('\n📝 Initialize database with sample data:');
    console.log(`   POST http://localhost:${PORT}/api/initialize\n`);
});
