import { useState, useRef, useEffect } from 'react'
import { getAllStudents, addNewStudent, deleteStudent, updateStudentData, clearAllStudents, type Student, bulkAddStudents } from './api/index.ts';
import Spinner from './components/Spinner.tsx';
import * as XLSX from 'xlsx'
import './App.css'
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faFile, faPenToSquare, faTrashCan } from '@fortawesome/free-regular-svg-icons';

//create functions to check for clean valid data (name, reg number, and serial number)
  const cleanValue = (val: string | null | undefined): string => {
  if (val === null || val === undefined) return ''
  const str = val.toString().trim()
  // Handle scientific notation e.g. 2.0251499644E10
  if (/^\d+\.?\d*[eE]\+?\d+$/.test(str)) {
    return Math.round(parseFloat(str)).toString()
  }
  return str
}

const cleanSerial = (val: string | null | undefined): string | null => {
  if (val === null || val === undefined) return null
  const str = val.toString().trim()
  // Handle float serials e.g. 1.0, 2.0
  if (/^\d+\.0+$/.test(str)) {
    return Math.floor(parseFloat(str)).toString()
  }
  return str
}

const isValidSerial = (serial: string) => {
  if (!serial || serial.toString().trim() === '') return true // absent is fine
  return /^\d+$/.test(serial.toString().trim())
}

const isValidRegNumber = (reg: string) => {
  if (!reg || reg.toString().trim() === '' || reg === '-') return false
  const val = reg.toString().trim()
  const futoPattern = /^\d{10,12}$/
  const otherUniPattern = /^(?:PG\/)?[A-Z0-9]{2,4}[\/\-\.]?[A-Z0-9]{2,4}[\/\-\.]?[A-Z0-9]{2,4}[\/\-\.]?\d{3,6}$/i
  return futoPattern.test(val) || otherUniPattern.test(val)
}

  //get name column title combinations
    const nameKeywords: string[] = ['name', 'names', 'fullname', 'studentname',
    'candidatesname', 'candidatename']

    //get reg number column title combination
  const regKeywords: string[] = ['regno', 'regnumber', 'matric', 'matricnumber',
    'registrationnumber', 'registrationno']

    const serialKeyword: string[] = ['sn', 'sno', 'serial', 'serialnumber', 'no', 'number']

  const findHeaderRow = (rows: string[][], getColumns: (row: string[]) => string[]) => {
    //loop through first 15 row to find valid header row
    for (let i = 0; i < Math.min(15, rows.length); i++) {
      //loop through
      const cols = getColumns(rows[i])
      //const cols = rows[i]

      //normalize extracted column title using regex to get possible name from keyword list
      const normalized = cols.map((c: string) => c?.toString().toLowerCase().replace(/[^a-z]/g, '').trim())

      //check if core column titles exists (name and reg number)
      const hasName = normalized.some((h: string) => nameKeywords.includes(h))
      const hasRegNumber = normalized.some((h: string) => regKeywords.includes(h))

      if (hasName && hasRegNumber) return i
    }
    return -1
  }

  const extractStudents = (rows: string[][], getColumns: (row: string[]) => string[]) => {
    //find the valid header row
    const headerRowIndex = findHeaderRow(rows, getColumns)

    //check if the file actually contains a valid header row
    if (headerRowIndex === -1) return null

    //normalize extracted column using regex
    const headerColumns = getColumns(rows[headerRowIndex]).map((c: string) => c?.toString().toLowerCase().replace(/[^a-z]/g, '').trim())


    //find the exact index for name, reg number, and serial number header in the header columns array
    const nameIndex = headerColumns.findIndex((h: string) => nameKeywords.includes(h))
    const regNumberIndex = headerColumns.findIndex((h: string) => regKeywords.includes(h))
    const serialIndex = headerColumns.findIndex((h: string) => serialKeyword.includes(h))

    //slice out the main data after the valid header row
    const dataRow = rows.slice(headerRowIndex  + 1)
    const valid = []
    const incomplete = []

    for (let i = 0; i < dataRow.length; i++) {
      const columns = getColumns(dataRow[i])
      const name = cleanValue(columns[nameIndex])
      const regNumber = cleanValue(columns[regNumberIndex])
      const serialNumber = serialIndex !== -1 ? cleanSerial(columns[serialIndex]) : null

      //skip column entirely if name is empty or invalid
      if (!name) continue

      //check for actual validity of serial number and reg number
      const regNumberValid = isValidRegNumber(regNumber)
      const serialNumberValid = isValidSerial(serialNumber)

      //create object for each students and assign their various values per loop
      const student: Student = {
        id: crypto.randomUUID(),
        serial_number: serialNumberValid ? serialNumber : '',
        name: name,
        reg_number: regNumberValid ? regNumber : '',
        _issues: [
          ...(!regNumberValid ? ['missing or invalid reg number'] : []),
          ...(!serialNumberValid ? ['missing or invalid serial number'] : [])
        ]
      }

      //push student to incomplete array if has missing data or to valid array if clean
      if (!regNumberValid || !serialNumberValid) {
        incomplete.push(student)
      } else {
        valid.push(student)
      }
    }

    //return result
    return {valid, incomplete}
  }

function App() {
  const [addWindowOpen, setAddWindowOpen] = useState(false)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const [students, setStudents] = useState<Student[]>(() => getAllStudents())
  const [sn, setSn] = useState('')
  const [name, setName] = useState('')
  const [regNumber, setRegNumber] = useState('')
  const [editingStudentId, setEditingStudentId] = useState(null)
  const [editName, setEditName] = useState('')
  const [editError, setEditError] = useState('')
  const [editReg, setEditReg] = useState('')
  const [editSerial, setEditSerial] = useState('')
  const [errorMsg, setErrorMsg] = useState("")
  const [search, setSearch] = useState("")



  const handleFileImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files[0]
    if(!file) return
    processFile(file)
  }

  const filteredStudents = students.filter(s =>
    s.name.toLowerCase().includes(search.toLowerCase()) ||
    s.reg_number.toLowerCase().includes(search.toLowerCase())
  )
  

  const processFile = (file: File) => {
    const isExcel = file.name.endsWith(".xlsx") || file.name.endsWith(".xls")

    if (isExcel) {
      processExcel(file)
    } else {
      processCSV(file)
    }
  }

  const processCSV = (file: File) => {
    const reader = new FileReader()

    reader.onload = (e) => {
      const text = e.target?.result as string
      const lines = text?.trim().split('\n')

      const rows = lines.map((line: string) => line.split(',').map((c: string) => c.trim()))
      // console.log(rows)

      const result = extractStudents(rows, (row) => row)

      //check for errors early
      if (!result) {
        setErrorMsg("Couldn't import CSV file data. Please ensure that your CSV list have a name column and a reg/matric number column")
        return
      }

      let validToSave: Student[] = []
      let incompleteToSave: Student[] = []

      if (result.valid.length > 0) {
        validToSave = result.valid.map(({_issues, ...s}) => s)
        bulkAddStudents(validToSave)        
      }

      if (result.incomplete.length > 0) {
        incompleteToSave = result.incomplete.map(({_issues, ...s}) => s)
        bulkAddStudents(incompleteToSave)
      }

      setStudents(prev => [...prev, ...validToSave, ...incompleteToSave])
      setErrorMsg('')
    }

    reader.readAsText(file)
  }

  const processExcel = (file: File) => {
    const reader = new FileReader()

    reader.onload = (e) => {
      const data = new Uint8Array(e.target?.result)
      const workbook = XLSX.read(data, { type: 'array' })
      const sheet = workbook.Sheets[workbook.SheetNames[0]]
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 })

      if (rows.length < 2) {
        setErrorMsg('File appears to be empty')
        return
      }

      // console.log(rows)

      const result = extractStudents(rows, (row) => row)

      //check for errors early
      if (!result) {
        setErrorMsg("Couldn't import CSV file data. Please ensure that your CSV list have a name column and a reg/matric number column")
        return
      }

      let validToSave: Student[] = []
      let incompleteToSave: Student[] = []

      if (result.valid.length > 0) {
        validToSave = result.valid.map(({_issues, ...s}) => s)
        bulkAddStudents(validToSave)        
      }

      if (result.incomplete.length > 0) {
        incompleteToSave = result.incomplete.map(({_issues, ...s}) => s)
        bulkAddStudents(incompleteToSave)
      }

      setStudents(prev => [...prev, ...validToSave, ...incompleteToSave])
      setErrorMsg('')
    }

    reader.readAsArrayBuffer(file)
  }


  

  const handleDeleteClick = (studentId: string) =>  {
    deleteStudent(studentId)
    const remainingStudents = students.filter(student => student.id !== studentId)
    setStudents(remainingStudents)
  }

  const handleSaveEdit = (studentId: string) => {
    if (!editName) {
      setEditError("Please enter student name")
      return
    }
    if (!editReg) {
      setEditError("Please enter student Reg Number")
      return
    }

    updateStudentData(studentId, editSerial, editName, editReg)

    setStudents(prev => prev.map(student =>
        student.id === studentId
        ? {
            ...student,
            serial_number: editSerial,
            name: editName,
            reg_number: editReg,
        }
        : student
    )
)

  setEditError("")
  setEditingStudentId(null)
  }

  const handleEditClick = (student: Student) => {
    setEditingStudentId(student.id)
    setEditName(student.name)
    setEditReg(student.reg_number || '')
    setEditSerial(student.serial_number || '')
    setEditError('')
  }

  const handleCancelEdit = () => {
    setEditingStudentId(null)
    setEditName('')
    setEditReg('')
    setEditSerial('')
    setEditError('')
    
  }

  const handleAddStudent = () => {

    if (!name && !regNumber) {
      setErrorMsg("Please enter name and Reg number")
      return
    }
    if (!name) {
      setErrorMsg("Please enter name")
      return
    }
    if (!regNumber) {
      setErrorMsg("Please enter Reg number")
      return
    }

    
    const newStudent: Student = {
      id: crypto.randomUUID(),
      serial_number: sn,
      name: name,
      reg_number: regNumber
    }
    addNewStudent(newStudent)
    setStudents([...students, newStudent])
    setName('')
    setRegNumber('')
    setSn('')
    setErrorMsg('')
  }

  const handleClearAllBtn = () => {
    setStudents([])
    clearAllStudents()
  }

  return (
    <div className='root-div'>
    <nav className='top-nav'>
      <span className='brand-name bold'>CellCraft</span>
    </nav>
      <div className='main-ctn'>
        <div>        
        <div className='main-action-ctn'>
            {(students.length > 0) && (
              <div className='open-add-modal-btn-ctn'>
                <button onClick={() => addWindowOpen ? setAddWindowOpen(false) : setAddWindowOpen(true)} className='open-add-modal-btn'>
                  {!addWindowOpen ? "+ Add Student" : "Cancel"}
                </button>
              </div>
          )}
          {(!(students.length > 0) || addWindowOpen) && (
            <>
          <div className='action-ctn'>
            <p className='light-bold'>Import Excel or CSV list</p>
            <div className='import-ctn' onClick={() => fileInputRef.current?.click()}>
              <FontAwesomeIcon icon={faFile} className='import-plus-button' />
              <p>Drag and drop or click here to import your Excel/CSV list file</p>
            </div>
            <input 
              ref={fileInputRef}
              className='file-import-input'
              onChange={handleFileImport}
              type='file'
              accept='.csv, .xlsx, .xls'
              placeholder='import excel or csv list'
            />
          </div>

          <div className="or-divider">OR</div>

          <div className='action-ctn'>
            <p className='light-bold'>Add Student Manually</p>
            <form className='manual-add-form'>
              {errorMsg && <p className="form-error" style={{ marginBottom: '8px' }}>{errorMsg}</p>}
              <div className='form-input-fields'>
                <input
                  required
                  type='text'
                  value={sn}
                  placeholder='Enter serial no.'
                  onChange={(e) => setSn(e.target.value)}
                />
                <input
                  required
                  type='text'
                  value={name}
                  placeholder='Enter full name'
                  onChange={(e) => setName(e.target.value)}
                />
                <input
                  required
                  type='text'
                  value={regNumber}
                  placeholder='Enter Reg number'
                  onChange={(e) => setRegNumber(e.target.value)}
                />
              </div>
              <div>
                <button type='button' onClick={handleAddStudent}>+ Add student</button>
              </div>
            </form>
          </div>
          </>
          )}
        </div>
        <div className='list-display-ctn'>
          <p className='bold'>Student List</p>
          <hr />
          <div className='list-search-ctn'>
            <input
              type="search"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder='Search name or reg number...'
            />
          </div>
          {students.length > 0 && (
            <div className='my-remove-btn'>
            <div> </div>
            <button onClick={handleClearAllBtn}>Clear all</button>
          </div>
          )}
          {!(students.length > 0)
          ? (
            <div className='list-empty-state-ctn'>
            <p>No Students here yet</p>
            <p>Import Excel/CSV file or add student manually</p>
          </div>
          ) : (
            <>
              {filteredStudents.map(student => (
                
                
  <div key={student.id} className="student-row-wrapper-edit">
    {editingStudentId === student.id ? (
      <div className="student-edit-form">
        {editError && <p className="form-error" style={{ marginBottom: '8px' }}>{editError}</p>}
        <div className="student-edit-inputs">
          <input
            className="form-input"
            type="text"
            placeholder="Full name"
            value={editName}
            onChange={(e) => setEditName(e.target.value)}
          />
          <input
            className="form-input"
            type="text"
            placeholder="Reg number"
            value={editReg}
            onChange={(e) => setEditReg(e.target.value)}
          />
          <input
            className="form-input"
            type="text"
            placeholder="Serial number (optional)"
            value={editSerial}
            onChange={(e) => setEditSerial(e.target.value)}
          />
        </div>
        <div className="student-edit-actions">
          <button
            className="btn-primary"
            style={{ fontSize: '13px', padding: '7px 14px', display: 'flex', alignItems: 'center', gap: '6px' }}
            onClick={() => handleSaveEdit(student.id)}
          >
            Save
          </button>
          <button
            className="btn-secondary"
            style={{ fontSize: '13px', padding: '7px 14px' }}
            onClick={handleCancelEdit}
          >
            Cancel
          </button>
        </div>
      </div>
    ) : (
      <div className="student-row">
        <span className="student-serial">{student.serial_number || '—'}</span>
        <div className="student-info">
          <span className="student-name">{student.name}</span>
          <span className="student-reg-num">{student.reg_number || <span style={{ color: '#c0392b', fontSize: '11px' }}>No reg number</span>}</span>
        </div>
        <span className="desktop-only student-reg-desktop">
          {student.reg_number || <span style={{ color: '#c0392b', fontSize: '11px' }}>No reg number</span>}
        </span>
        <div className="student-row-actions">
          <button
            className="btn-edit-student"
            onClick={() => handleEditClick(student)}
          >
            <FontAwesomeIcon icon={faPenToSquare} /> Edit
          </button>
          <button
            className="btn-danger remove-btn"
            onClick={() => handleDeleteClick(student.id)}
          >
            <FontAwesomeIcon icon={faTrashCan} /> Remove
          </button>
        </div>
      </div>
    )}
  </div>

              
              ))}
            </>
          )}
        </div>
      </div>
      </div>
    </div>
  )
}

export default App
