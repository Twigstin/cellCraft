

export interface Student {
    id: string,
    serial_number: string,
    name: string,
    reg_number: string,
    _issues?: string[]
}


const STORAGE_KEY = "allStudents"

export function getAllStudents(): Student[] {
    const data =  localStorage.getItem(STORAGE_KEY)
    return data ? JSON.parse(data) : []
}

export function addNewStudent(student: Student) {    
    const existingData = localStorage.getItem(STORAGE_KEY);
    const studentsArr: Student[] = existingData ? JSON.parse(existingData) : [];
    studentsArr.push(student);
    //save changes
    localStorage.setItem(STORAGE_KEY, JSON.stringify(studentsArr));
}

export function deleteStudent(studentId: string) {
    const existingData = localStorage.getItem(STORAGE_KEY);
    const studentsArr: Student[] = existingData ? JSON.parse(existingData) : [];
    const filteredArr = studentsArr.filter(student => student.id !== studentId)
    //save changes
    localStorage.setItem(STORAGE_KEY, JSON.stringify(filteredArr));
}

export function bulkAddStudents(newStudentsArr: Student[]) {
    const existingData = localStorage.getItem(STORAGE_KEY);
    const existingStudentsArr: Student[] = existingData ? JSON.parse(existingData) : [];
    const modifiedArr = [...existingStudentsArr, ...newStudentsArr]
    //save changes
    localStorage.setItem(STORAGE_KEY, JSON.stringify(modifiedArr));
}

export function clearAllStudents() {
    localStorage.setItem(STORAGE_KEY, JSON.stringify([]))
}

export function updateStudentData(studentId: string, sn: string, name: string, regnum: string) {
    const existingData = localStorage.getItem(STORAGE_KEY);
    const existingStudentsArr: Student[] = existingData ? JSON.parse(existingData) : [];
    const updatedStudents = existingStudentsArr.map(student =>
        student.id === studentId
        ? {
            ...student,
            serial_number: sn,
            name: name,
            reg_number: regnum,
        }
        : student
    )

    //save changes
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updatedStudents));
}