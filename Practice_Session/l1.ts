interface Bug {
    id: number;
    title: string;
    status: string;
    days: number;
    severity: string;
}

// const bugs: Bug[] = [
//     { id: 1, title: "Logout Not happening ", status: "open", days: 1, severity: "High" },
//     { id: 2, title: "Session goes blank on clicking next", status: "in-progress", days: 2, severity: "Low" },
//     { id: 3, title: "Edit doesn't Work", status: "closed", days: 3, severity: "High" }
// ]


// let highbugcount: number = 0;
// for (let i = 0; i < bugs.length; i++) {
//     if (bugs[i].severity == "High") {
//         highbugcount++;
//     }
// }
// console.log("Total high bugs: ", highbugcount);
const id_generator: number = 0;

function printbug(bug: Bug) {
    return (`Bug ID: ${bug.id}, Title: ${bug.title}, Status: ${bug.status}, Days: ${bug.days}, Severity: ${bug.severity}`)
}
console.log(printbug({ id: id_generator + 5, title: "title", status: "status", days: 1, severity: "severity" }))
