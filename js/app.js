let collegeData = [];

window.addEventListener("DOMContentLoaded", loadExcel);

async function loadExcel() {

    const response = await fetch("data/mtech.xlsx");
    const arrayBuffer = await response.arrayBuffer();

    const workbook = XLSX.read(arrayBuffer, {
        type: "array"
    });

    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    const rows = XLSX.utils.sheet_to_json(sheet);

    let currentCollege = "";

    rows.forEach(row => {

        const firstValue = Object.values(row)[0];

        if (firstValue && firstValue.startsWith("College:")) {

            currentCollege = firstValue.replace("College:", "").trim();

            console.log("Current College:", currentCollege);
        }
        let categories = [];

        if (firstValue === "Course Name") {

            categories = Object.values(row).slice(1);

            console.log("Categories:", categories);

        }
        // Actual branch row
        else if (
            currentCollege &&
            firstValue &&
            firstValue !== "Course Name"
        ) {

            let college = {
                college: currentCollege,
                branch: firstValue
            };

            const values = Object.values(row).slice(1);

            categories.forEach((category, index) => {
                college[category] = values[index];
            });

            collegeData.push(college);
        }

    });

    console.table(collegeData);
}