// // 1. Create a variable to track if the user is logged in
// let isLoggedIn: boolean = true;

// // 2. Create a variable for the user's name (Use your name!)
// let developerName: string = "Karthi";

// // 3. The Logic (The "Brain" of the test)
// if (isLoggedIn) {
//   console.log("Welcome to the Roadmap, " + developerName + "!");
// } else {
//   console.log("Access Denied. Please log in to start your QA journey.");
// }

let navbars: string[] = [
  "Home",
  "Jobs",
  "Intenships",
  "Application Staus",
  "Profile",
];
console.log("Started Testing of Navbar");
navbars.forEach((page) => {
  console.log("Testing Navbar: " + page);
});

console.log("completed testing of " + navbars + "succesfully");
