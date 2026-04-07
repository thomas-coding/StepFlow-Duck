// data/names.js — Common US name lists for random generation

// Mixed-gender given names commonly seen in the US.
// We intentionally keep a single pool and pick uniformly at random.
const FIRST_NAMES = [
  'Emma', 'Olivia', 'Ava', 'Isabella', 'Sophia', 'Mia', 'Charlotte', 'Amelia', 'Harper', 'Evelyn',
  'Emily', 'Abigail', 'Ella', 'Avery', 'Scarlett', 'Grace', 'Chloe', 'Lily', 'Aria', 'Madison',
  'James', 'Noah', 'Liam', 'Mason', 'Jacob', 'William', 'Ethan', 'Michael', 'Alexander', 'Daniel',
  'Matthew', 'Joseph', 'Samuel', 'David', 'Benjamin', 'Logan', 'Jackson', 'Henry', 'Sebastian', 'Jack',
];

const LAST_NAMES = [
  'Smith', 'Johnson', 'Williams', 'Brown', 'Jones', 'Garcia', 'Miller', 'Davis', 'Rodriguez', 'Martinez',
  'Hernandez', 'Lopez', 'Gonzalez', 'Wilson', 'Anderson', 'Thomas', 'Taylor', 'Moore', 'Jackson', 'Martin',
  'Lee', 'Perez', 'Thompson', 'White', 'Harris', 'Sanchez', 'Clark', 'Ramirez', 'Lewis', 'Robinson',
  'Walker', 'Young', 'Allen', 'King', 'Wright', 'Scott', 'Green', 'Baker', 'Adams', 'Nelson',
];

/**
 * Generate a random full name.
 * @returns {{ firstName: string, lastName: string }}
 */
function generateRandomName() {
  const firstName = FIRST_NAMES[Math.floor(Math.random() * FIRST_NAMES.length)];
  const lastName = LAST_NAMES[Math.floor(Math.random() * LAST_NAMES.length)];
  return { firstName, lastName };
}

/**
 * Generate a random birthday (age 19-25).
 * @returns {{ year: number, month: number, day: number }}
 */
function generateRandomBirthday() {
  const currentYear = new Date().getFullYear();
  const age = 19 + Math.floor(Math.random() * 7); // 19 to 25
  const year = currentYear - age;
  const month = 1 + Math.floor(Math.random() * 12); // 1 to 12
  const maxDay = new Date(year, month, 0).getDate(); // days in that month
  const day = 1 + Math.floor(Math.random() * maxDay);
  return { year, month, day };
}
