-- bbc – handy queries (MySQL / MariaDB)

-- Contact us: newest answers first
SELECT * FROM `form_contact_us` ORDER BY submitted_at DESC LIMIT 50;
-- Contact us: how many answers
SELECT COUNT(*) AS total FROM `form_contact_us`;
-- Contact us: example INSERT (the helper server does this for you)
INSERT INTO `form_contact_us` (`page_name`, `your_name`, `your_email`, `message`, `new_field`) VALUES ('Home', 'sample', 'sample@example.com', 'sample', 'sample');

-- Users
SELECT id, name, email, role, created_at FROM `users` ORDER BY id;

