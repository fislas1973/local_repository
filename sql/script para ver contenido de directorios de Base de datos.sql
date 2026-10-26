SELECT *
FROM dba_directories 
WHERE 1=1
AND directory_name NOT LIKE '%$%'
ORDER BY directory_name;