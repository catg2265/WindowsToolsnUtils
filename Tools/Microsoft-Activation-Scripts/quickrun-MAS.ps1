try {
	irm https://get.activated.win | iex
}
catch {
	iex (curl.exe -s --doh-url https://1.1.1.1/dns-query https://get.activated.win | Out-String)
}