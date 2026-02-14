import axios from "axios"
import * as cheerio from "cheerio"
import * as XLSX from "xlsx"

const searchParam = "react"
const url = `https://www.sid.ir/search`


function saveToExcel(data, filename = `${searchParam}_journals.xlsx`) {

    const formatted = data.map(item => ({
        Title: item.title,
        Link: item.link,
        Authors: item.authors.join(", "),
        Details: item.details.join(" | "),
        Journal: item.journal,
        Keywords: item.keywords.join(", ")
    }))

    const worksheet = XLSX.utils.json_to_sheet(formatted)
    const workbook = XLSX.utils.book_new()


    const colWidths = Object.keys(formatted[0]).map(key => {
        const maxLength = Math.max(
            key.length,
            ...formatted.map(row => (row[key] ? row[key].toString().length : 0))
        )
        return { wch: maxLength + 2 } 
    })

    worksheet["!cols"] = colWidths

    XLSX.utils.book_append_sheet(workbook, worksheet, `${searchParam}_Results`)
    XLSX.writeFile(workbook, filename)
}

async function fetchData(term, page = 1) {
    const journals = []
    for (let index = 1; index <= page; index++) {
        const { data } = await axios.get(`${url}/paper/${term}/fa/?page=${page}`, {
            headers: {
                "accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
                "accept-language": "en-US,en;q=0.9,fa;q=0.8",
                "cache-control": "max-age=0",
                "priority": "u=0, i",
                "sec-ch-ua": "\"Not:A-Brand\";v=\"99\", \"Google Chrome\";v=\"145\", \"Chromium\";v=\"145\"",
                "sec-ch-ua-mobile": "?0",
                "sec-ch-ua-platform": "\"Windows\"",
                "sec-fetch-dest": "document",
                "sec-fetch-mode": "navigate",
                "sec-fetch-site": "same-origin",
                "sec-fetch-user": "?1",
                "upgrade-insecure-requests": "1",
                "cookie": "ASP.NET_SessionId=maeevymzttyvinpkjj4kbts4; __arcscoc=arcookie-1771138805-78c74e6aaa226c6c2bf18b5595fc3c9b; __arcsco=3967658e9ae6dbef29da47b2853da5f1; _ga=GA1.2.552975713.1771052413; _gid=GA1.2.1520450409.1771052413",
                "Referer": "https://www.sid.ir/",
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/145.0.0.0 Safari/537.36"
            }
        })
        const $ = cheerio.load(data)
            $("#resultcontents div.resultdetails").each((index,element)=>{
            const MyData = $(element)
            const title = MyData.find("div.srtitlecontainer > p.srtitle  > a").text()
            let link = MyData.find("div.srtitlecontainer > p.srtitle  > a").attr("href")
            link = url+link
            const authors = MyData.find("div > p.sras a").toArray().map(e=>$(e).text())
            const details = MyData.find(".srps ul li").toArray().map(e=>$(e).text().replace("\n",""))
            const journal = MyData.find(".srjs a").text()
            const keywords = MyData.find(".srks a span").toArray().map(e=>$(e).text().replace("\n",""))
            journals.push({
                title,link,authors,details,journal,keywords
            })
        }) 
    }
        saveToExcel(journals)
   
    
}

fetchData(searchParam,5)


