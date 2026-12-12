import './style.css';
import AuthGate from './auth-gate';
export const metadata = {title:'SESI • Gerador de Documentos',description:'Geração de documentos Word com dados de planilhas Excel.'};
export default function RootLayout({children}:{children:React.ReactNode}) {return <html lang="pt-BR"><body><AuthGate>{children}</AuthGate></body></html>}
