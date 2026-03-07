import React, {useEffect} from 'react';
import { useNavigate } from "react-router-dom";

const Redirect: React.FC = () => {
  const navigate = useNavigate();
  // jwt 토큰 확인 후
  // 유효하면 Dashboard로
  // 아니면 Login으로
  const isLogin = false;

  useEffect(() => {
    if (isLogin) {
      navigate('/dashboard')
    } else {
      navigate('/login')
    }
  }, [navigate, isLogin]);

  return (
      <div></div>
  )
}

export default Redirect;